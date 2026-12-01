import { strict as assert } from 'node:assert';
import { describe, it } from 'mocha';
import { VisualRenderGuard } from '../../webview-src/renderGuard';

describe('VisualRenderGuard single-flight and generation isolation (O18)', () => {
  function createHarness() {
    let generation = 1;
    let visualRendered = false;
    let visualFailed = false;
    let visualHidden = true;
    let textHidden = false;
    let renderCalls = 0;
    let cleared = 0;
    const errors: unknown[] = [];
    const visibilitySnapshots: Array<{ visualHidden: boolean; textHidden: boolean }> = [];
    let pending: { resolve(): void; reject(err: Error): void } | undefined;

    const guard = new VisualRenderGuard({
      getGeneration: () => generation,
      isVisualRendered: () => visualRendered,
      isVisualFailed: () => visualFailed,
      setVisualRendered: (value) => { visualRendered = value; },
      setVisualFailed: (value) => { visualFailed = value; },
      beginMeasuring: () => {
        const saved = { visualWasHidden: visualHidden, textWasHidden: textHidden };
        visualHidden = false;
        textHidden = true;
        return saved;
      },
      endMeasuring: (saved) => {
        visualHidden = saved.visualWasHidden;
        textHidden = saved.textWasHidden;
      },
      clearVisual: () => { cleared += 1; },
      renderVisual: () => {
        renderCalls += 1;
        visibilitySnapshots.push({ visualHidden, textHidden });
        return new Promise<void>((resolve, reject) => {
          pending = { resolve, reject };
        });
      },
      onError: (err) => { errors.push(err); },
    });

    return {
      guard,
      bumpGeneration: () => {
        generation += 1;
        visualRendered = false;
        visualFailed = false;
        guard.reset();
      },
      resolveRender: () => pending?.resolve(),
      rejectRender: (err: Error) => pending?.reject(err),
      state: () => ({
        generation,
        visualRendered,
        visualFailed,
        visualHidden,
        textHidden,
        renderCalls,
        cleared,
        errors,
        visibilitySnapshots,
      }),
    };
  }

  it('coalesces overlapping ensure calls for one generation and hides text view while measuring', async () => {
    const h = createHarness();
    const buf = new ArrayBuffer(8);

    const first = h.guard.ensure(buf, 1);
    const second = h.guard.ensure(buf, 1);

    assert.equal(h.state().renderCalls, 1);
    // While measuring from Text mode, visual is shown for layout and text is hidden.
    assert.deepEqual(h.state().visibilitySnapshots, [{ visualHidden: false, textHidden: true }]);

    h.resolveRender();
    assert.deepEqual(await Promise.all([first, second]), [true, true]);

    // After measuring finishes, Text mode stays visible and Visual returns to hidden.
    assert.equal(h.state().visualRendered, true);
    assert.equal(h.state().visualHidden, true);
    assert.equal(h.state().textHidden, false);

    // Subsequent calls return immediately without re-rendering.
    assert.equal(await h.guard.ensure(buf, 1), true);
    assert.equal(h.state().renderCalls, 1);
  });

  it('ignores a superseded generation without clobbering the newer generation state or visibility', async () => {
    const h = createHarness();
    const buf = new ArrayBuffer(8);

    const stale = h.guard.ensure(buf, 1);
    assert.equal(h.state().renderCalls, 1);

    // A newer document arrives before generation 1 finishes rendering.
    h.bumpGeneration();
    h.resolveRender();

    assert.equal(await stale, false);
    assert.equal(h.state().visualRendered, false);
    assert.equal(h.state().visualFailed, false);
    assert.equal(await h.guard.ensure(buf, 1), false);
  });

  it('restores visibility and records failure when visual render throws in the active generation', async () => {
    const h = createHarness();
    const buf = new ArrayBuffer(8);

    const attempt = h.guard.ensure(buf, 1);
    h.rejectRender(new Error('bad shape'));

    assert.equal(await attempt, false);
    assert.equal(h.state().visualFailed, true);
    assert.equal(h.state().cleared, 1);
    assert.equal(h.state().visualHidden, true);
    assert.equal(h.state().textHidden, false);
    // Retrying after failure short-circuits without invoking renderVisual again.
    assert.equal(await h.guard.ensure(buf, 1), false);
    assert.equal(h.state().renderCalls, 1);
  });
});
