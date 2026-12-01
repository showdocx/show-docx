import { strict as assert } from 'node:assert';
import { describe, it } from 'mocha';
import { StateManager } from '../../webview-src/stateManager';
import type { ViewerState, VsCodeApi } from '../../webview-src/types';
import { ZoomController } from '../../webview-src/zoom';

describe('ZoomController trackpad accumulation and reading-position anchor (O21)', () => {
  function createHarness(initial: Partial<ViewerState> = {}) {
    const stateValue: ViewerState = {
      mode: 'visual',
      zoom: 100,
      scrollTop: 0,
      pageTheme: 'paper',
      fitMode: 'none',
      ...initial,
    };
    const api: VsCodeApi<ViewerState> = {
      getState: () => stateValue,
      setState: () => undefined,
      postMessage: () => undefined,
    };
    const state = new StateManager(api);
    const props = new Map<string, string>();
    const viewport = {
      scrollTop: 0,
      scrollLeft: 0,
      clientWidth: 800,
      clientHeight: 600,
      getBoundingClientRect: () => ({ left: 100, top: 50, width: 800, height: 600 }),
    };
    const surface = {
      style: {
        setProperty: (name: string, value: string) => { props.set(name, value); },
        getPropertyValue: (name: string) => props.get(name) ?? '',
      },
      querySelector: () => null,
    };
    const changes: Array<{ zoom: number; fit: string }> = [];
    const controller = new ZoomController(
      viewport as unknown as HTMLElement,
      surface as unknown as HTMLElement,
      state,
      (zoom, fit) => changes.push({ zoom, fit }),
    );
    return { controller, viewport, props, changes, state };
  }

  it('accumulates fractional trackpad pinch deltas across zoomBy calls instead of zeroing wheelRemainder', () => {
    const { controller, props } = createHarness();

    // Small deltas (< 0.5%) previously vanished because zoomBy called set() which reset wheelRemainder.
    controller.zoomBy(0.3);
    assert.equal(controller.value, 100);
    controller.zoomBy(0.3);
    assert.equal(controller.value, 101);
    assert.equal(props.get('--showdocx-zoom'), '1.01');

    // Ten increments of 0.2% total +2% cleanly.
    const start = controller.value;
    for (let i = 0; i < 10; i += 1) {
      controller.zoomBy(0.2);
    }
    assert.equal(controller.value, start + 2);

    // Explicit set() still clears the accumulator.
    controller.zoomBy(0.4);
    controller.set(100);
    controller.zoomBy(0.4);
    assert.equal(controller.value, 100);
  });

  it('preserves the visible center anchor on scrollTop and scrollLeft when zooming while scrolled', () => {
    const { controller, viewport } = createHarness();
    viewport.scrollTop = 1000;
    viewport.scrollLeft = 200;

    // Viewport is 800x600 -> center is (400, 300).
    // Before zoom (100%): center in doc is (600, 1300).
    // At 150%: center in doc is (900, 1950) -> scroll = (500, 1650).
    controller.set(150);
    assert.equal(viewport.scrollTop, 1650);
    assert.equal(viewport.scrollLeft, 500);

    // Zooming back to 100% returns to the exact pre-zoom reading position.
    controller.set(100);
    assert.equal(viewport.scrollTop, 1000);
    assert.equal(viewport.scrollLeft, 200);
  });

  it('keeps origin at 0 when un-scrolled and anchors wheel pinch around the pointer when scrolled', () => {
    const { controller, viewport } = createHarness();
    viewport.scrollTop = 0;
    viewport.scrollLeft = 0;

    controller.zoomIn();
    assert.equal(viewport.scrollTop, 0);
    assert.equal(viewport.scrollLeft, 0);

    // Now scrolled down: Ctrl+wheel zooms around pointer at viewport-local (200, 100).
    controller.set(100);
    viewport.scrollTop = 500;
    viewport.scrollLeft = 100;
    let prevented = false;
    const handled = controller.handleWheel({
      ctrlKey: true,
      metaKey: false,
      deltaY: -1000, // +100% -> 200%
      clientX: 300, // rect.left (100) + 200
      clientY: 150, // rect.top (50) + 100
      preventDefault: () => { prevented = true; },
    } as unknown as WheelEvent);

    assert.equal(handled, true);
    assert.equal(prevented, true);
    assert.equal(controller.value, 200);
    // (500 + 100) * 2 - 100 = 1100; (100 + 200) * 2 - 200 = 400.
    assert.equal(viewport.scrollTop, 1100);
    assert.equal(viewport.scrollLeft, 400);
  });

  it('floors fitted zoom percentages so fit-width and fit-page never exceed the viewport', () => {
    const previousWindow = (globalThis as { window?: unknown }).window;
    (globalThis as { window?: unknown }).window = {
      getComputedStyle: () => ({
        paddingLeft: '20px',
        paddingRight: '20px',
        paddingTop: '28px',
        paddingBottom: '28px',
      }),
    };
    try {
      const stateValue: ViewerState = {
        mode: 'visual',
        zoom: 100,
        scrollTop: 0,
        pageTheme: 'paper',
        fitMode: 'none',
      };
      const api: VsCodeApi<ViewerState> = {
        getState: () => stateValue,
        setState: () => undefined,
        postMessage: () => undefined,
      };
      const state = new StateManager(api);
      const props = new Map<string, string>();
      const viewport = {
        scrollTop: 0,
        scrollLeft: 0,
        clientWidth: 1000,
        clientHeight: 800,
      };
      const page = {
        classList: { contains: () => false },
        getBoundingClientRect: () => ({ width: 816, height: 1056 }),
      };
      const wrapper = {
        classList: { contains: () => false },
        querySelector: (selector: string) => (selector === 'section' ? page : null),
      };
      const container = {
        classList: { contains: () => false },
        querySelector: (selector: string) => (selector === '.showdocx-visual-wrapper' ? wrapper : null),
      };
      const surface = {
        style: {
          setProperty: (name: string, value: string) => { props.set(name, value); },
          getPropertyValue: (name: string) => props.get(name) ?? '',
        },
        querySelector: (selector: string) => (selector === '#visual-container' ? container : null),
      };
      const controller = new ZoomController(
        viewport as unknown as HTMLElement,
        surface as unknown as HTMLElement,
        state,
        () => undefined,
      );

      // 1000 / 856 * 100 = 116.82%: rounding up to 117% would yield 1001.52px > 1000px.
      controller.setFitMode('width');
      assert.equal(controller.value, 116);
      assert.ok(856 * (controller.value / 100) <= viewport.clientWidth);

      // Narrowed panel: 650 / 856 * 100 = 75.93%: must floor to 75% (642px <= 650px).
      viewport.clientWidth = 650;
      controller.refit();
      assert.equal(controller.value, 75);
      assert.ok(856 * (controller.value / 100) <= viewport.clientWidth);

      // Fit page: 800 / (1056 + 56) * 100 = 71.94%: must floor to 71%.
      viewport.clientWidth = 1300;
      controller.setFitMode('page');
      assert.equal(controller.value, 71);
      assert.ok(1112 * (controller.value / 100) <= viewport.clientHeight);
    } finally {
      if (previousWindow === undefined) {
        delete (globalThis as { window?: unknown }).window;
      } else {
        (globalThis as { window?: unknown }).window = previousWindow;
      }
    }
  });
});
