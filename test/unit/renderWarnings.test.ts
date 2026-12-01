import { strict as assert } from 'node:assert';
import { describe, it } from 'mocha';
import { composeTextRenderWarnings } from '../../shared/renderWarnings';

const FALLBACK = 'Visual mode could not render this document. Showing text view instead.';
const TRACKED = 'This document contains tracked changes.';
const MAMMOTH = 'Unrecognised paragraph style: Fancy (Style ID: Fancy)';

describe('Text-mode render warnings', () => {
  it('rebuilds its own findings on every render instead of adding them again', () => {
    const first = composeTextRenderWarnings([], [TRACKED, MAMMOTH], [FALLBACK]);
    assert.deepEqual(first, [TRACKED, MAMMOTH]);

    // The heading styles arrive and Text mode renders again with the same findings.
    const second = composeTextRenderWarnings(first, [TRACKED, MAMMOTH], [FALLBACK]);
    assert.deepEqual(second, [TRACKED, MAMMOTH]);

    // A render that finds less reports less.
    assert.deepEqual(composeTextRenderWarnings(second, [TRACKED], [FALLBACK]), [TRACKED]);
  });

  it('keeps a Visual-mode fallback warning recorded before the render, once', () => {
    const first = composeTextRenderWarnings([FALLBACK], [TRACKED], [FALLBACK]);
    assert.deepEqual(first, [FALLBACK, TRACKED]);
    assert.deepEqual(composeTextRenderWarnings(first, [TRACKED], [FALLBACK]), [FALLBACK, TRACKED]);
  });

  it('shows a message mammoth repeats only once', () => {
    assert.deepEqual(composeTextRenderWarnings([], [MAMMOTH, TRACKED, MAMMOTH], []), [MAMMOTH, TRACKED]);
  });
});
