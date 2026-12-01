import { expect, test } from '@playwright/test';
import { Document, Packer, Paragraph, Table, TableCell, TableRow } from 'docx';
import JSZip from 'jszip';
import {
  groupDocument,
  linksDocument,
  paginatedDocument,
  serveDocument,
  turkishDocument,
} from './documents.mjs';
import { routeHostDetails } from './hostDetails.mjs';

// Every document's details come from the host's own parser, as they do in VS Code.
test.beforeEach(async ({ page }) => {
  await routeHostDetails(page);
});

test('renders visual and text modes and updates zoom', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');

  await expect(page.locator('#visual-container section')).toBeVisible();
  await expect(page.locator('#file-name')).toHaveText('simple.docx');

  await page.locator('#mode-text').click();
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  await page.getByRole('button', { name: 'Zoom in' }).click();
  await expect(page.locator('#zoom-reset')).toHaveText('110%');
});

test('reassembles chunked transfers', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?transfer=chunks&mode=text');

  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');
  await expect(page.locator('#loading')).toBeHidden();
});

for (const transfer of ['binary', 'binary-chunks']) {
  test(`accepts a document sent as bytes (${transfer})`, async ({ page }) => {
    await page.goto(`/scripts/webview-harness.html?transfer=${transfer}&mode=text`);
    await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');
    await expect(page.locator('#loading')).toBeHidden();
  });
}

test('exports sanitized HTML and invokes print', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  await page.getByRole('button', { name: 'HTML' }).click();
  await expect.poll(async () => page.evaluate(() => (
    window.__showDocxTest.messages.some((message) => (
      message.type === 'exportHtml'
      && message.html.includes('<!DOCTYPE html>')
      && message.html.includes('ShowDocx Sample')
      && !message.html.includes('<script')
    ))
  ))).toBe(true);

  await page.getByRole('button', { name: 'Print' }).click();
  await expect.poll(async () => page.evaluate(() => (
    window.__showDocxTest.messages.some((message) => message.type === 'exportPdf')
  ))).toBe(true);
});

test('exports Markdown and PDF', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  await page.locator('#export-md-button').click();
  // The Markdown itself is produced in the host, which holds the bytes; this
  // side only asks for it. Its content is covered by the host's own tests.
  await expect.poll(async () => page.evaluate(() => (
    window.__showDocxTest.messages.some((message) => message.type === 'exportMarkdown')
  ))).toBe(true);

  await page.locator('#export-pdf-button').click();
  await expect.poll(async () => page.evaluate(() => (
    window.__showDocxTest.messages.some((message) => (
      message.type === 'exportPdf'
      && typeof message.html === 'string'
      && message.html.includes('ShowDocx Sample')
    ))
  ))).toBe(true);
});

test('exports the page layout it renders, not the text view', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#export-pdf-button').click();
  await expect.poll(async () => page.evaluate(() => {
    const message = window.__showDocxTest.messages.findLast(
      (candidate) => candidate.type === 'exportPdf',
    );
    if (!message) {
      return null;
    }
    return {
      hasPages: /<section[^>]*class="[^"]*showdocx-visual/.test(message.html),
      hasGeneratedCss: message.html.includes('.showdocx-visual-wrapper'),
      hasPageRule: message.html.includes('@page { size: auto; margin: 0; }'),
      breaksPages: message.html.includes('page-break-after: always'),
      hasText: message.html.includes('ShowDocx Sample'),
      hasScript: /<script/i.test(message.html),
    };
  })).toEqual({
    hasPages: true,
    hasGeneratedCss: true,
    hasPageRule: true,
    breaksPages: true,
    hasText: true,
    hasScript: false,
  });
});

test('renders the page layout for an export started from Text mode', async ({ page }) => {
  // Visual mode has never been rendered here, so the exporter has to build it.
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');
  await expect(page.locator('#visual-container')).toBeHidden();

  await page.locator('#export-pdf-button').click();
  await expect.poll(async () => page.evaluate(() => {
    const message = window.__showDocxTest.messages.findLast(
      (candidate) => candidate.type === 'exportPdf',
    );
    return message ? /<section[^>]*class="[^"]*showdocx-visual/.test(message.html) : false;
  })).toBe(true);

  // The reader stays in Text mode: the render was for the export only.
  await expect(page.locator('#text-container')).toBeVisible();
  await expect(page.locator('#visual-container')).toBeHidden();
  await expect(page.locator('#loading')).toBeHidden();
  await expect(page.locator('#error-state')).toBeHidden();
});

test('embeds images in the printable document rather than linking them', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-images.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#export-pdf-button').click();
  await expect.poll(async () => page.evaluate(() => {
    const message = window.__showDocxTest.messages.findLast(
      (candidate) => candidate.type === 'exportPdf',
    );
    if (!message) {
      return null;
    }
    const sources = [...message.html.matchAll(/<img[^>]+src="([^"]*)"/g)].map((m) => m[1]);
    return {
      count: sources.length,
      allInline: sources.every((source) => source.startsWith('data:')),
    };
  })).toEqual({ count: 1, allInline: true });
});

test('falls back to the text view when the page layout cannot be rendered', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=empty.docx&mode=text');
  await expect(page.locator('#zoom-frame')).toBeVisible();

  await page.evaluate(() => {
    // Stand in for a document docx-preview chokes on. It appends the rendered
    // wrapper here as its last step, so failing that fails both render attempts.
    document.getElementById('visual-container').appendChild = () => {
      throw new Error('visual render is unavailable');
    };
  });

  await page.locator('#export-pdf-button').click();
  await expect.poll(async () => page.evaluate(() => {
    const message = window.__showDocxTest.messages.findLast(
      (candidate) => candidate.type === 'exportPdf',
    );
    if (!message) {
      return null;
    }
    return {
      isTextExport: !message.html.includes('showdocx-visual'),
      isDocument: message.html.includes('<!DOCTYPE html>'),
    };
  })).toEqual({ isTextExport: true, isDocument: true });

  await expect(page.locator('#error-state')).toBeHidden();
});

test('keeps the preview and tells the host when an export fails', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.evaluate(() => {
    // The HTML export builds the text view first; make that the step that fails.
    Object.defineProperty(document.getElementById('text-container'), 'innerHTML', {
      set() {
        throw new Error('text view is unavailable');
      },
    });
  });
  await page.getByRole('button', { name: 'HTML' }).click();

  await expect.poll(async () => page.evaluate(() => {
    const message = window.__showDocxTest.messages.findLast((candidate) => candidate.type === 'error');
    return message ? { message: message.message, hasDetail: /text view is unavailable/.test(message.detail) } : null;
  })).toEqual({ message: 'ShowDocx could not export this document.', hasDetail: true });
  await expect(page.locator('#error-state')).toBeHidden();
  await expect(page.locator('#loading')).toBeHidden();
  await expect(page.locator('#visual-container section').first()).toBeVisible();
  expect(await page.evaluate(() => window.__showDocxTest.messages.some((message) => message.type === 'exportHtml')))
    .toBe(false);
});

test('keeps the preview when a command from the host fails', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.evaluate(() => {
    window.Element.prototype.scrollIntoView = () => {
      throw new Error('cannot scroll');
    };
    window.dispatchEvent(new MessageEvent('message', { data: { type: 'goToPage', page: 1 } }));
  });

  await expect.poll(async () => page.evaluate(() => {
    const message = window.__showDocxTest.messages.findLast((candidate) => candidate.type === 'error');
    return message ? { message: message.message, hasDetail: /cannot scroll/.test(message.detail) } : null;
  })).toEqual({ message: 'ShowDocx could not complete "goToPage".', hasDetail: true });
  await expect(page.locator('#error-state')).toBeHidden();
  await expect(page.locator('#visual-container section').first()).toBeVisible();
});

test('renders repeatedly from one buffer', async ({ page }) => {
  // Every render and export shares currentBuffer. If docx-preview or mammoth
  // detached it, everything after the first consumer would fail on empty bytes.
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#mode-text').click();
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  await page.getByRole('button', { name: 'HTML' }).click();
  await page.locator('#export-md-button').click();
  await page.locator('#export-pdf-button').click();

  await expect.poll(async () => page.evaluate(() => {
    const types = window.__showDocxTest.messages.map((message) => message.type);
    return ['exportHtml', 'exportMarkdown', 'exportPdf'].every((type) => types.includes(type));
  })).toBe(true);

  // Back to Visual: this re-reads the same buffer a fourth time.
  await page.locator('#mode-visual').click();
  await expect(page.locator('#visual-container section')).toBeVisible();
  await expect(page.locator('#error-state')).toBeHidden();
});

test('offers what to do with a selection, and nothing without one', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-headings.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  const box = await page.locator('#visual-container p', { hasText: 'Installation' })
    .first().boundingBox();

  // Right-clicking with nothing selected leaves the editor's own menu alone.
  await page.mouse.click(box.x + 10, box.y + 4, { button: 'right' });
  await expect(page.locator('#context-menu')).toBeHidden();

  await openMenuOn(page, 'Installation');
  const items = await page.locator('#context-menu .context-menu-item').allTextContents();
  expect(items[0]).toBe('Copy');
  // Every entry names the phrase, so the menu says what it will act on.
  expect(items[1]).toContain('Installation');
  expect(items[2]).toContain('all Word documents');
});

test('turns a selection into a search, here and across documents', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-headings.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await openMenuOn(page, 'Installation');
  await page.locator('#context-menu [data-action="find"]').click();

  // The find bar opens carrying the phrase, rather than waiting for it again.
  await expect(page.locator('#search-bar')).toBeVisible();
  await expect(page.locator('#search-input')).toHaveValue(/Installation/);
  await expect(page.locator('#context-menu')).toBeHidden();

  await openMenuOn(page, 'Configuration');
  await page.locator('#context-menu [data-action="search"]').click();

  await expect.poll(async () => page.evaluate(() => window.__showDocxTest.messages
    .findLast((message) => message.type === 'searchWorkspaceFor')?.text)).toContain('Configuration');
});

test('copies a selection through the host, which owns the clipboard', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-headings.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await openMenuOn(page, 'Installation');
  await page.locator('#context-menu [data-action="copy"]').click();

  await expect.poll(async () => page.evaluate(() => window.__showDocxTest.messages
    .findLast((message) => message.type === 'copySelection')?.text)).toContain('Installation');
});

test('shows which page is on screen, and only where pages exist', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-headings.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  const indicator = page.locator('#page-indicator');
  await expect(indicator).toBeVisible();
  await expect(indicator).toHaveText('1 / 1');
  await expect(indicator).toHaveAttribute('aria-label', 'Page 1 of 1');

  // Text mode has no pages, so a number there would be an invention.
  await page.locator('#mode-text').click();
  await expect(page.locator('#text-container')).toContainText('Main Document Title');
  await expect(indicator).toBeHidden();

  await page.locator('#mode-visual').click();
  await expect(indicator).toBeVisible();
});

test('places each shape of a group where the group says it is', async ({ page }) => {
  await serveDocument(page, 'group.docx', await groupDocument());
  await page.goto('/scripts/webview-harness.html?fixture=group.docx');
  const container = page.locator('#visual-container');
  const first = await container.getByText('Box A').boundingBox();
  const second = await container.getByText('Box B').boundingBox();

  // 2,000,000 by 1,000,000 EMU is 157.48pt by 78.74pt, or 210px by 105px at
  // 100%. Both boxes used to be drawn at the group's origin, on top of each other.
  expect(second.x - first.x).toBeCloseTo(157.48 * 4 / 3, 0);
  expect(second.y - first.y).toBeCloseTo(78.74 * 4 / 3, 0);
});

test('breaks pages where Word last laid them out', async ({ page }) => {
  await serveDocument(page, 'paginated.docx', await paginatedDocument());
  await page.goto('/scripts/webview-harness.html?fixture=paginated.docx');
  const pages = page.locator('#visual-container section.showdocx-visual');
  await expect(pages).toHaveCount(4);
  await expect(page.locator('#page-indicator')).toHaveText('1 / 4');

  const texts = await pages.evaluateAll((sections) => sections.map((section) => (
    [...section.querySelectorAll('article p')].map((paragraph) => paragraph.textContent.trim())
  )));
  // A list item split across pages leaves its second half on the next page;
  // a paragraph Word started a page with moves whole, leaving nothing behind;
  // a continuous section stays on the page; a new-page section does not.
  // The empty paragraphs on page three are the document's own: the library
  // that wrote it ends each section with one, holding its properties.
  expect(texts).toEqual([
    ['Page one', 'Item one', 'Item two, first half'],
    ['second half', 'Item three'],
    ['Third page starts here', '', 'Continuous section text', ''],
    ['Fourth page'],
  ]);

  // The second half keeps the list's indentation but shows no number of its
  // own, so item three is still numbered 3.
  const markers = await pages.evaluateAll((sections) => sections.flatMap((section) => (
    [...section.querySelectorAll('article p')]
      .filter((paragraph) => [...paragraph.classList].some((name) => name.includes('-num-')))
      .map((paragraph) => ({
        text: paragraph.textContent.trim(),
        marker: getComputedStyle(paragraph, '::before').content !== 'none',
        indent: paragraph.getBoundingClientRect().left,
      }))
  )));
  expect(markers.map(({ text, marker }) => [text, marker])).toEqual([
    ['Item one', true],
    ['Item two, first half', true],
    ['second half', false],
    ['Item three', true],
  ]);
  const left = Object.fromEntries(markers.map(({ text, indent }) => [text, indent]));
  expect(left['second half']).toBe(left['Item three']);
});

test('asks the host which page to go to, so the prompt is the editor s own', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-headings.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#page-indicator').click();

  await expect.poll(async () => page.evaluate(() => window.__showDocxTest.messages
    .findLast((message) => message.type === 'requestGoToPage')?.pages)).toBe(1);
});

test('keeps the comments panel in Text mode, where the render has none', async ({ page }) => {
  // The panel used to be built by walking the rendered page, so switching to
  // Text mode emptied it — and reviewing comments is the reason the document
  // was opened. It reads what the document records now, so the mode is
  // irrelevant to what is listed.
  await page.goto('/scripts/webview-harness.html?fixture=with-comments.docx&mode=text');
  await expect(page.locator('#text-container')).toContainText('Reviewed Document');

  await page.locator('#comments-toggle').click();
  await expect(page.locator('#comments-sidebar')).toBeVisible();

  await expect(page.locator('#comments-list .comment-card')).toHaveCount(3);
  await expect(page.locator('#comments-list')).toContainText('Alice Reviewer');
  await expect(page.locator('#comments-list')).toContainText('Please clarify this sentence.');
  // Including the deleted text, which mammoth drops from the Text view entirely.
  await expect(page.locator('#comments-list')).toContainText('a deleted phrase');
});

test('follows comments and tracked insertions in both modes, and deletions in Visual mode', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-comments.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();
  await page.locator('#comments-toggle').click();

  // Visual mode renders anchors, so a card can be followed — each to the
  // element carrying its own id, rather than to the nth one on the page.
  await expect(page.locator('#comments-list .comment-anchored')).toHaveCount(3);
  await expect(page.locator('#visual-container [data-comment-id="0"]')).toHaveCount(1);
  await expect(page.locator('#visual-container ins[data-revision-id="1"]')).toHaveCount(1);
  await expect(page.locator('#visual-container del[data-revision-id="2"]')).toHaveCount(1);

  await page.locator('#mode-text').click();
  await expect(page.locator('#text-container')).toContainText('Reviewed Document');

  // Text mode anchors comments and tracked insertions to their blocks, while deletions are dropped from the page.
  await expect(page.locator('#comments-list .comment-card')).toHaveCount(3);
  await expect(page.locator('#comments-list .comment-anchored')).toHaveCount(2);
});

test('takes heading levels from the styles the document declares', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-headings.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#outline-toggle').click();
  await expect(page.locator('#outline-sidebar')).toBeVisible();

  const levels = await page.evaluate(() => [...document.querySelectorAll('#outline-list .outline-item')]
    .map((item) => ({
      text: item.textContent.trim(),
      level: [...item.classList].find((name) => name.startsWith('outline-level-')),
    })));

  // Title and Heading 1 are both level 1 in this document's styles; 1.1 is
  // Heading 2. The levels come from the styles, not from the words in a class.
  expect(levels.find((item) => item.text.includes('Main Document Title'))?.level)
    .toBe('outline-level-1');
  expect(levels.find((item) => item.text.includes('Chapter 1'))?.level)
    .toBe('outline-level-1');
  expect(levels.find((item) => item.text.includes('1.1 Installation'))?.level)
    .toBe('outline-level-2');
});

test('shows what the document says about itself', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#properties-toggle').click();
  await expect(page.locator('#properties-sidebar')).toBeVisible();

  // What simple.docx itself states, read by the host's parser.
  const panel = page.locator('#properties-list');
  await expect(panel).toContainText('ShowDocx sample document');
  await expect(panel).toContainText('ShowDocx');
  await expect(panel).toContainText('Revision');

  // A date is shown the way the reader's machine writes it, not as stored.
  await expect(panel).toContainText('2026');
  await expect(panel).not.toContainText('T11:30:03');

  await page.locator('#properties-close').click();
  await expect(page.locator('#properties-sidebar')).toBeHidden();
});

test('opens one sidebar at a time', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#outline-toggle').click();
  await expect(page.locator('#outline-sidebar')).toBeVisible();

  await page.locator('#properties-toggle').click();
  await expect(page.locator('#properties-sidebar')).toBeVisible();
  await expect(page.locator('#outline-sidebar')).toBeHidden();

  await page.locator('#comments-toggle').click();
  await expect(page.locator('#comments-sidebar')).toBeVisible();
  await expect(page.locator('#properties-sidebar')).toBeHidden();
});

test('tells the host how many pages it rendered', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await expect.poll(async () => page.evaluate(() => {
    const message = window.__showDocxTest.messages.findLast(
      (candidate) => candidate.type === 'documentStats',
    );
    return message?.pages ?? null;
  })).toBe(1);
});

test('does not claim a page count in Text mode, where there are no pages', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  expect(await page.evaluate(() => window.__showDocxTest.messages
    .some((candidate) => candidate.type === 'documentStats'))).toBe(false);
});

test('asks the host to copy, rather than converting a second time here', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#copy-md-button').click();
  await page.locator('#copy-text-button').click();
  await page.locator('#export-md-button').click();

  // The host holds the bytes and owns the converter, so these carry no payload:
  // one document must not have two different Markdown answers.
  await expect.poll(async () => page.evaluate(() => window.__showDocxTest.messages
    .filter((message) => ['copyMarkdown', 'copyText', 'exportMarkdown'].includes(message.type))
    .map((message) => `${message.type}:${Object.keys(message).length}`)))
    .toEqual(['copyMarkdown:1', 'copyText:1', 'exportMarkdown:1']);
});

test('fits the page to the panel and holds the fit as it is resized', async ({ page }) => {
  await page.setViewportSize({ width: 1000, height: 800 });
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  const fitted = async () => page.evaluate(() => {
    const element = document.getElementById('viewport');
    const sheet = document.querySelector('section.showdocx-visual').getBoundingClientRect();
    const view = element.getBoundingClientRect();
    const left = Math.round(sheet.left - view.left);
    const right = Math.round(view.right - sheet.right);
    return { left, right, overflows: element.scrollWidth > element.clientWidth };
  });

  await page.locator('#fit-button').click();
  await expect(page.locator('#fit-button')).toHaveAttribute('aria-label', /Fit width/);

  const wide = await fitted();
  expect(wide.overflows).toBe(false);
  expect(Math.abs(wide.left - wide.right)).toBeLessThanOrEqual(2);
  const wideZoom = await page.locator('#zoom-reset').textContent();

  // Narrowing the panel has to refit, not leave the page at the old width.
  await page.setViewportSize({ width: 650, height: 800 });
  await expect
    .poll(async () => page.locator('#zoom-reset').textContent())
    .not.toBe(wideZoom);
  const narrow = await fitted();
  expect(narrow.overflows).toBe(false);
  expect(Math.abs(narrow.left - narrow.right)).toBeLessThanOrEqual(2);
});

test('fits a whole page within the panel', async ({ page }) => {
  await page.setViewportSize({ width: 1300, height: 800 });
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#fit-button').click();
  await page.locator('#fit-button').click();
  await expect(page.locator('#fit-button')).toHaveAttribute('aria-label', /Fit page/);

  const layout = await page.evaluate(() => {
    const element = document.getElementById('viewport');
    const sheet = document.querySelector('section.showdocx-visual').getBoundingClientRect();
    return { pageHeight: sheet.height, viewportHeight: element.clientHeight };
  });
  expect(layout.pageHeight).toBeLessThanOrEqual(layout.viewportHeight);

  // The third click returns to a plain 100%.
  await page.locator('#fit-button').click();
  await expect(page.locator('#zoom-reset')).toHaveText('100%');
});

test('zooms with Ctrl and the wheel, which ends the fit', async ({ page }) => {
  await page.setViewportSize({ width: 1000, height: 800 });
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#fit-button').click();
  await expect(page.locator('#fit-button')).toHaveAttribute('aria-label', /Fit width/);

  await page.mouse.move(500, 400);
  await page.keyboard.down('Control');
  await page.mouse.wheel(0, -300);
  await page.keyboard.up('Control');

  // A zoom the reader chose replaces the fit, rather than being undone by it.
  await expect(page.locator('#zoom-reset')).not.toHaveText('100%');
  await expect(page.locator('#fit-button')).toHaveAttribute('aria-label', /click for fit width/);
});

test('hides the fit control where it would do nothing', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');
  await expect(page.locator('#fit-button')).toBeHidden();

  await page.locator('#mode-visual').click();
  await expect(page.locator('#fit-button')).toBeVisible();
});

test('keeps Text mode at 100% when switching from Visual Fit mode and refits on return', async ({ page }) => {
  await page.setViewportSize({ width: 1000, height: 800 });
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#fit-button').click();
  await expect(page.locator('#fit-button')).toHaveAttribute('aria-label', /Fit width/);
  await expect(page.locator('#zoom-reset')).not.toHaveText('100%');

  // Switching to Text mode hides #visual-container; Fit must not measure its
  // padding (40px) and blow Text mode up to 400%.
  await page.locator('#mode-text').click();
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');
  await expect(page.locator('#zoom-reset')).toHaveText('100%');
  expect(await page.locator('#zoom-surface').evaluate((el) => getComputedStyle(el).getPropertyValue('--showdocx-zoom').trim())).toBe('1');

  // Resizing while in Text mode triggers ResizeObserver -> refit(), which must
  // also leave Text mode at 100%.
  await page.setViewportSize({ width: 650, height: 800 });
  await page.waitForTimeout(100);
  await expect(page.locator('#zoom-reset')).toHaveText('100%');

  // Returning to Visual mode re-applies the stored Fit mode to the new width.
  await page.locator('#mode-visual').click();
  await expect(page.locator('#visual-container section')).toBeVisible();
  await expect(page.locator('#fit-button')).toHaveAttribute('aria-label', /Fit width/);
  await expect(page.locator('#zoom-reset')).not.toHaveText('100%');
  await expect(page.locator('#zoom-reset')).not.toHaveText('400%');
  expect(await page.evaluate(() => {
    const viewport = document.getElementById('viewport');
    return viewport.scrollWidth <= viewport.clientWidth;
  })).toBe(true);
});

test('switches to Visual mode when Fit commands are triggered in Text mode', async ({ page }) => {
  await page.setViewportSize({ width: 1000, height: 800 });
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  await page.evaluate(() => window.dispatchEvent(new MessageEvent('message', { data: { type: 'fitWidth' } })));
  await expect(page.locator('#visual-container section')).toBeVisible();
  await expect(page.locator('#mode-visual')).toHaveAttribute('aria-pressed', 'true');
  await expect(page.locator('#fit-button')).toBeVisible();
  await expect(page.locator('#fit-button')).toHaveAttribute('aria-label', /Fit width/);

  await page.locator('#mode-text').click();
  await expect(page.locator('#text-container')).toBeVisible();
  await page.evaluate(() => window.dispatchEvent(new MessageEvent('message', { data: { type: 'fitPage' } })));
  await expect(page.locator('#visual-container section')).toBeVisible();
  await expect(page.locator('#fit-button')).toHaveAttribute('aria-label', /Fit page/);
});

test('normalizes a restored Fit mode to 100% when opening in Text mode', async ({ page }) => {
  const saved = encodeURIComponent(JSON.stringify({
    mode: 'text',
    zoom: 400,
    scrollTop: 0,
    pageTheme: 'paper',
    fitMode: 'page',
  }));
  await page.goto(`/scripts/webview-harness.html?saved=${saved}`);
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');
  await expect(page.locator('#zoom-reset')).toHaveText('100%');
});

test('combines PDF and Print into a single toolbar control', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await expect(page.locator('#print-button')).toHaveCount(0);
  await expect(page.locator('#export-pdf-button')).toBeVisible();
  await expect(page.locator('#export-pdf-button')).toContainText('Print / PDF');
  const printLikeButtons = await page.locator('.showdocx-toolbar button').evaluateAll((buttons) => (
    buttons
      .filter((button) => /print|pdf/i.test(`${button.textContent ?? ''} ${button.getAttribute('aria-label') ?? ''}`))
      .map((button) => button.id)
  ));
  expect(printLikeButtons).toEqual(['export-pdf-button']);
});

for (const width of [800, 680, 480, 360]) {
  test(`keeps toolbar controls and search bar inside viewport at ${width}px width`, async ({ page }) => {
    await page.setViewportSize({ width, height: 800 });
    await page.goto('/scripts/webview-harness.html');
    await expect(page.locator('#visual-container section')).toBeVisible();

    const toolbarMetrics = await page.evaluate(() => {
      const toolbar = document.querySelector('.showdocx-toolbar');
      const rect = toolbar.getBoundingClientRect();
      return {
        scrollWidth: toolbar.scrollWidth,
        clientWidth: toolbar.clientWidth,
        bottom: rect.bottom,
      };
    });
    expect(toolbarMetrics.scrollWidth).toBeLessThanOrEqual(toolbarMetrics.clientWidth);

    if (width <= 680) {
      for (const selector of ['#export-button', '#export-md-button', '#export-pdf-button']) {
        const labelDisplay = await page.locator(`${selector} span:not(.codicon)`)
          .evaluate((el) => getComputedStyle(el).display);
        expect(labelDisplay).toBe('none');
      }
    }

    const controls = [
      '#mode-visual',
      '#mode-text',
      '#outline-toggle',
      '#comments-toggle',
      '#properties-toggle',
      '#search-toggle',
      '#export-button',
      '#export-md-button',
      '#export-pdf-button',
      '#copy-md-button',
      '#copy-text-button',
      '#page-theme-button',
      '#page-indicator',
      '#fit-button',
      '#zoom-out',
      '#zoom-reset',
      '#zoom-in',
    ];
    for (const selector of controls) {
      const box = await page.locator(selector).boundingBox();
      expect(box, `${selector} should be visible at ${width}px`).not.toBeNull();
      expect(box.width, `${selector} width at ${width}px`).toBeGreaterThan(0);
      expect(box.height, `${selector} height at ${width}px`).toBeGreaterThan(0);
      expect(box.x, `${selector} left edge at ${width}px`).toBeGreaterThanOrEqual(0);
      expect(box.x + box.width, `${selector} right edge at ${width}px`).toBeLessThanOrEqual(width);
    }

    await page.locator('#search-toggle').click();
    await expect(page.locator('#search-bar')).toBeVisible();
    const searchBox = await page.locator('#search-bar').boundingBox();
    expect(searchBox.x).toBeGreaterThanOrEqual(0);
    expect(searchBox.x + searchBox.width).toBeLessThanOrEqual(width);
    expect(searchBox.y).toBeGreaterThanOrEqual(toolbarMetrics.bottom - 1);
  });
}

for (const width of [260, 320]) {
  test(`keeps the search input usable and the sidebar header clickable at ${width}px width`, async ({ page }) => {
    await page.setViewportSize({ width, height: 800 });
    await page.goto('/scripts/webview-harness.html');
    await expect(page.locator('#visual-container section')).toBeVisible();

    await page.locator('#search-toggle').click();
    await expect(page.locator('#search-bar')).toBeVisible();
    await page.locator('#search-input').fill('a');
    await expect(page.locator('#search-clear')).toBeVisible();

    const inputBox = await page.locator('#search-input').boundingBox();
    expect(inputBox.width, `search input width at ${width}px`).toBeGreaterThanOrEqual(80);
    for (const selector of [
      '#search-input', '#search-clear', '#search-case', '#search-whole-word',
      '#search-prev', '#search-next', '#search-close',
    ]) {
      const box = await page.locator(selector).boundingBox();
      expect(box, `${selector} should be visible at ${width}px`).not.toBeNull();
      expect(box.x, `${selector} left edge at ${width}px`).toBeGreaterThanOrEqual(0);
      expect(box.x + box.width, `${selector} right edge at ${width}px`).toBeLessThanOrEqual(width);
    }

    // The search bar must not cover the open sidebar's header.
    await page.locator('#search-close').click();
    await page.locator('#outline-toggle').click();
    await expect(page.locator('#outline-sidebar')).toBeVisible();
    await page.locator('#search-toggle').click();
    await expect(page.locator('#search-bar')).toBeVisible();
    await page.locator('#outline-close').click({ timeout: 3000 });
    await expect(page.locator('#outline-sidebar')).toBeHidden();
  });
}

test('fills the editor height whatever the document is', async ({ page }) => {
  // A short document in Text mode is where this showed: the app shell declared
  // three grid rows for children of which only two are ever in flow, so the
  // main area took its content height and left the rest of the editor empty.
  await page.setViewportSize({ width: 1400, height: 900 });
  await page.goto('/scripts/webview-harness.html?fixture=with-images.docx&mode=text');
  await expect(page.locator('#text-container')).toContainText('Embedded Image');
  await page.locator('#outline-toggle').click();
  await expect(page.locator('#outline-sidebar')).toBeVisible();

  const layout = await page.evaluate(() => {
    const app = document.getElementById('app').getBoundingClientRect();
    const main = document.querySelector('.showdocx-main-area').getBoundingClientRect();
    const sidebar = document.getElementById('outline-sidebar').getBoundingClientRect();
    return {
      unusedBelow: Math.round(app.bottom - main.bottom),
      mainHeight: Math.round(main.height),
      sidebarHeight: Math.round(sidebar.height),
    };
  });

  expect(layout.unusedBelow).toBeLessThanOrEqual(1);
  expect(layout.sidebarHeight).toBe(layout.mainHeight);
});

test('makes room for the warnings panel without losing the height below it', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  await page.goto('/scripts/webview-harness.html?fixture=with-comments.docx&mode=text');
  await expect(page.locator('#text-container')).toContainText('Reviewed Document');

  await page.locator('#warnings-button').click();
  await expect(page.locator('#warnings-panel')).toBeVisible();

  const layout = await page.evaluate(() => {
    const app = document.getElementById('app').getBoundingClientRect();
    const warnings = document.getElementById('warnings-panel').getBoundingClientRect();
    const main = document.querySelector('.showdocx-main-area').getBoundingClientRect();
    return {
      unusedBelow: Math.round(app.bottom - main.bottom),
      mainStartsBelowWarnings: main.top >= warnings.bottom - 1,
    };
  });

  expect(layout.unusedBelow).toBeLessThanOrEqual(1);
  expect(layout.mainStartsBelowWarnings).toBe(true);
});

test('centres the page in the editor rather than against its left edge', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  const gaps = await page.evaluate(() => {
    const viewport = document.getElementById('viewport').getBoundingClientRect();
    const sheet = document.querySelector('section.showdocx-visual').getBoundingClientRect();
    return {
      viewportWidth: Math.round(viewport.width),
      left: Math.round(sheet.left - viewport.left),
      right: Math.round(viewport.right - sheet.right),
    };
  });

  // The viewport is a flex item: without flex:1 it sizes to one page and the
  // document sits against the left edge with the rest of the editor empty.
  expect(gaps.viewportWidth).toBeGreaterThan(1200);
  expect(Math.abs(gaps.left - gaps.right)).toBeLessThanOrEqual(2);
});

test('keeps the whole page reachable when zoomed past the editor width', async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  for (let step = 0; step < 10; step += 1) {
    await page.locator('#zoom-in').click();
  }
  await expect(page.locator('#zoom-reset')).toHaveText('200%');

  const layout = await page.evaluate(() => {
    const element = document.getElementById('viewport');
    const viewport = element.getBoundingClientRect();
    const sheet = document.querySelector('section.showdocx-visual').getBoundingClientRect();
    return {
      startsAt: Math.round(sheet.left - viewport.left),
      overflows: element.scrollWidth > element.clientWidth,
    };
  });

  // Scrolling only reveals content to the right, so anything at a negative
  // offset is content the reader can never get back to.
  expect(layout.startsAt).toBeGreaterThanOrEqual(0);
  expect(layout.overflows).toBe(true);
});

test('cycles the page theme and says which one is next', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  const app = page.locator('#app');
  const button = page.locator('#page-theme-button');

  await expect(app).toHaveAttribute('data-page-theme', 'paper');
  await expect(button).toHaveAttribute('aria-label', /Paper \(switch to Sepia\)/);

  await button.click();
  await expect(app).toHaveAttribute('data-page-theme', 'sepia');

  await button.click();
  await expect(app).toHaveAttribute('data-page-theme', 'dark');
  await expect(button).toHaveAttribute('aria-label', /Dark \(switch to Paper\)/);

  await button.click();
  await expect(app).toHaveAttribute('data-page-theme', 'paper');
});

test('darkens the page without inverting its artwork', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-images.docx&theme=dark');
  await expect(page.locator('#visual-container section')).toBeVisible();

  const filters = await page.evaluate(() => {
    const section = document.querySelector('#visual-container section');
    const image = document.querySelector('#visual-container img');
    return {
      page: getComputedStyle(section).filter,
      image: image ? getComputedStyle(image).filter : null,
    };
  });

  // The page is inverted; the image is inverted a second time, back to itself.
  expect(filters.page).toContain('invert(1)');
  expect(filters.image).toContain('invert(1)');
});

test('double-inverts embedded altChunk iframes and draws page border in dark theme and HC (O19)', async ({ page }) => {
  await serveDocument(page, 'links.docx', await linksDocument());
  await page.goto('/scripts/webview-harness.html?fixture=links.docx&theme=dark&vscodeTheme=hc-dark');
  await expect(page.locator('#visual-container section').first()).toBeVisible();
  await expect(page.locator('#visual-container iframe')).toHaveCount(1);

  const styles = await page.evaluate(() => {
    const section = document.querySelector('#visual-container section');
    const iframe = document.querySelector('#visual-container iframe');
    return {
      iframeFilter: getComputedStyle(iframe).filter,
      borderStyle: getComputedStyle(section).borderTopStyle,
      borderWidth: getComputedStyle(section).borderTopWidth,
    };
  });

  expect(styles.iframeFilter).toContain('invert(1)');
  expect(styles.borderStyle).toBe('solid');
  expect(styles.borderWidth).toBe('1px');
});

test('keeps visual comment popovers inside page bounds and search highlights readable in dark theme (O19)', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-comments.docx&theme=dark');
  await expect(page.locator('#visual-container section').first()).toBeVisible();

  await page.locator('#search-toggle').click();
  await page.locator('#search-input').fill('reviewer');
  await expect(page.locator('mark.showdocx-search-current')).toBeVisible();
  const markColors = await page.locator('mark.showdocx-search-current').evaluate((el) => {
    const s = getComputedStyle(el);
    return { bg: s.backgroundColor, color: s.color };
  });
  expect(markColors.color).toBe('rgb(255, 255, 255)');
  expect(markColors.bg).not.toBe('rgba(255, 152, 0, 0.85)');

  await page.locator('#visual-container .showdocx-visual-comment-ref').first().hover();
  const bounds = await page.evaluate(() => {
    const section = document.querySelector('#visual-container section').getBoundingClientRect();
    const popover = document.querySelector('#visual-container .showdocx-visual-comment-popover').getBoundingClientRect();
    return {
      fitsHorizontally: popover.left >= section.left && popover.right <= section.right,
      width: popover.width,
    };
  });
  expect(bounds.width).toBeGreaterThan(0);
  expect(bounds.fitsHorizontally).toBe(true);
});

test('syncs .active state on Properties/Search toggles and uses reading font in Text mode (O20)', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  const fontFamily = await page.locator('#text-container').evaluate((el) => getComputedStyle(el).fontFamily);
  expect(fontFamily).not.toMatch(/Cascadia Code|Consolas/i);

  await page.locator('#properties-toggle').click();
  await expect(page.locator('#properties-toggle')).toHaveClass(/\bactive\b/);
  await page.locator('#properties-close').click();
  await expect(page.locator('#properties-toggle')).not.toHaveClass(/\bactive\b/);

  await page.locator('#search-toggle').click();
  await expect(page.locator('#search-toggle')).toHaveClass(/\bactive\b/);
  await page.locator('#search-close').click();
  await expect(page.locator('#search-toggle')).not.toHaveClass(/\bactive\b/);
});

test('overlays sidebar drawer at narrow width and keeps search bar below open warnings panel (O23)', async ({ page }) => {
  await page.setViewportSize({ width: 480, height: 800 });
  await page.goto('/scripts/webview-harness.html?fixture=with-comments.docx&mode=text');
  await expect(page.locator('#text-container')).toContainText('Reviewed Document');

  await page.locator('#outline-toggle').click();
  await expect(page.locator('#outline-sidebar')).toBeVisible();
  const drawerLayout = await page.evaluate(() => ({
    sidebarPosition: getComputedStyle(document.getElementById('outline-sidebar')).position,
    viewportWidth: document.getElementById('viewport').getBoundingClientRect().width,
  }));
  expect(drawerLayout.sidebarPosition).toBe('absolute');
  expect(drawerLayout.viewportWidth).toBeGreaterThanOrEqual(470);
  await page.locator('#outline-close').click();

  await page.locator('#warnings-button').click();
  await expect(page.locator('#warnings-panel')).toBeVisible();
  await page.locator('#search-toggle').click();
  await expect(page.locator('#search-bar')).toBeVisible();

  const overlapCheck = await page.evaluate(() => {
    const warnings = document.getElementById('warnings-panel').getBoundingClientRect();
    const search = document.getElementById('search-bar').getBoundingClientRect();
    return {
      belowWarnings: search.top >= warnings.bottom - 1,
      leftEdge: search.left,
      rightEdge: search.right,
    };
  });
  expect(overlapCheck.belowWarnings).toBe(true);
  expect(overlapCheck.leftEdge).toBeGreaterThanOrEqual(0);
  expect(overlapCheck.rightEdge).toBeLessThanOrEqual(480);
});

test('wraps Text-mode tables for scrolling, filters Turkish outline headings, and exposes ARIA roles (O27)', async ({ page }) => {
  await serveDocument(page, 'turkish.docx', await turkishDocument());
  await page.goto('/scripts/webview-harness.html?fixture=turkish.docx&mode=text');
  await expect(page.locator('#text-container')).toContainText('hedef');

  await page.locator('#text-container').evaluate((el) => {
    el.insertAdjacentHTML('beforeend', '<h1>\u0130STANBUL B\u00f6lgesi</h1><h2>IRMAK</h2>');
  });
  await page.locator('#outline-toggle').click();
  await page.locator('#outline-sidebar .sidebar-filter-input').fill('istanbul');
  await expect(page.locator('#outline-list .outline-item')).toHaveCount(1);
  await expect(page.locator('#outline-list .outline-bullet')).toHaveAttribute('aria-hidden', 'true');
  await page.locator('#outline-sidebar .sidebar-filter-input').fill(`${String.fromCharCode(0x131)}rmak`);
  await expect(page.locator('#outline-list .outline-item')).toHaveCount(1);

  await expect(page.locator('.toolbar-group[role="group"]')).toHaveCount(4);
  await expect(page.locator('#loading')).toHaveAttribute('role', 'status');
  await expect(page.locator('#progress-track')).toHaveAttribute('role', 'progressbar');
  await expect(page.locator('#zoom-reset')).toHaveAttribute('aria-label', /Zoom 100%/);

  const tableDoc = new Document({
    sections: [{
      children: [
        new Table({
          rows: [
            new TableRow({
              children: [
                new TableCell({ children: [new Paragraph('Col 1')] }),
                new TableCell({ children: [new Paragraph('Col 2')] }),
              ],
            }),
          ],
        }),
      ],
    }],
  });
  await serveDocument(page, 'table.docx', await Packer.toBuffer(tableDoc));
  await page.goto('/scripts/webview-harness.html?fixture=table.docx&mode=text');
  await expect(page.locator('#text-container .table-scroll table')).toHaveCount(1);
  const tableDisplay = await page.locator('#text-container .table-scroll table')
    .evaluate((el) => getComputedStyle(el).display);
  expect(tableDisplay).toBe('table');
});

test('hides the page theme control where it would do nothing', async ({ page }) => {
  // Text mode is drawn in the editor's own colours.
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');
  await expect(page.locator('#page-theme-button')).toBeHidden();

  await page.locator('#mode-visual').click();
  await expect(page.locator('#page-theme-button')).toBeVisible();
});

test('opens a document where it was last left', async ({ page }) => {
  const saved = encodeURIComponent(JSON.stringify({
    mode: 'text',
    zoom: 150,
    scrollTop: 0,
    pageTheme: 'dark',
  }));
  await page.goto(`/scripts/webview-harness.html?saved=${saved}`);

  // The saved record wins over the configured defaults, which say visual/100%.
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');
  await expect(page.locator('#zoom-reset')).toHaveText('150%');
  await expect(page.locator('#app')).toHaveAttribute('data-page-theme', 'dark');
});

test('tells the host where the reader is, so it survives the editor closing', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#page-theme-button').click();
  await page.getByRole('button', { name: 'Zoom in' }).click();

  await expect.poll(async () => page.evaluate(() => {
    const message = window.__showDocxTest.messages.findLast(
      (candidate) => candidate.type === 'persistState',
    );
    return message ? { zoom: message.state.zoom, pageTheme: message.state.pageTheme } : null;
  }), { timeout: 5000 }).toEqual({ zoom: 110, pageTheme: 'sepia' });
});

test('comes back to where the reader was after the view is rebuilt', async ({ page }) => {
  // What a hidden tab costs once it is not kept rendered: the webview is built
  // again from scratch. The reading position has to survive that, or the memory
  // saving is paid for by losing the reader's place.
  await page.goto('/scripts/webview-harness.html?keepState=1');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#page-theme-button').click();
  await page.locator('#zoom-in').click();
  await page.locator('#mode-text').click();
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');
  await expect(page.locator('#zoom-reset')).toHaveText('110%');

  await page.reload();

  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');
  await expect(page.locator('#zoom-reset')).toHaveText('110%');
  await expect(page.locator('#app')).toHaveAttribute('data-page-theme', 'sepia');
  await expect(page.locator('#mode-text')).toHaveAttribute('aria-pressed', 'true');
});

test('leaves the reader where they are when the file changes on disk', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.getByRole('button', { name: 'Zoom in' }).click();
  await page.locator('#page-theme-button').click();
  await page.locator('#mode-text').click();
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  // Word rewrites a document several times while saving it. None of those may
  // put the reader back to the mode, zoom and theme they started at.
  await page.evaluate(() => window.__showDocxTest.reload());
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  await expect(page.locator('#zoom-reset')).toHaveText('110%');
  await expect(page.locator('#app')).toHaveAttribute('data-page-theme', 'sepia');
  await expect(page.locator('#text-container')).toBeVisible();
});

test('finds and navigates search matches in document', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  // Open search bar using the search toggle button
  await page.locator('#search-toggle').click();
  await expect(page.locator('#search-bar')).toBeVisible();

  // Search for "Sample"
  await page.locator('#search-input').fill('Sample');
  await expect(page.locator('#search-count')).not.toHaveText('0/0');
  await expect(page.locator('mark.showdocx-search-match')).toBeVisible();

  // Navigate matches
  await page.locator('#search-next').click();
  await expect(page.locator('mark.showdocx-search-current')).toBeVisible();

  // Close search with close button
  await page.locator('#search-close').click();
  await expect(page.locator('#search-bar')).toBeHidden();
  await expect(page.locator('mark.showdocx-search-match')).toHaveCount(0);
});

for (const mode of ['text', 'visual']) {
  test(`matches a phrase spanning inline formatting in ${mode} mode`, async ({ page }) => {
    const query = mode === 'text' ? '?mode=text' : '';
    await page.goto(`/scripts/webview-harness.html${query}`);
    await expect(page.locator('#zoom-frame')).toBeVisible();

    await page.locator('#search-toggle').click();
    // "includes" and "bold" sit in different runs: the phrase spans a <strong>.
    await page.locator('#search-input').fill('includes bold');

    await expect(page.locator('#search-count')).toHaveText('1/1');
    // One match, but one mark per text node it covers.
    await expect(page.locator('mark.showdocx-search-match')).toHaveCount(2);
    await page.locator('#search-next').click();
    await expect(page.locator('mark.showdocx-search-current')).toHaveCount(2);
  });
}

for (const mode of ['visual', 'text']) {
  test(`highlights the match itself in Turkish text in ${mode} mode`, async ({ page }) => {
    await serveDocument(page, 'turkish.docx', await turkishDocument());
    await page.goto(`/scripts/webview-harness.html?fixture=turkish.docx&mode=${mode}`);
    await expect(page.locator(mode === 'visual' ? '#visual-container' : '#text-container')).toContainText('hedef');
    const marks = () => page.locator('mark.showdocx-search-match').allTextContents();

    await page.keyboard.press('Control+f');
    await page.locator('#search-input').fill('hedef');
    await expect.poll(marks).toEqual(['hedef']);

    await page.locator('#search-input').fill('ab');
    await expect.poll(marks).toEqual(['ab']);

    // Typed without the dot, the way most keyboards make it easiest.
    await page.locator('#search-input').fill('istanbul');
    await expect.poll(marks).toEqual([`${String.fromCharCode(0x130)}STANBUL`]);

    await page.locator('#search-input').fill(`${String.fromCharCode(0x131)}rmak`);
    await expect.poll(marks).toEqual(['IRMAK']);
  });
}

test('does not match text hidden from the reader', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-comments.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#search-toggle').click();

  // The comment body and author live in a popover that is display:none until hover.
  await page.locator('#search-input').fill('Please clarify');
  await expect(page.locator('#search-count')).toHaveText('0/0');

  await page.locator('#search-input').fill('Alice Reviewer');
  await expect(page.locator('#search-count')).toHaveText('0/0');

  // Text the reader can actually see still matches.
  await page.locator('#search-input').fill('reviewer comment');
  await expect(page.locator('#search-count')).toHaveText('1/1');
});

test('extracts outline and navigates headings', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-headings.docx&mode=text');
  await expect(page.locator('#text-container')).toContainText('Main Document Title');

  // Toggle outline panel
  await page.locator('#outline-toggle').click();
  await expect(page.locator('#outline-sidebar')).toBeVisible();

  // Verify outline contains extracted headings
  await expect(page.locator('#outline-list .outline-item')).toHaveCount(5);
  await expect(page.locator('#outline-list')).toContainText('Chapter 1: Getting Started');
  await expect(page.locator('#outline-list')).toContainText('1.1 Installation');

  // Click on a heading
  await page.locator('#outline-list .outline-item', { hasText: '1.1 Installation' }).click();
  await expect(page.locator('#outline-list .outline-item.active')).toContainText('1.1 Installation');

  // Close outline
  await page.locator('#outline-close').click();
  await expect(page.locator('#outline-sidebar')).toBeHidden();
});

test('toggles comments sidebar and views notes', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  // Toggle comments panel
  await page.locator('#comments-toggle').click();
  await expect(page.locator('#comments-sidebar')).toBeVisible();

  // When no comments exist
  await expect(page.locator('#comments-sidebar')).toContainText('No comments or tracked changes');

  // Close comments
  await page.locator('#comments-close').click();
  await expect(page.locator('#comments-sidebar')).toBeHidden();
});

test('lists one card per annotation with the real author', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-comments.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await page.locator('#comments-toggle').click();
  await expect(page.locator('#comments-sidebar')).toBeVisible();

  // The fixture holds exactly one comment, one insertion and one deletion.
  await expect(page.locator('#comments-list .comment-card')).toHaveCount(3);
  await expect(page.locator('#comment-count')).toHaveText('3');

  const commentCard = page.locator('#comments-list .comment-comment');
  await expect(commentCard).toHaveCount(1);
  await expect(commentCard.locator('.comment-author')).toHaveText('Alice Reviewer');
  await expect(commentCard.locator('.comment-body')).toHaveText('Please clarify this sentence.');

  await expect(page.locator('#comments-list .comment-insertion .comment-body'))
    .toHaveText('an inserted phrase');
  await expect(page.locator('#comments-list .comment-deletion .comment-body'))
    .toHaveText('a deleted phrase');
});

test('leaves Ctrl+P to VS Code Quick Open', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  await page.keyboard.press('Control+p');
  expect(await page.evaluate(() => window.__showDocxTest.printCount)).toBe(0);
});

test('warns that the text view shows tracked changes as accepted', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-comments.docx&mode=text');
  await expect(page.locator('#text-container')).toContainText('Reviewed Document');

  await expect(page.locator('#warnings-button')).toBeVisible();
  await page.locator('#warnings-button').click();
  await expect(page.locator('#warnings-panel')).toContainText('tracked changes');

  // The deleted phrase is genuinely absent from the text view — hence the warning.
  await expect(page.locator('#text-container')).not.toContainText('a deleted phrase');
});

for (const mode of ['visual', 'text']) {
  test(`decides every link click itself in ${mode} mode, so the webview host opens none`, async ({ page }) => {
    await serveDocument(page, 'links.docx', await linksDocument());
    await page.goto(`/scripts/webview-harness.html?fixture=links.docx&mode=${mode}`);
    const container = page.locator(mode === 'visual' ? '#visual-container' : '#text-container');
    await expect(container).toContainText('Example site');

    const opened = () => page.evaluate(() => window.__showDocxTest.messages
      .filter((message) => message.type === 'openExternal')
      .map((message) => message.href));

    await container.getByText('Example site').click();
    await container.getByText('Write to us').click();
    await expect.poll(opened).toEqual(['https://example.com/spec', 'mailto:team@example.com']);

    // Neither of these may be followed: one would hand a URI to another
    // extension, the other would open a local file.
    await container.getByText('Clone this repository').click();
    await container.getByText('Local file').click();
    await container.getByText('Go to the target').click();
    await expect(container.getByText('The target paragraph')).toBeInViewport();

    expect(await opened()).toEqual(['https://example.com/spec', 'mailto:team@example.com']);
    expect(await page.evaluate(() => window.__showDocxTest.hostLinkClicks)).toEqual([]);
  });
}

test('keeps no followable href for a link the viewer would refuse', async ({ page }) => {
  await serveDocument(page, 'links.docx', await linksDocument());
  await page.goto('/scripts/webview-harness.html?fixture=links.docx');
  await expect(page.locator('#visual-container')).toContainText('Clone this repository');

  const hrefs = await page.locator('#visual-container a[href]').evaluateAll(
    (anchors) => anchors.map((anchor) => anchor.getAttribute('href')),
  );
  expect(hrefs).toContain('https://example.com/spec');
  expect(hrefs).toContain('mailto:team@example.com');
  expect(hrefs.some((href) => /^(vscode|file):/i.test(href))).toBe(false);
});

test('renders embedded HTML in a sandboxed frame', async ({ page }) => {
  await serveDocument(page, 'links.docx', await linksDocument());
  await page.goto('/scripts/webview-harness.html?fixture=links.docx');
  const frame = page.locator('#visual-container iframe');
  await expect(frame).toHaveCount(1);
  await expect(frame).toHaveAttribute('sandbox', '');
  await expect(page.frameLocator('#visual-container iframe').locator('body'))
    .toContainText('Embedded HTML chunk');
});

/**
 * Replays what the host sends for a document above 1 MB: the document in
 * chunks, and what the host read out of the package arriving whenever that
 * reading finished — here, before the last chunk.
 */
async function replayChunkedTransfer(page, { transferId, details, detailsTransferId = transferId }) {
  await page.evaluate(async ({ transferId, details, detailsTransferId }) => {
    const bytes = new Uint8Array(await (await fetch('/test/fixtures/with-headings.docx')).arrayBuffer());
    const base64 = (part) => btoa(String.fromCharCode(...part));
    const send = (data) => window.dispatchEvent(new MessageEvent('message', { data }));
    const settings = { defaultMode: 'visual', defaultZoom: 100, defaultPageTheme: 'paper', maxFileSizeMb: 100, autoReload: true };
    const size = 1024;
    const totalChunks = Math.ceil(bytes.length / size);
    send({ type: 'documentStart', transferId, fileName: 'with-headings.docx', fileSize: bytes.length, settings, reload: true, totalChunks });
    send({ type: 'documentDetails', transferId: detailsTransferId, ...details });
    for (let index = 0; index < totalChunks; index += 1) {
      send({ type: 'documentChunk', transferId, index, data: base64(bytes.subarray(index * size, (index + 1) * size)) });
    }
    send({ type: 'documentEnd', transferId });
  }, { transferId, details, detailsTransferId });
}

const replayedDetails = {
  properties: { title: 'Arrived early', creator: 'The host' },
  structure: { headingStyles: [{ styleId: 'Heading1', name: 'Heading 1', level: 1 }], comments: [], commentOrder: [], revisions: [] },
};

test('keeps what the host read even when it arrives before the document', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-headings.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await replayChunkedTransfer(page, { transferId: 2, details: replayedDetails });
  await expect(page.locator('#loading')).toBeHidden();

  await page.locator('#properties-toggle').click();
  await expect(page.locator('#properties-list')).toContainText('Arrived early');
  await page.locator('#outline-toggle').click();
  await expect(page.locator('#outline-list .outline-item').first()).toBeVisible();
});

test('ignores what the host read for a version it no longer shows', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-headings.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();
  await replayChunkedTransfer(page, { transferId: 3, details: replayedDetails });
  await expect(page.locator('#loading')).toBeHidden();

  // A slow read of an older version finishing last must not replace the facts.
  await page.evaluate(() => window.dispatchEvent(new MessageEvent('message', { data: {
    type: 'documentDetails', transferId: 2, properties: { title: 'Stale title' }, structure: undefined,
  } })));
  await page.locator('#properties-toggle').click();
  await expect(page.locator('#properties-list')).toContainText('Arrived early');
  await expect(page.locator('#properties-list')).not.toContainText('Stale title');
});

test('says which version a page count is for', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect.poll(() => page.evaluate(() => window.__showDocxTest.messages
    .filter((message) => message.type === 'documentStats')
    .map((message) => message.transferId))).toEqual([1]);
});

test('shows the mode the reader chose when they switch while a render runs', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=large-file.docx');
  await expect(page.locator('#visual-container section').first()).toBeVisible();
  await page.evaluate(() => window.__showDocxTest.reload());
  await page.locator('#mode-text').click();
  await page.locator('#mode-visual').click();
  await page.locator('#mode-text').click();

  await expect(page.locator('#loading')).toBeHidden({ timeout: 20_000 });
  await expect(page.locator('#mode-text')).toHaveAttribute('aria-pressed', 'true');
  await expect(page.locator('#text-container')).toBeVisible();
  await expect(page.locator('#visual-container')).toBeHidden();
});

test('shows the error state when a chunked transfer loses chunks', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?transfer=broken');

  await expect(page.locator('#error-state')).toBeVisible();
  await expect(page.locator('#loading')).toBeHidden();
  await expect(page.locator('#retry-button')).toBeVisible();
});

test('shows a user-safe error for corrupted documents', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=corrupted.docx');

  await expect(page.locator('#error-state')).toBeVisible();
  const message = page.locator('#error-message');
  await expect(message).not.toContainText(' at ');
  await expect(message).not.toContainText('node_modules');
});

test('leaves Ctrl+Shift+F free for global search while keeping Ctrl+F and restoring focus on Escape', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  const ctrlShiftFPrevented = await page.evaluate(() => {
    const event = new window.KeyboardEvent('keydown', {
      key: 'F',
      ctrlKey: true,
      shiftKey: true,
      cancelable: true,
    });
    window.dispatchEvent(event);
    return event.defaultPrevented;
  });
  expect(ctrlShiftFPrevented).toBe(false);
  await expect(page.locator('#search-bar')).toBeHidden();

  await page.locator('#viewport').focus();
  await page.keyboard.press('Control+f');
  await expect(page.locator('#search-bar')).toBeVisible();
  await expect(page.locator('#search-toggle')).toHaveAttribute('aria-expanded', 'true');
  await expect(page.locator('#search-count')).toHaveAttribute('aria-live', 'polite');

  await page.keyboard.press('Escape');
  await expect(page.locator('#search-bar')).toBeHidden();
  await expect(page.locator('#search-toggle')).toHaveAttribute('aria-expanded', 'false');
  expect(await page.evaluate(() => document.activeElement?.id)).toBe('viewport');
});

test('supports keyboard navigation, ARIA states, and focus restoration in comments and outline panels', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-comments.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  const commentsToggle = page.locator('#comments-toggle');
  await expect(commentsToggle).toHaveAttribute('aria-controls', 'comments-sidebar');
  await expect(commentsToggle).toHaveAttribute('aria-expanded', 'false');
  await expect(commentsToggle).toHaveAttribute('aria-label', /\(3\)/);

  await commentsToggle.focus();
  await page.keyboard.press('Enter');
  await expect(page.locator('#comments-sidebar')).toBeVisible();
  await expect(commentsToggle).toHaveAttribute('aria-expanded', 'true');
  await expect(page.locator('.comments-filter-btn[data-comment-filter="all"]')).toHaveAttribute('aria-pressed', 'true');
  await expect(page.locator('.comments-filter-btn[data-comment-filter="changes"]')).toHaveAttribute('aria-pressed', 'false');

  const anchoredTags = await page.locator('#comments-list .comment-anchored').evaluateAll(
    (cards) => cards.map((card) => card.tagName),
  );
  expect(anchoredTags).toEqual(['BUTTON', 'BUTTON', 'BUTTON']);

  await page.keyboard.press('Escape');
  await expect(page.locator('#comments-sidebar')).toBeHidden();
  await expect(commentsToggle).toHaveAttribute('aria-expanded', 'false');
  expect(await page.evaluate(() => document.activeElement?.id)).toBe('comments-toggle');
});

test('supports WAI-ARIA menu roles, roving tabindex, and Escape focus restore in context menu', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-headings.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await openMenuOn(page, 'Installation');
  await expect(page.locator('#context-menu [role="menuitem"]')).toHaveCount(4);
  await expect(page.locator('#context-menu [role="separator"]')).toHaveCount(1);

  const initialTabs = await page.locator('#context-menu [role="menuitem"]').evaluateAll(
    (items) => items.map((item) => item.getAttribute('tabindex')),
  );
  expect(initialTabs).toEqual(['0', '-1', '-1', '-1']);

  await page.keyboard.press('ArrowDown');
  const afterDownTabs = await page.locator('#context-menu [role="menuitem"]').evaluateAll(
    (items) => items.map((item) => item.getAttribute('tabindex')),
  );
  expect(afterDownTabs).toEqual(['-1', '0', '-1', '-1']);

  await page.keyboard.press('Escape');
  await expect(page.locator('#context-menu')).toBeHidden();
  expect(await page.evaluate(() => document.activeElement?.id)).toBe('viewport');
});

test('respects prefers-reduced-motion and forced-colors media features', async ({ page }) => {
  await page.emulateMedia({ reducedMotion: 'reduce', forcedColors: 'active' });
  await page.goto('/scripts/webview-harness.html?mode=text');
  await expect(page.locator('#text-container')).toContainText('ShowDocx Sample');

  const spinnerAnimation = await page.locator('.spinner').evaluate(
    (el) => getComputedStyle(el).animationName,
  );
  expect(spinnerAnimation).toBe('none');

  await page.locator('#search-toggle').click();
  await page.locator('#search-input').fill('ShowDocx');
  await expect(page.locator('mark.showdocx-search-current')).toBeVisible();
  const markOutline = await page.locator('mark.showdocx-search-current').evaluate(
    (el) => getComputedStyle(el).outlineStyle,
  );
  expect(markOutline).toBe('solid');
});

/**
 * Selects a paragraph and opens the menu inside it. Right-clicking outside a
 * selection collapses it, in the viewer as in any editor, so the click has to
 * land on what was selected.
 */
async function openMenuOn(page, phrase) {
  const paragraph = page.locator('#visual-container p', { hasText: phrase }).first();
  await selectText(page, phrase);
  const box = await paragraph.boundingBox();
  await page.mouse.click(box.x + Math.min(10, box.width / 2), box.y + box.height / 2, {
    button: 'right',
  });
  await expect(page.locator('#context-menu')).toBeVisible();
}

/** Selects the first paragraph containing a phrase, the way a reader would. */
async function selectText(page, phrase) {
  await page.evaluate((needle) => {
    const element = [...document.querySelectorAll('#visual-container p')]
      .find((paragraph) => paragraph.textContent.includes(needle));
    if (!element) {
      throw new Error(`no paragraph contains ${needle}`);
    }
    const range = document.createRange();
    range.selectNodeContents(element);
    const selection = window.getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
  }, phrase);
}

/*
 * Recovering from a failed load: the host reporting an error, the reader
 * asking to try again, and a chunked transfer that stops arriving.
 */
const recoverySettings = { defaultMode: 'visual', defaultZoom: 100, defaultPageTheme: 'paper', maxFileSizeMb: 100, autoReload: true };

/** Splits simple.docx into `count` chunks the page can send itself, and returns its size. */
async function prepareChunks(page, count) {
  return page.evaluate(async (count) => {
    const bytes = new Uint8Array(await (await fetch('/test/fixtures/simple.docx')).arrayBuffer());
    const size = Math.ceil(bytes.byteLength / count);
    window.__recoveryChunks = Array.from({ length: count }, (_, index) => bytes.slice(index * size, (index + 1) * size));
    window.__recoveryBytes = bytes;
    return bytes.byteLength;
  }, count);
}

async function fromHost(page, data) {
  await page.evaluate((data) => window.dispatchEvent(new MessageEvent('message', { data })), data);
}

async function sendChunk(page, transferId, index) {
  await page.evaluate(({ transferId, index }) => window.dispatchEvent(new MessageEvent('message', {
    data: { type: 'documentChunk', transferId, index, data: window.__recoveryChunks[index] },
  })), { transferId, index });
}

async function startTransfer(page, transferId, fileSize, totalChunks) {
  await fromHost(page, {
    type: 'documentStart', transferId, fileName: 'simple.docx', fileSize, settings: recoverySettings, reload: true, totalChunks,
  });
}

/** Sends the rest of a transfer the view should no longer be waiting for, and checks it stays failed. */
async function expectLateTransferIgnored(page, transferId, indices) {
  for (const index of indices) {
    await sendChunk(page, transferId, index);
  }
  await fromHost(page, { type: 'documentEnd', transferId });
  // Had the transfer been kept, these valid bytes would render and hide the error.
  await page.waitForTimeout(1_000);
  await expect(page.locator('#error-state')).toBeVisible();
  const stats = await page.evaluate((transferId) => window.__showDocxTest.messages
    .filter((message) => message.type === 'documentStats' && message.transferId === transferId).length, transferId);
  expect(stats).toBe(0);
}

test('shows the error the host reports and drops the transfer it interrupted', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();
  const fileSize = await prepareChunks(page, 2);

  await startTransfer(page, 2, fileSize, 2);
  await fromHost(page, { type: 'hostError', message: 'ShowDocx could not reload simple.docx: the file is locked.' });

  await expect(page.locator('#error-state')).toBeVisible();
  await expect(page.locator('#error-message')).toHaveText('ShowDocx could not reload simple.docx: the file is locked.');
  await expect(page.locator('#loading')).toBeHidden();
  await expect(page.locator('#retry-button')).toBeVisible();
  await expectLateTransferIgnored(page, 2, [0, 1]);
});

test('falls back to its own words when the host reports an error without one', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await fromHost(page, { type: 'hostError' });

  await expect(page.locator('#error-message')).toHaveText('ShowDocx could not reload the document.');
});

test('asks the host to try again and shows the document it sends back', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=corrupted.docx');
  await expect(page.locator('#error-state')).toBeVisible();

  await page.locator('#retry-button').click();

  await expect(page.locator('#loading')).toBeVisible();
  await expect(page.locator('#error-state')).toBeHidden();
  await expect.poll(() => page.evaluate(() => window.__showDocxTest.messages
    .filter((message) => message.type === 'retry').length)).toBe(1);

  // What the host does on retry: read the file again and send it.
  const fileSize = await prepareChunks(page, 1);
  await page.evaluate((fileSize) => window.dispatchEvent(new MessageEvent('message', { data: {
    type: 'document', transferId: 2, fileName: 'simple.docx', fileSize, reload: true,
    settings: { defaultMode: 'visual', defaultZoom: 100, defaultPageTheme: 'paper', maxFileSizeMb: 100, autoReload: true },
    data: window.__recoveryBytes,
  } })), fileSize);

  await expect(page.locator('#visual-container section')).toBeVisible();
  await expect(page.locator('#error-state')).toBeHidden();
  await expect(page.locator('#loading')).toBeHidden();
});

test('gives up on a chunked transfer that stops arriving, but not on a slow one', async ({ page }) => {
  await page.clock.install();
  await page.goto('/scripts/webview-harness.html');
  await expect(page.locator('#visual-container section')).toBeVisible();
  const fileSize = await prepareChunks(page, 3);

  await startTransfer(page, 2, fileSize, 3);
  await sendChunk(page, 2, 0);
  await page.clock.fastForward(29_000);
  await expect(page.locator('#error-state')).toBeHidden();

  // Each chunk restarts the wait, so a slow but steady transfer is not cut short.
  await sendChunk(page, 2, 1);
  await page.clock.fastForward(29_000);
  await expect(page.locator('#error-state')).toBeHidden();
  await expect(page.locator('#loading')).toContainText('2/3');

  await page.clock.fastForward(2_000);
  await expect(page.locator('#error-state')).toBeVisible();
  await expect(page.locator('#error-message')).toContainText('stopped responding');
  await expect(page.locator('#retry-button')).toBeVisible();
  // The host is told, so the failure reaches its log.
  const reported = await page.evaluate(() => window.__showDocxTest.messages
    .filter((message) => message.type === 'error')
    .map((message) => message.message));
  expect(reported).toEqual(['The document transfer stopped responding. Try reloading the document.']);

  await expectLateTransferIgnored(page, 2, [2]);
});

test('transfers selected text on Ctrl+F, supports Match Case / Whole Word / Clear / F3, and highlights 0/0 (O48)', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=with-headings.docx');
  await expect(page.locator('#visual-container section')).toBeVisible();

  await selectText(page, 'Installation');
  await page.keyboard.press('Control+f');
  await expect(page.locator('#search-bar')).toBeVisible();
  await expect(page.locator('#search-input')).toHaveValue(/Installation/);
  await expect(page.locator('#search-clear')).toBeVisible();

  await page.locator('#search-input').fill('install');
  await expect(page.locator('#search-count')).toHaveText('1/2');

  await page.locator('#search-case').click();
  await expect(page.locator('#search-case')).toHaveAttribute('aria-pressed', 'true');
  await expect(page.locator('#search-count')).toHaveText('0/0');
  await expect(page.locator('#search-bar')).toHaveClass(/\bsearch-no-matches\b/);

  await page.locator('#search-case').click();
  await page.locator('#search-whole-word').click();
  await expect(page.locator('#search-whole-word')).toHaveAttribute('aria-pressed', 'true');
  await expect(page.locator('#search-count')).toHaveText('0/0');

  await page.locator('#search-input').fill('Installation');
  await expect(page.locator('#search-count')).toHaveText('1/2');
  await page.keyboard.press('F3');
  await expect(page.locator('#search-count')).toHaveText('2/2');
  await page.keyboard.press('Shift+F3');
  await expect(page.locator('#search-count')).toHaveText('1/2');

  await page.locator('#search-clear').click();
  await expect(page.locator('#search-input')).toHaveValue('');
  await expect(page.locator('#search-clear')).toBeHidden();
});

test('locks document toolbar controls in error state while keeping Retry enabled (O48)', async ({ page }) => {
  await page.goto('/scripts/webview-harness.html?fixture=corrupted.docx');
  await expect(page.locator('#error-state')).toBeVisible();

  for (const selector of [
    '#mode-visual',
    '#mode-text',
    '#outline-toggle',
    '#comments-toggle',
    '#properties-toggle',
    '#search-toggle',
    '#export-button',
    '#export-md-button',
    '#export-pdf-button',
    '#copy-md-button',
    '#copy-text-button',
    '#zoom-in',
    '#zoom-reset',
    '#zoom-out',
  ]) {
    await expect(page.locator(selector)).toBeDisabled();
  }
  await expect(page.locator('#retry-button')).toBeEnabled();
});

test('preserves Subtitle, custom w:outlineLvl, and levels 7-9 in Text mode Outline with progressive indentation (O49)', async ({ page }) => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    + '<Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    + '</Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    + '</Relationships>');
  zip.file('word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    + '</Relationships>');
  zip.file('word/styles.xml', `<w:styles ${W}>`
    + '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Kop1"><w:name w:val="Overskrift 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Deep7"><w:name w:val="Deep 7"/><w:pPr><w:outlineLvl w:val="6"/></w:pPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Deep8"><w:name w:val="Deep 8"/><w:pPr><w:outlineLvl w:val="7"/></w:pPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Deep9"><w:name w:val="Deep 9"/><w:pPr><w:outlineLvl w:val="8"/></w:pPr></w:style>'
    + '</w:styles>');
  zip.file('word/document.xml', `<w:document ${W}><w:body>`
    + '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>Doc Title</w:t></w:r></w:p>'
    + '<w:p><w:pPr><w:pStyle w:val="Subtitle"/></w:pPr><w:r><w:t>Doc Subtitle</w:t></w:r></w:p>'
    + '<w:p><w:pPr><w:pStyle w:val="Kop1"/></w:pPr><w:r><w:t>Localized Heading</w:t></w:r></w:p>'
    + '<w:p><w:pPr><w:pStyle w:val="Deep7"/></w:pPr><w:r><w:t>Depth 7</w:t></w:r></w:p>'
    + '<w:p><w:pPr><w:pStyle w:val="Deep8"/></w:pPr><w:r><w:t>Depth 8</w:t></w:r></w:p>'
    + '<w:p><w:pPr><w:pStyle w:val="Deep9"/></w:pPr><w:r><w:t>Depth 9</w:t></w:r></w:p>'
    + '</w:body></w:document>');

  await serveDocument(page, 'custom-outline.docx', await zip.generateAsync({ type: 'nodebuffer' }));
  await page.goto('/scripts/webview-harness.html?fixture=custom-outline.docx&mode=text');
  await expect(page.locator('#text-container')).toContainText('Doc Subtitle');

  await page.locator('#outline-toggle').click();
  await expect(page.locator('#outline-list .outline-item')).toHaveCount(6);
  const paddings = await page.locator('#outline-list .outline-item').evaluateAll((items) => items.map((el) => ({
    text: el.textContent.trim(),
    level: [...el.classList].find((name) => name.startsWith('outline-level-')),
    paddingLeft: Number.parseFloat(getComputedStyle(el).paddingLeft),
  })));
  expect(paddings.map((item) => item.level)).toEqual([
    'outline-level-1',
    'outline-level-2',
    'outline-level-1',
    'outline-level-7',
    'outline-level-8',
    'outline-level-9',
  ]);
  expect(paddings[4].paddingLeft).toBeGreaterThan(paddings[3].paddingLeft);
  expect(paddings[5].paddingLeft).toBeGreaterThan(paddings[4].paddingLeft);
});
