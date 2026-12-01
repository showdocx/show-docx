import { strict as assert } from 'node:assert';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import * as mammoth from 'mammoth';
import { describe, it } from 'mocha';
import {
  MC_NAMESPACE,
  SUPPORTED_MC_NAMESPACES,
  WELL_KNOWN_PREFIX_URIS,
} from '../../shared/ooxmlCompatibility';
import { readHeadingStyles } from '../../src/text/documentStructure';
import {
  OutlineController,
  buildTextStyleMap,
  escapeStyleClass,
  filterOutlineItems,
  findActiveOutlineIndex,
  parseHeadingStylesXml,
} from '../../webview-src/outline';
import type { OutlineItem } from '../../webview-src/outline';

function makeOutlineItem(title: string, level = 1): OutlineItem {
  return {
    title,
    level,
    element: {} as HTMLElement,
  };
}

describe('Outline filtering and scroll-spy', () => {
  describe('filterOutlineItems', () => {
    const items: OutlineItem[] = [
      makeOutlineItem('1. Introduction', 1),
      makeOutlineItem('1.1 System Architecture', 2),
      makeOutlineItem('2. Security   and   Privacy', 1),
    ];

    it('returns all items with their original indices when the query is blank', () => {
      const result = filterOutlineItems(items, '   ');

      assert.equal(result.length, 3);
      assert.deepEqual(result.map((entry) => entry.index), [0, 1, 2]);
    });

    it('filters case-insensitively with normalized whitespace and keeps original indices', () => {
      const result = filterOutlineItems(items, '  SECURITY and privacy ');

      assert.equal(result.length, 1);
      assert.equal(result[0]?.index, 2);
      assert.equal(result[0]?.item.title, '2. Security   and   Privacy');
    });

    it('returns an empty array when no heading matches', () => {
      assert.deepEqual(filterOutlineItems(items, 'appendix'), []);
    });

    it('matches Turkish dotted and dotless I foldings regardless of query or heading case (O27)', () => {
      const turkish: OutlineItem[] = [
        makeOutlineItem('\u0130STANBUL B\u00f6lgesi', 1),
        makeOutlineItem('IRMAK Kenar\u0131', 2),
        makeOutlineItem('I\u0307letis\u0327im', 2),
      ];

      assert.deepEqual(
        filterOutlineItems(turkish, 'istanbul').map((entry) => entry.index),
        [0],
      );
      assert.deepEqual(
        filterOutlineItems(turkish, `${String.fromCharCode(0x131)}rmak`).map((entry) => entry.index),
        [1],
      );
      assert.deepEqual(
        filterOutlineItems(turkish, 'iletis\u0327im').map((entry) => entry.index),
        [2],
      );
    });
  });

  describe('findActiveOutlineIndex', () => {
    it('returns -1 when there are no headings', () => {
      assert.equal(findActiveOutlineIndex([], 0), -1);
      assert.equal(findActiveOutlineIndex([], 500), -1);
    });

    it('returns 0 when scrolled above the first heading', () => {
      assert.equal(findActiveOutlineIndex([120, 400, 800], 0), 0);
    });

    it('returns the last heading whose offset is within scrollTop + activationOffset', () => {
      const offsets = [50, 300, 650, 1000];

      assert.equal(findActiveOutlineIndex(offsets, 40, 24), 0);
      assert.equal(findActiveOutlineIndex(offsets, 280, 24), 1);
      assert.equal(findActiveOutlineIndex(offsets, 640, 24), 2);
      assert.equal(findActiveOutlineIndex(offsets, 1200, 24), 3);
    });

    it('resolves duplicate offsets and large heading lists cleanly via binary search (O47)', () => {
      assert.equal(findActiveOutlineIndex([100, 100, 100, 300], 80, 24), 2);
      const many = Array.from({ length: 10_000 }, (_, index) => index * 100);
      assert.equal(findActiveOutlineIndex(many, 543_200, 24), 5432);
      assert.equal(findActiveOutlineIndex(many, 999_999, 24), 9999);
    });
  });

  describe('escapeStyleClass', () => {
    it('normalizes spaces, dots, and ampersands the way docx-preview does', () => {
      assert.equal(escapeStyleClass('Heading 1'), 'heading-1');
      assert.equal(escapeStyleClass('Section.Title & Sub'), 'section-title-and-sub');
    });
  });
});

describe('OutlineController ARIA, focus, and reduced-motion behavior', () => {
  type Listener = (event: unknown) => void;

  class FakeClassList {
    private readonly values = new Set<string>();
    public constructor(initial: readonly string[] = []) {
      for (const name of initial) {
        this.values.add(name);
      }
    }
    public add(name: string): void { this.values.add(name); }
    public remove(name: string): void { this.values.delete(name); }
    public contains(name: string): boolean { return this.values.has(name); }
    public toggle(name: string, force?: boolean): boolean {
      const next = force ?? !this.values.has(name);
      if (next) {
        this.values.add(name);
      } else {
        this.values.delete(name);
      }
      return next;
    }
    public [Symbol.iterator](): Iterator<string> {
      return this.values[Symbol.iterator]();
    }
  }

  class FakeElement {
    public readonly tagName: string;
    public readonly classList: FakeClassList;
    public readonly children: FakeElement[] = [];
    public readonly attributes = new Map<string, string>();
    public readonly dataset: Record<string, string> = {};
    public readonly listeners = new Map<string, Listener[]>();
    public parentElement: FakeElement | null = null;
    public type = '';
    public title = '';
    public placeholder = '';
    public value = '';
    public textContent = '';
    public isConnected = true;
    public scrollCalls: Array<{ behavior?: string; block?: string }> = [];

    public constructor(
      tagName: string,
      private readonly onFocus: (el: FakeElement) => void,
      initialClasses: readonly string[] = [],
    ) {
      this.tagName = tagName.toUpperCase();
      this.classList = new FakeClassList(initialClasses);
    }

    public set className(value: string) {
      for (const token of value.split(/\s+/).filter(Boolean)) {
        this.classList.add(token);
      }
    }

    public setAttribute(name: string, value: string): void {
      this.attributes.set(name, value);
      if (name === 'data-outline-index') {
        this.dataset.outlineIndex = value;
      }
    }

    public getAttribute(name: string): string | null {
      return this.attributes.get(name) ?? null;
    }

    public removeAttribute(name: string): void {
      this.attributes.delete(name);
    }

    public appendChild(child: FakeElement): FakeElement {
      child.parentElement = this;
      this.children.push(child);
      return child;
    }

    public append(...nodes: FakeElement[]): void {
      for (const node of nodes) {
        this.appendChild(node);
      }
    }

    public insertBefore(node: FakeElement, reference: FakeElement | null): FakeElement {
      node.parentElement = this;
      const idx = reference ? this.children.indexOf(reference) : -1;
      if (idx >= 0) {
        this.children.splice(idx, 0, node);
      } else {
        this.children.push(node);
      }
      return node;
    }

    public replaceChildren(...nodes: FakeElement[]): void {
      this.children.length = 0;
      this.append(...nodes);
    }

    public addEventListener(type: string, listener: Listener): void {
      const list = this.listeners.get(type) ?? [];
      list.push(listener);
      this.listeners.set(type, list);
    }

    public dispatch(type: string, event: Record<string, unknown> = {}): void {
      for (const listener of this.listeners.get(type) ?? []) {
        listener(event);
      }
    }

    public contains(target: unknown): boolean {
      if (target === this) {
        return true;
      }
      return this.children.some((child) => child.contains(target));
    }

    public closest(selector: string): FakeElement | null {
      if (selector === '.hidden' && this.classList.contains('hidden')) {
        return this;
      }
      let current = this.parentElement;
      while (current) {
        if (selector === '.hidden' && current.classList.contains('hidden')) {
          return current;
        }
        current = current.parentElement;
      }
      return null;
    }

    public querySelector(selector: string): FakeElement | null {
      return this.querySelectorAll(selector)[0] ?? null;
    }

    public querySelectorAll(selector: string): FakeElement[] {
      if (selector === '.outline-item') {
        return this.children.filter((child) => child.classList.contains('outline-item'));
      }
      return this.children.filter((child) => /^H[1-6]$/.test(child.tagName));
    }

    public focus(): void {
      this.onFocus(this);
    }

    public scrollIntoView(options?: { behavior?: string; block?: string }): void {
      this.scrollCalls.push(options ?? {});
    }
  }

  it('tracks aria-expanded, aria-current, reduced-motion scrolling, and Escape focus restore', () => {
    const globals = globalThis as Record<string, unknown>;
    const saved = {
      document: globals.document,
      window: globals.window,
      HTMLElement: globals.HTMLElement,
      HTMLButtonElement: globals.HTMLButtonElement,
      CSS: globals.CSS,
    };

    let activeElement: FakeElement | null = null;
    const setActive = (el: FakeElement | null) => {
      activeElement = el;
    };

    const sidebar = new FakeElement('aside', setActive, ['hidden']);
    const list = new FakeElement('nav', setActive);
    const closeButton = new FakeElement('button', setActive);
    sidebar.append(list, closeButton);
    const toggleButton = new FakeElement('button', setActive);
    const viewport = new FakeElement('main', setActive);
    const container = new FakeElement('div', setActive);
    const h1 = new FakeElement('h1', setActive);
    h1.textContent = 'Chapter 1';
    const h2 = new FakeElement('h2', setActive);
    h2.textContent = '1.1 Setup';
    container.append(h1, h2);

    const byId: Record<string, FakeElement> = {
      'outline-sidebar': sidebar,
      'outline-list': list,
      'outline-close': closeButton,
      'outline-toggle': toggleButton,
      viewport,
    };

    globals.HTMLElement = FakeElement;
    globals.HTMLButtonElement = FakeElement;
    globals.CSS = { escape: (value: string) => value };
    globals.window = {
      matchMedia: (query: string) => ({
        matches: query.includes('prefers-reduced-motion'),
      }),
    };
    globals.document = {
      body: new FakeElement('body', setActive),
      documentElement: new FakeElement('html', setActive),
      get activeElement() {
        return activeElement;
      },
      getElementById: (id: string) => byId[id] ?? null,
      createElement: (tag: string) => new FakeElement(tag, setActive),
    };

    try {
      const controller = new OutlineController(() => container as unknown as HTMLElement);
      assert.equal(toggleButton.getAttribute('aria-controls'), 'outline-sidebar');
      assert.equal(toggleButton.getAttribute('aria-expanded'), 'false');

      const getActive = (): FakeElement | null => activeElement;
      setActive(toggleButton);
      controller.open();
      assert.equal(toggleButton.getAttribute('aria-expanded'), 'true');
      assert.equal(getActive()?.tagName, 'INPUT');

      controller.selectItem(1);
      assert.equal(h2.scrollCalls.length, 1);
      assert.equal(h2.scrollCalls[0]?.behavior, 'auto');
      assert.equal(list.children[0]?.children[0]?.getAttribute('aria-hidden'), 'true');
      assert.equal(list.children[0]?.getAttribute('aria-current'), null);
      assert.equal(list.children[1]?.getAttribute('aria-current'), 'location');

      sidebar.dispatch('keydown', {
        key: 'Escape',
        preventDefault: () => undefined,
        stopPropagation: () => undefined,
      });
      assert.equal(controller.isOpen, false);
      assert.equal(toggleButton.getAttribute('aria-expanded'), 'false');
      assert.equal(getActive(), toggleButton);
    } finally {
      globals.document = saved.document;
      globals.window = saved.window;
      globals.HTMLElement = saved.HTMLElement;
      globals.HTMLButtonElement = saved.HTMLButtonElement;
      globals.CSS = saved.CSS;
    }
  });

  it('outlines a document of many headings in linear containment checks, leaving out headings nested in others', () => {
    const globals = globalThis as Record<string, unknown>;
    const saved = {
      document: globals.document,
      window: globals.window,
      HTMLElement: globals.HTMLElement,
      HTMLButtonElement: globals.HTMLButtonElement,
      CSS: globals.CSS,
    };

    let headingContainsCalls = 0;
    class CountingHeadingElement extends FakeElement {
      public override contains(target: unknown): boolean {
        headingContainsCalls += 1;
        return super.contains(target);
      }
    }

    /** Matches headings at any depth, in document order, as the real DOM does. */
    class DocumentElement extends FakeElement {
      public override querySelectorAll(selector: string): FakeElement[] {
        if (selector === '.outline-item') {
          return super.querySelectorAll(selector);
        }
        const found: FakeElement[] = [];
        const visit = (element: FakeElement): void => {
          for (const child of element.children) {
            if (/^H[1-6]$/.test(child.tagName)) {
              found.push(child);
            }
            visit(child);
          }
        };
        visit(this);
        return found;
      }
    }

    const noFocus = (): void => undefined;
    const sidebar = new FakeElement('aside', noFocus, ['hidden']);
    const list = new FakeElement('nav', noFocus);
    sidebar.append(list, new FakeElement('button', noFocus));
    const byId: Record<string, FakeElement> = {
      'outline-sidebar': sidebar,
      'outline-list': list,
      'outline-close': sidebar.children[1]!,
      'outline-toggle': new FakeElement('button', noFocus),
      viewport: new FakeElement('main', noFocus),
    };
    const container = new DocumentElement('div', noFocus);
    const outer = new CountingHeadingElement('h1', noFocus);
    outer.textContent = 'Outer';
    const inner = new CountingHeadingElement('h2', noFocus);
    inner.textContent = 'Inner';
    outer.appendChild(inner);
    container.appendChild(outer);
    const count = 2_000;
    for (let index = 0; index < count; index += 1) {
      const heading = new CountingHeadingElement('h2', noFocus);
      heading.textContent = `Section ${index}`;
      container.appendChild(heading);
    }

    globals.HTMLElement = FakeElement;
    globals.HTMLButtonElement = FakeElement;
    globals.CSS = { escape: (value: string) => value };
    globals.window = { matchMedia: () => ({ matches: false }) };
    globals.document = {
      body: new FakeElement('body', noFocus),
      documentElement: new FakeElement('html', noFocus),
      activeElement: null,
      getElementById: (id: string) => byId[id] ?? null,
      createElement: (tag: string) => new FakeElement(tag, noFocus),
    };

    try {
      const controller = new OutlineController(() => container as unknown as HTMLElement);
      controller.open();

      // Each heading after the first checks containment against only the last
      // kept heading (O(n)), never against all prior headings (O(n^2)).
      // Outer has one child (Inner), so super.contains recurses once into Inner.
      assert.ok(
        headingContainsCalls <= count + 3,
        `expected linear containment checks (<= ${count + 3}), got ${headingContainsCalls}`,
      );
      const titles = list.children.map((button) => button.title);
      assert.equal(titles.length, count + 1);
      assert.equal(titles[0], 'Outer');
      assert.ok(!titles.includes('Inner'), 'a heading inside another is not listed twice');
      assert.equal(titles[1], 'Section 0');
      assert.equal(titles.at(-1), `Section ${count - 1}`);
    } finally {
      globals.document = saved.document;
      globals.window = saved.window;
      globals.HTMLElement = saved.HTMLElement;
      globals.HTMLButtonElement = saved.HTMLButtonElement;
      globals.CSS = saved.CSS;
    }
  });

  it('caches heading offsets across scroll frames, keeps pickedIndex, and scrolls active outline item into view (O47)', () => {
    const globals = globalThis as Record<string, unknown>;
    const saved = {
      document: globals.document,
      window: globals.window,
      HTMLElement: globals.HTMLElement,
      HTMLButtonElement: globals.HTMLButtonElement,
      CSS: globals.CSS,
    };

    let headingRectReads = 0;
    class MeasurableElement extends FakeElement {
      public scrollTop = 0;
      public scrollHeight = 2000;
      public clientHeight = 400;
      public constructor(
        tag: string,
        private readonly topFn: () => number,
        private readonly height = 30,
        private readonly countReads = false,
      ) {
        super(tag, () => undefined);
      }
      public getBoundingClientRect(): { top: number; bottom: number; height: number } {
        if (this.countReads) {
          headingRectReads += 1;
        }
        const top = this.topFn();
        return { top, bottom: top + this.height, height: this.height };
      }
    }

    const sidebar = new FakeElement('aside', () => undefined, ['hidden']);
    const list = new FakeElement('nav', () => undefined);
    const closeButton = new FakeElement('button', () => undefined);
    sidebar.append(list, closeButton);
    const toggleButton = new FakeElement('button', () => undefined);
    const viewport = new MeasurableElement('main', () => 0, 400);
    const container = new FakeElement('div', () => undefined);
    const h1 = new MeasurableElement('h1', () => 50 - viewport.scrollTop, 30, true);
    h1.textContent = 'First';
    const h2 = new MeasurableElement('h2', () => 400 - viewport.scrollTop, 30, true);
    h2.textContent = 'Second';
    const h3 = new MeasurableElement('h2', () => 1850 - viewport.scrollTop, 30, true);
    h3.textContent = 'Near End';
    container.append(h1, h2, h3);

    const byId: Record<string, FakeElement> = {
      'outline-sidebar': sidebar,
      'outline-list': list,
      'outline-close': closeButton,
      'outline-toggle': toggleButton,
      viewport,
    };

    globals.HTMLElement = FakeElement;
    globals.HTMLButtonElement = FakeElement;
    globals.CSS = { escape: (value: string) => value };
    globals.window = { matchMedia: () => ({ matches: true }) };
    globals.document = {
      body: new FakeElement('body', () => undefined),
      documentElement: new FakeElement('html', () => undefined),
      activeElement: null,
      getElementById: (id: string) => byId[id] ?? null,
      createElement: (tag: string) => new FakeElement(tag, () => undefined),
    };

    try {
      const controller = new OutlineController(() => container as unknown as HTMLElement);
      controller.open();

      // First scroll measures heading offsets once and activates heading 0.
      viewport.scrollTop = 0;
      controller.updateActiveFromScroll(viewport as unknown as HTMLElement);
      assert.equal(headingRectReads, 3);
      assert.equal(list.children[0]?.classList.contains('active'), true);
      assert.deepEqual(list.children[0]?.scrollCalls, [{ block: 'nearest' }]);

      // Subsequent scrolls with unchanged scrollHeight reuse cached offsets without reading DOM rects.
      viewport.scrollTop = 10;
      controller.updateActiveFromScroll(viewport as unknown as HTMLElement);
      assert.equal(headingRectReads, 3);
      assert.equal(list.children[0]?.scrollCalls.length, 1, 'unchanged active index must not scroll list again');

      // Crossing heading 1 updates active item and scrolls it into view inside #outline-list.
      viewport.scrollTop = 390;
      controller.updateActiveFromScroll(viewport as unknown as HTMLElement);
      assert.equal(headingRectReads, 3);
      assert.equal(list.children[0]?.classList.contains('active'), false);
      assert.equal(list.children[1]?.classList.contains('active'), true);
      assert.deepEqual(list.children[1]?.scrollCalls, [{ block: 'nearest' }]);

      // Picking a heading near the end preserves its highlight while visible in viewport.
      controller.selectItem(2);
      viewport.scrollTop = 1600;
      controller.updateActiveFromScroll(viewport as unknown as HTMLElement);
      assert.equal(list.children[2]?.classList.contains('active'), true);

      // Invalidating layout (zoom/resize) recomputes offsets on next scroll.
      controller.invalidateLayout();
      viewport.scrollTop = 0;
      controller.updateActiveFromScroll(viewport as unknown as HTMLElement);
      assert.ok(headingRectReads >= 6);
      assert.equal(list.children[0]?.classList.contains('active'), true);
    } finally {
      globals.document = saved.document;
      globals.window = saved.window;
      globals.HTMLElement = saved.HTMLElement;
      globals.HTMLButtonElement = saved.HTMLButtonElement;
      globals.CSS = saved.CSS;
    }
  });

  it('drops a picked heading near the end once the reader scrolls back up or it leaves the screen', () => {
    const globals = globalThis as Record<string, unknown>;
    const saved = {
      document: globals.document,
      window: globals.window,
      HTMLElement: globals.HTMLElement,
      HTMLButtonElement: globals.HTMLButtonElement,
      CSS: globals.CSS,
    };

    class MeasurableElement extends FakeElement {
      public scrollTop = 0;
      public scrollHeight = 2000;
      public clientHeight = 400;
      public constructor(tag: string, private readonly topFn: () => number, private readonly height = 30) {
        super(tag, () => undefined);
      }
      public getBoundingClientRect(): { top: number; bottom: number; height: number } {
        const top = this.topFn();
        return { top, bottom: top + this.height, height: this.height };
      }
    }

    const sidebar = new FakeElement('aside', () => undefined, ['hidden']);
    const list = new FakeElement('nav', () => undefined);
    const closeButton = new FakeElement('button', () => undefined);
    sidebar.append(list, closeButton);
    const toggleButton = new FakeElement('button', () => undefined);
    // The document scrolls at most to 1600; the last heading never reaches the top.
    const viewport = new MeasurableElement('main', () => 0, 400);
    const container = new FakeElement('div', () => undefined);
    const headings = [
      new MeasurableElement('h1', () => 50 - viewport.scrollTop),
      new MeasurableElement('h2', () => 400 - viewport.scrollTop),
      new MeasurableElement('h2', () => 1300 - viewport.scrollTop),
      new MeasurableElement('h2', () => 1850 - viewport.scrollTop),
    ];
    headings.forEach((heading, index) => {
      heading.textContent = `Heading ${index}`;
    });
    container.append(...headings);

    const byId: Record<string, FakeElement> = {
      'outline-sidebar': sidebar,
      'outline-list': list,
      'outline-close': closeButton,
      'outline-toggle': toggleButton,
      viewport,
    };
    globals.HTMLElement = FakeElement;
    globals.HTMLButtonElement = FakeElement;
    globals.CSS = { escape: (value: string) => value };
    globals.window = { matchMedia: () => ({ matches: true }) };
    globals.document = {
      body: new FakeElement('body', () => undefined),
      documentElement: new FakeElement('html', () => undefined),
      activeElement: null,
      getElementById: (id: string) => byId[id] ?? null,
      createElement: (tag: string) => new FakeElement(tag, () => undefined),
    };

    const activeIndex = (): number => list.children.findIndex((child) => child.classList.contains('active'));
    const scrollTo = (controller: OutlineController, top: number): void => {
      viewport.scrollTop = top;
      controller.updateActiveFromScroll(viewport as unknown as HTMLElement);
    };

    try {
      const controller = new OutlineController(() => container as unknown as HTMLElement);
      controller.open();
      scrollTo(controller, 0);
      assert.equal(activeIndex(), 0);

      // On the way down the picked heading is not on screen yet and keeps its pick.
      controller.selectItem(3);
      scrollTo(controller, 800);
      assert.equal(activeIndex(), 1);
      scrollTo(controller, 1600);
      assert.equal(activeIndex(), 3, 'the picked heading is highlighted while it is on screen');

      // Scrolling back up to an earlier heading ends the pick.
      scrollTo(controller, 1500);
      assert.equal(activeIndex(), 3);
      scrollTo(controller, 1200);
      assert.equal(activeIndex(), 1);
      scrollTo(controller, 1600);
      assert.equal(activeIndex(), 2, 'a dropped pick does not come back when scrolling down again');

      // Once reached, the picked heading leaving the screen ends the pick too,
      // even while the scroll position still points at the heading before it.
      controller.selectItem(3);
      scrollTo(controller, 1600);
      assert.equal(activeIndex(), 3);
      scrollTo(controller, 1400);
      assert.equal(activeIndex(), 2);
      scrollTo(controller, 1600);
      assert.equal(activeIndex(), 2);
    } finally {
      globals.document = saved.document;
      globals.window = saved.window;
      globals.HTMLElement = saved.HTMLElement;
      globals.HTMLButtonElement = saved.HTMLButtonElement;
      globals.CSS = saved.CSS;
    }
  });
});

describe('Text-mode dynamic styleMap and levels 7-9 outline extraction (O49)', () => {
  it('generates mammoth styleMap rules for Subtitle, localized w:outlineLvl headings, and levels 7-9', async () => {
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const stylesXml = `<w:styles ${W}>`
      + '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style>'
      + '<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/></w:style>'
      + '<w:style w:type="paragraph" w:styleId="Kop1"><w:name w:val="Overskrift 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
      + '<w:style w:type="paragraph" w:styleId="Deep7"><w:name w:val="Custom Deep 7"/><w:pPr><w:outlineLvl w:val="6"/></w:pPr></w:style>'
      + '<w:style w:type="paragraph" w:styleId="Deep8"><w:name w:val="Custom Deep 8"/><w:pPr><w:outlineLvl w:val="7"/></w:pPr></w:style>'
      + '<w:style w:type="paragraph" w:styleId="Deep9"><w:name w:val="Custom Deep 9"/><w:pPr><w:outlineLvl w:val="8"/></w:pPr></w:style>'
      + '<w:style w:type="paragraph" w:styleId="BodyOverride"><w:name w:val="Body Override"/><w:basedOn w:val="Kop1"/><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:style>'
      + '</w:styles>';

    const hostHeadings = readHeadingStyles(stylesXml);
    const browserHeadings = parseHeadingStylesXml(stylesXml, DOMParser);
    assert.deepEqual(browserHeadings, hostHeadings);
    assert.equal(hostHeadings.some((style) => style.styleId === 'BodyOverride'), false);

    const styleMap = buildTextStyleMap(hostHeadings);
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
    zip.file('word/styles.xml', stylesXml);
    zip.file('word/document.xml', `<w:document ${W}><w:body>`
      + '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t>Main Title</w:t></w:r></w:p>'
      + '<w:p><w:pPr><w:pStyle w:val="Subtitle"/></w:pPr><w:r><w:t>Doc Subtitle</w:t></w:r></w:p>'
      + '<w:p><w:pPr><w:pStyle w:val="Kop1"/></w:pPr><w:r><w:t>Localized Section</w:t></w:r></w:p>'
      + '<w:p><w:pPr><w:pStyle w:val="Deep7"/></w:pPr><w:r><w:t>Level Seven</w:t></w:r></w:p>'
      + '<w:p><w:pPr><w:pStyle w:val="Deep8"/></w:pPr><w:r><w:t>Level Eight</w:t></w:r></w:p>'
      + '<w:p><w:pPr><w:pStyle w:val="Deep9"/></w:pPr><w:r><w:t>Level Nine</w:t></w:r></w:p>'
      + '<w:p><w:pPr><w:pStyle w:val="BodyOverride"/></w:pPr><w:r><w:t>Not A Heading</w:t></w:r></w:p>'
      + '</w:body></w:document>');

    const buffer = await zip.generateAsync({ type: 'nodebuffer' });
    const result = await mammoth.convertToHtml({ buffer }, { styleMap });

    assert.match(result.value, /<h1 class="document-title">Main Title<\/h1>/);
    assert.match(result.value, /<p class="document-subtitle showdocx-outline-level-2">Doc Subtitle<\/p>/);
    assert.match(result.value, /<h1>Localized Section<\/h1>/);
    assert.match(result.value, /<h6 class="showdocx-outline-level-7">Level Seven<\/h6>/);
    assert.match(result.value, /<h6 class="showdocx-outline-level-8">Level Eight<\/h6>/);
    assert.match(result.value, /<h6 class="showdocx-outline-level-9">Level Nine<\/h6>/);
    assert.match(result.value, /<p>Not A Heading<\/p>/);
  });

  it('extracts Text-mode Subtitle and levels 7-9 with their true outline-level classes', () => {
    const globals = globalThis as Record<string, unknown>;
    const saved = {
      document: globals.document,
      window: globals.window,
      HTMLElement: globals.HTMLElement,
      HTMLButtonElement: globals.HTMLButtonElement,
      CSS: globals.CSS,
    };

    class ClassAwareElement {
      public readonly tagName: string;
      public readonly classList: {
        values: Set<string>;
        add(v: string): void;
        remove(v: string): void;
        contains(v: string): boolean;
        [Symbol.iterator](): Iterator<string>;
      };
      public readonly children: ClassAwareElement[] = [];
      public readonly attributes = new Map<string, string>();
      public readonly dataset: Record<string, string> = {};
      public parentElement: ClassAwareElement | null = null;
      public type = '';
      public title = '';
      public placeholder = '';
      public value = '';
      public textContent = '';
      public isConnected = true;

      public constructor(tag: string, classes: readonly string[] = []) {
        this.tagName = tag.toUpperCase();
        const values = new Set(classes);
        this.classList = {
          values,
          add: (v: string) => { values.add(v); },
          remove: (v: string) => { values.delete(v); },
          contains: (v: string) => values.has(v),
          [Symbol.iterator]: () => values[Symbol.iterator](),
        };
      }
      public set className(value: string) {
        this.classList.values.clear();
        for (const token of value.split(/\s+/).filter(Boolean)) {
          this.classList.add(token);
        }
      }
      public setAttribute(name: string, value: string): void {
        this.attributes.set(name, value);
        if (name === 'data-outline-index') {
          this.dataset.outlineIndex = value;
        }
      }
      public getAttribute(name: string): string | null { return this.attributes.get(name) ?? null; }
      public removeAttribute(name: string): void { this.attributes.delete(name); }
      public appendChild(child: ClassAwareElement): ClassAwareElement {
        child.parentElement = this;
        this.children.push(child);
        return child;
      }
      public append(...nodes: ClassAwareElement[]): void {
        for (const node of nodes) {
          this.appendChild(node);
        }
      }
      public insertBefore(node: ClassAwareElement): ClassAwareElement {
        return this.appendChild(node);
      }
      public replaceChildren(...nodes: ClassAwareElement[]): void {
        this.children.length = 0;
        this.append(...nodes);
      }
      public addEventListener(): void { /* no-op */ }
      public contains(target: unknown): boolean {
        return target === this || this.children.some((child) => child.contains(target));
      }
      public closest(): ClassAwareElement | null { return null; }
      public querySelectorAll(selector: string): ClassAwareElement[] {
        const parts = selector.split(',').map((s) => s.trim());
        return this.children.filter((child) => parts.some((part) => (
          part.startsWith('.')
            ? child.classList.contains(part.slice(1))
            : child.tagName.toLowerCase() === part.toLowerCase()
        )));
      }
      public querySelector(selector: string): ClassAwareElement | null {
        return this.querySelectorAll(selector)[0] ?? null;
      }
      public focus(): void { /* no-op */ }
    }

    const sidebar = new ClassAwareElement('aside', ['hidden']);
    const list = new ClassAwareElement('nav');
    const closeButton = new ClassAwareElement('button');
    sidebar.append(list, closeButton);
    const toggleButton = new ClassAwareElement('button');
    const container = new ClassAwareElement('article');

    const subtitle = new ClassAwareElement('p', ['document-subtitle', 'showdocx-outline-level-2']);
    subtitle.textContent = 'Doc Subtitle';
    const h7 = new ClassAwareElement('h6', ['showdocx-outline-level-7']);
    h7.textContent = 'Level Seven';
    const h8 = new ClassAwareElement('h6', ['showdocx-outline-level-8']);
    h8.textContent = 'Level Eight';
    const h9 = new ClassAwareElement('h6', ['showdocx-outline-level-9']);
    h9.textContent = 'Level Nine';
    container.append(subtitle, h7, h8, h9);

    const byId: Record<string, ClassAwareElement> = {
      'outline-sidebar': sidebar,
      'outline-list': list,
      'outline-close': closeButton,
      'outline-toggle': toggleButton,
      viewport: new ClassAwareElement('main'),
    };

    globals.HTMLElement = ClassAwareElement;
    globals.HTMLButtonElement = ClassAwareElement;
    globals.CSS = { escape: (value: string) => value };
    globals.window = { matchMedia: () => ({ matches: false }) };
    globals.document = {
      body: new ClassAwareElement('body'),
      documentElement: new ClassAwareElement('html'),
      activeElement: null,
      getElementById: (id: string) => byId[id] ?? null,
      createElement: (tag: string) => new ClassAwareElement(tag),
    };

    try {
      const controller = new OutlineController(() => container as unknown as HTMLElement);
      controller.setHeadingStyles([
        { styleId: 'Subtitle', name: 'Subtitle', level: 2 },
        { styleId: 'Deep7', name: 'Custom Deep 7', level: 7 },
        { styleId: 'Deep8', name: 'Custom Deep 8', level: 8 },
        { styleId: 'Deep9', name: 'Custom Deep 9', level: 9 },
      ]);
      controller.open();

      const items = list.children.map((btn) => ({
        title: btn.title,
        levelClass: [...btn.classList].find((name) => name.startsWith('outline-level-')),
      }));
      assert.deepEqual(items, [
        { title: 'Doc Subtitle', levelClass: 'outline-level-2' },
        { title: 'Level Seven', levelClass: 'outline-level-7' },
        { title: 'Level Eight', levelClass: 'outline-level-8' },
        { title: 'Level Nine', levelClass: 'outline-level-9' },
      ]);
    } finally {
      globals.document = saved.document;
      globals.window = saved.window;
      globals.HTMLElement = saved.HTMLElement;
      globals.HTMLButtonElement = saved.HTMLButtonElement;
      globals.CSS = saved.CSS;
    }
  });
});

describe('Browser heading-style parsing agrees with the host on Strict OOXML and mc:AlternateContent', () => {
  const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
  const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
  const UNKNOWN = 'xmlns:zz="urn:example:not-understood"';

  it('reads heading styles from a Strict OOXML styles part', () => {
    const stylesXml = '<w:styles xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main">'
      + '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>'
      + '<w:style w:type="paragraph" w:styleId="Kop2"><w:name w:val="Kop 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style>'
      + '<w:style w:type="character" w:styleId="Heading1Char"><w:name w:val="heading 1 Char"/></w:style>'
      + '</w:styles>';

    const browserHeadings = parseHeadingStylesXml(stylesXml, DOMParser);
    assert.deepEqual(browserHeadings, [
      { styleId: 'Heading1', name: 'heading 1', level: 1 },
      { styleId: 'Kop2', name: 'Kop 2', level: 2 },
    ]);
    assert.deepEqual(browserHeadings, readHeadingStyles(stylesXml));
  });

  it('takes the first supported mc:Choice, otherwise mc:Fallback, around styles and their properties', () => {
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const stylesXml = `<w:styles ${W} ${MC} ${W14} ${UNKNOWN}>`
      // A whole style inside an unsupported Choice is skipped; its Fallback counts.
      + '<mc:AlternateContent>'
      + '<mc:Choice Requires="zz"><w:style w:type="paragraph" w:styleId="Skipped"><w:name w:val="heading 1"/></w:style></mc:Choice>'
      + '<mc:Fallback><w:style w:type="paragraph" w:styleId="FromFallback"><w:name w:val="heading 2"/></w:style></mc:Fallback>'
      + '</mc:AlternateContent>'
      // Inside a style: the supported Choice wins over the Fallback, even after an unsupported Choice.
      + '<w:style w:type="paragraph" w:styleId="Custom"><w:name w:val="Custom"/>'
      + '<mc:AlternateContent>'
      + '<mc:Choice Requires="zz"><w:pPr><w:outlineLvl w:val="0"/></w:pPr></mc:Choice>'
      + '<mc:Choice Requires="w14"><w:pPr><w:outlineLvl w:val="2"/></w:pPr></mc:Choice>'
      + '<mc:Fallback><w:pPr><w:outlineLvl w:val="5"/></w:pPr></mc:Fallback>'
      + '</mc:AlternateContent></w:style>'
      // Inside pPr, nested: the Fallback holds another AlternateContent.
      + '<w:style w:type="paragraph" w:styleId="Nested"><w:name w:val="Nested"/><w:pPr>'
      + '<mc:AlternateContent><mc:Choice Requires="zz"><w:outlineLvl w:val="0"/></mc:Choice><mc:Fallback>'
      + '<mc:AlternateContent><mc:Choice Requires="w14"><w:outlineLvl w:val="3"/></mc:Choice></mc:AlternateContent>'
      + '</mc:Fallback></mc:AlternateContent>'
      + '</w:pPr></w:style>'
      // No supported Choice and no Fallback: nothing.
      + '<mc:AlternateContent><mc:Choice Requires="zz"><w:style w:type="paragraph" w:styleId="Gone"><w:name w:val="heading 3"/></w:style></mc:Choice></mc:AlternateContent>'
      + '</w:styles>';

    const browserHeadings = parseHeadingStylesXml(stylesXml, DOMParser);
    assert.deepEqual(browserHeadings, [
      { styleId: 'FromFallback', name: 'heading 2', level: 2 },
      { styleId: 'Custom', name: 'Custom', level: 3 },
      { styleId: 'Nested', name: 'Nested', level: 4 },
    ]);
    assert.deepEqual(browserHeadings, readHeadingStyles(stylesXml));
  });

  it('keeps the shared markup-compatibility namespace list equal to the host scanner\'s', () => {
    const scanner = readFileSync(path.join(__dirname, '..', '..', '..', 'src', 'text', 'xmlScanner.ts'), 'utf8');
    const block = /const SUPPORTED_MC_NAMESPACES = new Set<string>\(\[([\s\S]*?)\]\);/.exec(scanner)?.[1] ?? '';
    const hostList = [...block.matchAll(/'([^']+)'/g)].map((match) => match[1]);
    assert.ok(hostList.length > 0);
    assert.deepEqual([...SUPPORTED_MC_NAMESPACES], hostList);
    const prefixBlock = /const WELL_KNOWN_PREFIX_URIS[^=]*= \{([\s\S]*?)\};/.exec(scanner)?.[1] ?? '';
    const hostPrefixes = Object.fromEntries(
      [...prefixBlock.matchAll(/(\w+): (?:'([^']+)'|(MC_NAMESPACE))/g)]
        .map((match) => [match[1], match[2] ?? MC_NAMESPACE]),
    );
    assert.deepEqual({ ...WELL_KNOWN_PREFIX_URIS }, hostPrefixes);
  });
});
