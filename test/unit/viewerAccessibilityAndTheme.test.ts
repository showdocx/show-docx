import { strict as assert } from 'node:assert';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { runInNewContext } from 'node:vm';
import { describe, it } from 'mocha';
import * as documentExporter from '../../src/editor/documentExporter';
import * as documentTransfer from '../../src/editor/documentTransfer';
import * as protocol from '../../shared/protocol';
import { getScrollRatio, scrollTopFromRatio } from '../../webview-src/dom';
import { PageIndicator, isAtScrollBottom, resolvePageIndexFromScroll } from '../../webview-src/pages';
import { PropertiesController } from '../../webview-src/properties';
import { SearchController } from '../../webview-src/search';
import { Toolbar } from '../../webview-src/toolbar';

const ROOT = path.join(__dirname, '..', '..', '..');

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
}

class FakeDomNode {
  public readonly tagName: string;
  public readonly classList: FakeClassList;
  public readonly children: FakeDomNode[] = [];
  public readonly attributes = new Map<string, string>();
  public readonly listeners = new Map<string, Listener[]>();
  public parentElement: FakeDomNode | null = null;
  public type = '';
  public title = '';
  public value = '';
  public textContent = '';
  public isConnected = true;

  public constructor(
    tagName: string,
    private readonly onFocus: (el: FakeDomNode) => void,
    initialClasses: readonly string[] = [],
  ) {
    this.tagName = tagName.toUpperCase();
    this.classList = new FakeClassList(initialClasses);
  }

  public set className(value: string) {
    this.attributes.set('class', value);
    for (const token of value.split(/\s+/).filter(Boolean)) {
      this.classList.add(token);
    }
  }

  public setAttribute(name: string, value: string): void {
    this.attributes.set(name, value);
  }

  public getAttribute(name: string): string | null {
    return this.attributes.get(name) ?? null;
  }

  public removeAttribute(name: string): void {
    this.attributes.delete(name);
  }

  public append(...nodes: FakeDomNode[]): void {
    for (const node of nodes) {
      node.parentElement = this;
      this.children.push(node);
    }
  }

  public replaceChildren(...nodes: FakeDomNode[]): void {
    this.children.length = 0;
    this.append(...nodes);
  }

  public addEventListener(type: string, listener: Listener): void {
    const list = this.listeners.get(type) ?? [];
    list.push(listener);
    this.listeners.set(type, list);
  }

  public contains(target: unknown): boolean {
    if (target === this) {
      return true;
    }
    return this.children.some((child) => child.contains(target));
  }

  public closest(selector: string): FakeDomNode | null {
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

  public focus(): void {
    this.onFocus(this);
  }

  public select(): void {
    // no-op
  }
}

function captureWebviewHtmlFromProvider(): string {
  let capturedHtml = '';
  const exports = {} as {
    DocxEditorProvider: new (
      context: {
        extensionUri: { scheme: string; path: string; fsPath: string; toString(): string };
        workspaceState: { get(): undefined; update(): Promise<void> };
      },
      retainContextWhenHidden?: boolean,
    ) => {
      resolveCustomEditor(document: unknown, panel: unknown, token: unknown): Promise<void>;
    };
  };
  const makeUri = (p: string) => ({ scheme: 'file', path: p, fsPath: p, toString: () => `file://${p}` });
  const noopDisposable = () => ({ dispose: () => undefined });
  const dependencies: Record<string, unknown> = {
    'node:crypto': { createHash: () => ({ update: () => ({ digest: () => '' }) }) },
    'node:path': path.posix,
    vscode: {
      EventEmitter: class { public readonly event = noopDisposable; public dispose() { /* no-op */ } },
      Uri: { joinPath: (base: { path: string }, ...parts: string[]) => makeUri(path.posix.join(base.path, ...parts)) },
      workspace: {
        getWorkspaceFolder: () => ({ uri: makeUri('/workspace') }),
        getConfiguration: () => ({ get: <T>(_k: string, fallback: T) => fallback }),
      },
    },
    './docxLoader': {},
    './documentState': { DocumentStateStore: class { public get() { return undefined; } } },
    './log': { getLog: () => ({ info: () => undefined, warn: () => undefined, error: () => undefined }) },
    './mirror/markdownMirror': {},
    './utils/uriContainment': {},
    './utils/forNotification': {},
    './statusBar': { DocumentStatusBar: class { public hide() { /* no-op */ } public dispose() { /* no-op */ } } },
    './text/docxText': {},
    './text/documentFacts': {},
    './text/documentStructure': {},
    './text/searchText': {},
    '../shared/format': {},
    '../shared/protocol': protocol,
    './editor/documentExporter': documentExporter,
    './editor/documentTransfer': documentTransfer,
    './utils/getNonce': { getNonce: () => 'test-nonce' },
    './utils/getWebviewUri': { getWebviewUri: (_w: unknown, base: { path: string }, ...parts: string[]) => makeUri(path.posix.join(base.path, ...parts)) },
    './watchFile': {},
  };

  runInNewContext(readFileSync(path.join(ROOT, 'dist-test', 'src', 'docxEditorProvider.js'), 'utf8'), {
    exports,
    require: (name: string) => dependencies[name] ?? {},
  });

  const provider = new exports.DocxEditorProvider({
    extensionUri: makeUri('/ext'),
    workspaceState: { get: () => undefined, update: async () => undefined },
  });

  const panel = {
    active: true,
    visible: true,
    webview: {
      options: undefined,
      cspSource: 'vscode-webview:',
      set html(value: string) { capturedHtml = value; },
      get html() { return capturedHtml; },
      onDidReceiveMessage: noopDisposable,
      postMessage: async () => true,
    },
    onDidChangeViewState: noopDisposable,
    onDidDispose: noopDisposable,
  };
  const doc = {
    uri: makeUri('/workspace/sample.docx'),
    onDidChange: noopDisposable,
    onDidError: noopDisposable,
  };
  void provider.resolveCustomEditor(doc, panel, {});
  return capturedHtml;
}

describe('Webview toolbar toggle state, HTML ARIA semantics, and theme CSS (O19, O20, O23, O27)', () => {
  it('toggles .active and aria-expanded on PropertiesController and SearchController triggers (O20)', () => {
    const globals = globalThis as Record<string, unknown>;
    const saved = {
      document: globals.document,
      window: globals.window,
      HTMLElement: globals.HTMLElement,
      HTMLButtonElement: globals.HTMLButtonElement,
      HTMLInputElement: globals.HTMLInputElement,
    };

    let activeElement: FakeDomNode | null = null;
    const setActive = (el: FakeDomNode | null) => {
      activeElement = el;
    };

    const viewport = new FakeDomNode('main', setActive);
    const propsSidebar = new FakeDomNode('aside', setActive, ['hidden']);
    const propsList = new FakeDomNode('div', setActive);
    const propsClose = new FakeDomNode('button', setActive);
    const propsToggle = new FakeDomNode('button', setActive);
    propsSidebar.append(propsList, propsClose);

    const searchBar = new FakeDomNode('div', setActive, ['hidden']);
    const searchInput = new FakeDomNode('input', setActive);
    const searchCount = new FakeDomNode('span', setActive);
    const searchPrev = new FakeDomNode('button', setActive);
    const searchNext = new FakeDomNode('button', setActive);
    const searchClose = new FakeDomNode('button', setActive);
    const searchToggle = new FakeDomNode('button', setActive);
    searchBar.append(searchInput, searchCount, searchPrev, searchNext, searchClose);

    const byId: Record<string, FakeDomNode> = {
      viewport,
      'properties-sidebar': propsSidebar,
      'properties-list': propsList,
      'properties-close': propsClose,
      'properties-toggle': propsToggle,
      'search-bar': searchBar,
      'search-input': searchInput,
      'search-count': searchCount,
      'search-prev': searchPrev,
      'search-next': searchNext,
      'search-close': searchClose,
      'search-toggle': searchToggle,
    };

    globals.HTMLElement = FakeDomNode;
    globals.HTMLButtonElement = FakeDomNode;
    globals.HTMLInputElement = FakeDomNode;
    globals.window = { setTimeout: () => 1, clearTimeout: () => undefined };
    globals.document = {
      body: new FakeDomNode('body', setActive),
      documentElement: new FakeDomNode('html', setActive),
      get activeElement() { return activeElement; },
      getElementById: (id: string) => byId[id] ?? null,
      createElement: (tag: string) => new FakeDomNode(tag, setActive),
      querySelectorAll: () => [],
    };

    try {
      const properties = new PropertiesController(() => undefined);
      assert.equal(propsToggle.classList.contains('active'), false);
      assert.equal(propsToggle.getAttribute('aria-expanded'), 'false');

      setActive(propsToggle);
      properties.open();
      assert.equal(propsToggle.classList.contains('active'), true);
      assert.equal(propsToggle.getAttribute('aria-expanded'), 'true');

      properties.close(true);
      assert.equal(propsToggle.classList.contains('active'), false);
      assert.equal(propsToggle.getAttribute('aria-expanded'), 'false');
      assert.equal(activeElement, propsToggle);

      const search = new SearchController(() => viewport as unknown as HTMLElement);
      assert.equal(searchToggle.classList.contains('active'), false);
      assert.equal(searchToggle.getAttribute('aria-expanded'), 'false');

      setActive(searchToggle);
      search.open();
      assert.equal(searchToggle.classList.contains('active'), true);
      assert.equal(searchToggle.getAttribute('aria-expanded'), 'true');

      search.close(true);
      assert.equal(searchToggle.classList.contains('active'), false);
      assert.equal(searchToggle.getAttribute('aria-expanded'), 'false');
      assert.equal(activeElement, searchToggle);
    } finally {
      globals.document = saved.document;
      globals.window = saved.window;
      globals.HTMLElement = saved.HTMLElement;
      globals.HTMLButtonElement = saved.HTMLButtonElement;
      globals.HTMLInputElement = saved.HTMLInputElement;
    }
  });

  it('emits required ARIA roles and places #search-bar inside .showdocx-main-area in both provider HTML and harness (O23, O27)', () => {
    const providerHtml = captureWebviewHtmlFromProvider();
    const harnessHtml = readFileSync(path.join(ROOT, 'scripts', 'webview-harness.html'), 'utf8');

    const extractApp = (html: string): string => {
      const start = html.indexOf('<div id="app"');
      const end = html.indexOf('<div id="context-menu"');
      assert.notEqual(start, -1);
      assert.notEqual(end, -1);
      return html.slice(start, end).replaceAll(/\s+/g, ' ').trim();
    };

    const providerMarkup = extractApp(providerHtml);
    const harnessMarkup = extractApp(harnessHtml);
    assert.equal(harnessMarkup, providerMarkup);

    const groups = [...providerMarkup.matchAll(/<div class="toolbar-group [^"]*"[^>]*>/g)].map((m) => m[0]);
    assert.equal(groups.length, 4);
    for (const groupTag of groups) {
      assert.match(groupTag, /\brole="group"/);
      assert.match(groupTag, /\baria-label="[^"]+"/);
    }

    assert.match(providerMarkup, /<div id="loading"[^>]*\brole="status"[^>]*\baria-live="polite"/);
    assert.match(providerMarkup, /<div[^>]*\bclass="progress-track"[^>]*\brole="progressbar"[^>]*\baria-valuemin="0"[^>]*\baria-valuemax="100"/);
    assert.match(providerMarkup, /<button id="zoom-reset"[^>]*\baria-label="Zoom 100%, reset zoom"/);

    // O23: #search-bar must sit inside .showdocx-main-area so #warnings-panel never overlaps it.
    const mainAreaIndex = providerMarkup.indexOf('<div class="showdocx-main-area">');
    const searchBarIndex = providerMarkup.indexOf('<div id="search-bar"');
    const warningsIndex = providerMarkup.indexOf('<aside id="warnings-panel"');
    const outlineIndex = providerMarkup.indexOf('<aside id="outline-sidebar"');
    assert.ok(warningsIndex !== -1 && mainAreaIndex > warningsIndex);
    assert.ok(searchBarIndex > mainAreaIndex && searchBarIndex < outlineIndex);
  });

  it('maintains dark theme, token, narrow-panel drawer, and table accessibility CSS contracts (O19, O20, O23, O27)', () => {
    const css = readFileSync(path.join(ROOT, 'webview-src', 'styles.css'), 'utf8')
      .replace(/\/\*[\s\S]*?\*\//g, '');

    // Preserve .visual-container layout isolation rules from O3/O18.
    const visualContainerRule = /\.visual-container\s*\{([^}]*)\}/.exec(css)?.[1] ?? '';
    assert.match(visualContainerRule, /contain:\s*layout\s+style\s*;/);
    assert.match(visualContainerRule, /isolation:\s*isolate\s*;/);
    assert.match(visualContainerRule, /min-width:\s*100%\s*;/);
    assert.match(visualContainerRule, /width:\s*fit-content\s*;/);

    // O19: double inversion includes iframe, dark theme defines page border, search marks & ins/del are luminance-adapted, popover constrained.
    assert.match(css, /\[data-page-theme="dark"\]\s+\.visual-container\s+iframe/);
    assert.match(css, /\[data-page-theme="dark"\]\s+\.visual-container\s+\.showdocx-visual-wrapper\s*>\s*section\.showdocx-visual\s*\{[^}]*border:\s*1px\s+solid/);
    assert.match(css, /vscode-high-contrast[\s\S]*section\.showdocx-visual\s*\{[^}]*border:\s*1px\s+solid/);
    assert.match(css, /\[data-page-theme="dark"\]\s+\.visual-container\s+mark\.showdocx-search-match/);
    assert.match(css, /\[data-page-theme="dark"\]\s+\.visual-container\s+mark\.showdocx-search-current/);
    assert.match(css, /\[data-page-theme="dark"\]\s+\.visual-container\s+del/);
    assert.match(css, /\[data-page-theme="dark"\]\s+\.visual-container\s+ins/);
    const popoverRule = /\.visual-container\s+\.showdocx-visual-comment-popover\s*\{([^}]*)\}/.exec(css)?.[1] ?? '';
    assert.match(popoverRule, /right:\s*12px/);
    assert.match(popoverRule, /max-width:\s*calc\(100%\s*-\s*24px\)/);

    // O20: Text mode uses reading font, warning panel uses --vscode-inputValidation-warningForeground, search tokens bound.
    const textRule = /\.showdocx-text\s*\{([^}]*)\}/.exec(css)?.[1] ?? '';
    assert.match(textRule, /font-family:\s*var\(--showdocx-font\)\s*;/);
    assert.doesNotMatch(textRule, /--vscode-editor-font-family/);
    assert.match(css, /--showdocx-warning-fg:\s*var\(--vscode-inputValidation-warningForeground/);
    assert.match(css, /--showdocx-find-match-bg:\s*var\(--vscode-editor-findMatchHighlightBackground/);
    assert.match(css, /--showdocx-find-current-bg:\s*var\(--vscode-editor-findMatchBackground/);
    assert.match(css, /\.warnings-panel\s*\{[^}]*color:\s*var\(--showdocx-warning-fg\)/);

    // O23: search bar anchored relative to .showdocx-main-area and sidebar becomes absolute drawer under 680px.
    const searchBarRule = /\.showdocx-search-bar\s*\{([^}]*)\}/.exec(css)?.[1] ?? '';
    assert.match(searchBarRule, /top:\s*8px\s*;/);
    assert.doesNotMatch(searchBarRule, /--showdocx-toolbar-height/);
    const mobileBlock = /@media\s*\(max-width:\s*680px\)\s*\{([\s\S]*?)\n\}/.exec(css)?.[1] ?? '';
    assert.match(mobileBlock, /\.showdocx-sidebar\s*\{[^}]*position:\s*absolute\s*;/);

    // O27: Text mode table keeps display: table inside .table-scroll.
    const textTableRule = /\.showdocx-text\s+table\s*\{([^}]*)\}/.exec(css)?.[1] ?? '';
    assert.match(textTableRule, /display:\s*table\s*;/);
    assert.doesNotMatch(textTableRule, /display:\s*block\s*;/);
    assert.match(css, /\.showdocx-text\s+\.table-scroll\s*\{[^}]*overflow-x:\s*auto\s*;/);

    // O49: Outline defines progressive indentation through levels 7, 8, and 9.
    const levelPaddings = [5, 6, 7, 8, 9].map((level) => {
      const rule = new RegExp(`\\.outline-level-${level}\\s*\\{([^}]*)\\}`).exec(css)?.[1] ?? '';
      const px = /padding-left:\s*(\d+)px/.exec(rule)?.[1];
      assert.ok(px !== undefined, `missing padding-left for .outline-level-${level}`);
      return Number.parseInt(px, 10);
    });
    for (let index = 1; index < levelPaddings.length; index += 1) {
      assert.ok(
        levelPaddings[index]! > levelPaddings[index - 1]!,
        `expected outline level indentation to increase monotonically, got ${levelPaddings.join(', ')}`,
      );
    }
  });

  it('computes proportional scroll positions and resolves short last pages at scroll bottom (O47, O48)', () => {
    assert.equal(getScrollRatio(0, 2000, 500), 0);
    assert.equal(getScrollRatio(750, 2000, 500), 0.5);
    assert.equal(getScrollRatio(1500, 2000, 500), 1);
    assert.equal(getScrollRatio(100, 400, 500), 0);

    assert.equal(scrollTopFromRatio(0.5, 1500, 500), 500);
    assert.equal(scrollTopFromRatio(1, 1500, 500), 1000);
    assert.equal(scrollTopFromRatio(0.5, 400, 500), 0);

    // Short last page (starts at 1700, total scrollHeight 2000, viewport height 600):
    // max scrollTop is 1400, so page 3 never reaches top 15% band, yet bottom detection pins to index 2.
    const offsets = [0, 900, 1700];
    assert.equal(isAtScrollBottom(0, 600, 2000), false);
    assert.equal(isAtScrollBottom(1398, 600, 2000), true);
    assert.equal(resolvePageIndexFromScroll(offsets, 0, 600, 2000), 0);
    assert.equal(resolvePageIndexFromScroll(offsets, 850, 600, 2000), 1);
    assert.equal(resolvePageIndexFromScroll(offsets, 1400, 600, 2000), 2);

    // Verify PageIndicator.syncFromScroll() transitions to last page at bottom and back when scrolling up.
    const globals = globalThis as Record<string, unknown>;
    const saved = {
      document: globals.document,
      HTMLElement: globals.HTMLElement,
      HTMLButtonElement: globals.HTMLButtonElement,
      IntersectionObserver: globals.IntersectionObserver,
    };
    const indicatorButton = new FakeDomNode('button', () => undefined, ['hidden']);
    const pages = offsets.map((top) => Object.assign(new FakeDomNode('section', () => undefined), {
      getBoundingClientRect: () => ({ top: top - viewport.scrollTop }),
    }));
    const viewport = Object.assign(new FakeDomNode('main', () => undefined), {
      scrollTop: 0,
      clientHeight: 600,
      scrollHeight: 2000,
      getBoundingClientRect: () => ({ top: 0 }),
    });
    const container = Object.assign(new FakeDomNode('div', () => undefined), {
      querySelectorAll: () => pages,
    });
    globals.HTMLElement = FakeDomNode;
    globals.HTMLButtonElement = FakeDomNode;
    globals.IntersectionObserver = undefined;
    globals.document = {
      getElementById: (id: string) => (id === 'page-indicator' ? indicatorButton : null),
    };
    try {
      const indicator = new PageIndicator(
        container as unknown as HTMLElement,
        viewport as unknown as HTMLElement,
        () => undefined,
      );
      indicator.refresh(true);
      assert.equal(indicatorButton.textContent, '1 / 3');

      viewport.scrollTop = 1400;
      indicator.syncFromScroll();
      assert.equal(indicatorButton.textContent, '3 / 3');

      viewport.scrollTop = 850;
      indicator.syncFromScroll();
      assert.equal(indicatorButton.textContent, '2 / 3');
    } finally {
      globals.document = saved.document;
      globals.HTMLElement = saved.HTMLElement;
      globals.HTMLButtonElement = saved.HTMLButtonElement;
      globals.IntersectionObserver = saved.IntersectionObserver;
    }
  });

  it('locks document toolbar controls in error state and flashes copy button confirmation (O48)', () => {
    const globals = globalThis as Record<string, unknown>;
    const saved = {
      document: globals.document,
      HTMLElement: globals.HTMLElement,
      HTMLButtonElement: globals.HTMLButtonElement,
      ResizeObserver: globals.ResizeObserver,
    };

    class ToolbarFakeNode extends FakeDomNode {
      public readonly dataset: Record<string, string> = {};
      public readonly style = { setProperty: () => undefined };
      public tabIndex = 0;
      public toggleAttribute(name: string, force?: boolean): boolean {
        const has = this.attributes.has(name);
        const next = force ?? !has;
        if (next) {
          this.attributes.set(name, '');
        } else {
          this.attributes.delete(name);
        }
        return next;
      }
      public hasAttribute(name: string): boolean {
        return this.attributes.has(name);
      }
      public getBoundingClientRect(): { height: number } {
        return { height: 42 };
      }
      public querySelector(selector: string): ToolbarFakeNode | null {
        if (selector === '.showdocx-toolbar') {
          return this.children.find((child) => child.classList.contains('showdocx-toolbar')) as ToolbarFakeNode ?? null;
        }
        if (selector === '.codicon') {
          return this.children.find((child) => child.classList.contains('codicon')) as ToolbarFakeNode ?? null;
        }
        return null;
      }
      public dispatchClick(): void {
        for (const listener of this.listeners.get('click') ?? []) {
          listener({});
        }
      }
    }

    const noFocus = (): void => undefined;
    const app = new ToolbarFakeNode('div', noFocus);
    const header = new ToolbarFakeNode('header', noFocus, ['showdocx-toolbar']);
    app.append(header);

    const makeBtn = (iconClass?: string): ToolbarFakeNode => {
      const btn = new ToolbarFakeNode('button', noFocus);
      if (iconClass) {
        btn.append(new ToolbarFakeNode('span', noFocus, ['codicon', iconClass]));
      }
      return btn;
    };

    const byId: Record<string, ToolbarFakeNode> = {
      app,
      'file-name': new ToolbarFakeNode('span', noFocus),
      'file-size': new ToolbarFakeNode('span', noFocus),
      'mode-visual': makeBtn(),
      'mode-text': makeBtn(),
      'zoom-out': makeBtn(),
      'zoom-in': makeBtn(),
      'zoom-reset': makeBtn(),
      'warnings-button': makeBtn(),
      'warning-count': new ToolbarFakeNode('span', noFocus),
      'warnings-panel': new ToolbarFakeNode('aside', noFocus, ['hidden']),
      'export-button': makeBtn(),
      'export-md-button': makeBtn(),
      'export-pdf-button': makeBtn(),
      'copy-md-button': makeBtn('codicon-copy'),
      'copy-text-button': makeBtn('codicon-symbol-text'),
      'search-toggle': makeBtn(),
      'page-theme-button': makeBtn(),
      'fit-button': makeBtn(),
      'outline-toggle': makeBtn(),
      'comments-toggle': makeBtn(),
      'properties-toggle': makeBtn(),
      'page-indicator': makeBtn(),
    };

    globals.HTMLElement = ToolbarFakeNode;
    globals.HTMLButtonElement = ToolbarFakeNode;
    globals.ResizeObserver = undefined;
    globals.document = {
      body: new ToolbarFakeNode('body', noFocus),
      documentElement: new ToolbarFakeNode('html', noFocus),
      activeElement: null,
      getElementById: (id: string) => byId[id] ?? null,
      createElement: (tag: string) => new ToolbarFakeNode(tag, noFocus),
    };

    let copiedMd = 0;
    try {
      const toolbar = new Toolbar({
        onModeChange: () => undefined,
        onZoomIn: () => undefined,
        onZoomOut: () => undefined,
        onZoomReset: () => undefined,
        onExport: () => undefined,
        onExportMarkdown: () => undefined,
        onCopyMarkdown: () => { copiedMd += 1; },
        onCopyText: () => undefined,
        onExportPdf: () => undefined,
        onSearchToggle: () => undefined,
        onCyclePageTheme: () => undefined,
        onCycleFit: () => undefined,
      });

      const lockedIds = [
        'mode-visual',
        'mode-text',
        'outline-toggle',
        'comments-toggle',
        'properties-toggle',
        'search-toggle',
        'warnings-button',
        'export-button',
        'export-md-button',
        'export-pdf-button',
        'copy-md-button',
        'copy-text-button',
        'page-theme-button',
        'page-indicator',
        'fit-button',
        'zoom-out',
        'zoom-reset',
        'zoom-in',
      ];

      toolbar.setErrorState(true);
      assert.equal(toolbar.isErrorLocked, true);
      assert.equal(header.dataset.toolbarLocked, 'true');
      for (const id of lockedIds) {
        assert.equal(byId[id]!.hasAttribute('disabled'), true, `${id} must be disabled in error state`);
      }

      toolbar.setErrorState(false);
      assert.equal(toolbar.isErrorLocked, false);
      assert.equal(header.dataset.toolbarLocked, undefined);
      for (const id of lockedIds) {
        assert.equal(byId[id]!.hasAttribute('disabled'), false, `${id} must re-enable after leaving error state`);
      }

      // Clicking copy-md-button triggers callback and shows check icon confirmation.
      byId['copy-md-button']!.dispatchClick();
      assert.equal(copiedMd, 1);
      assert.equal(byId['copy-md-button']!.classList.contains('copied'), true);
      assert.equal(byId['copy-md-button']!.querySelector('.codicon')?.classList.contains('codicon-check'), true);
    } finally {
      globals.document = saved.document;
      globals.HTMLElement = saved.HTMLElement;
      globals.HTMLButtonElement = saved.HTMLButtonElement;
      globals.ResizeObserver = saved.ResizeObserver;
    }
  });
});
