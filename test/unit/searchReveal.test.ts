import { strict as assert } from 'node:assert';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { runInNewContext } from 'node:vm';
import { describe, it } from 'mocha';
import JSZip from 'jszip';
import * as docxLoader from '../../src/docxLoader';
import * as errors from '../../src/errors';
import * as searchText from '../../src/text/searchText';
import * as documentExtensions from '../../shared/documentExtensions';
import {
  HIGHLIGHT_CHUNK_SIZE,
  SearchController,
  findSearchMatches,
  selectMatchIndex,
} from '../../webview-src/search';

interface FakeUri {
  readonly scheme: string;
  readonly path: string;
  toString(): string;
}

interface SearchHitLike {
  readonly uri: FakeUri;
  readonly line: number;
  readonly column: number;
  readonly text: string;
  readonly matchIndex: number;
}

interface WorkspaceSearchModule {
  DocumentTextIndex: new (fs: {
    stat(uri: FakeUri): Promise<{ ctime: number; mtime: number; size: number }>;
    readFile(uri: FakeUri): Promise<Uint8Array>;
  }) => unknown;
  searchDocuments(
    files: readonly FakeUri[],
    query: string,
    index: unknown,
  ): Promise<{ hits: SearchHitLike[]; truncated: boolean; failures: number }>;
  openAtHit(hit: SearchHitLike, query: string): Promise<void>;
}

function makeUri(filePath: string): FakeUri {
  return { scheme: 'file', path: filePath, toString: () => `file://${filePath}` };
}

async function buildDocx(paragraphs: readonly string[]): Promise<Uint8Array> {
  const zip = new JSZip();
  const body = paragraphs
    .map((line) => `<w:p><w:r><w:t>${line}</w:t></w:r></w:p>`)
    .join('');
  zip.file(
    'word/document.xml',
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`,
  );
  return zip.generateAsync({ type: 'uint8array' });
}

function loadWorkspaceSearch() {
  const executedCommands: Array<{ command: string; args: unknown[] }> = [];
  const exports = {} as WorkspaceSearchModule;
  const dependencies: Record<string, unknown> = {
    'node:path': path.posix,
    vscode: {
      commands: {
        executeCommand: async (command: string, ...args: unknown[]) => {
          executedCommands.push({ command, args });
        },
      },
      workspace: {
        asRelativePath: (uri: FakeUri) => uri.path,
      },
    },
    '../docxLoader': docxLoader,
    '../errors': errors,
    '../text/searchText': searchText,
    '../../shared/documentExtensions': documentExtensions,
    '../log': { getLog: () => ({ warn: () => undefined, error: () => undefined }) },
    '../utils/workspaceExclude': { getWorkspaceExcludePattern: () => '' },
  };
  runInNewContext(readFileSync(path.resolve(__dirname, '..', '..', 'src', 'search', 'workspaceSearch.js'), 'utf8'), {
    exports,
    require: (name: string) => dependencies[name] ?? {},
    Uint8Array,
    Promise,
  });
  return { module: exports, executedCommands };
}

class FakeClassList {
  private readonly classes = new Set<string>();
  public constructor(initial: string[] = []) {
    for (const name of initial) {
      this.classes.add(name);
    }
  }
  public add(name: string): void { this.classes.add(name); }
  public remove(name: string): void { this.classes.delete(name); }
  public contains(name: string): boolean { return this.classes.has(name); }
  public toggle(name: string, force?: boolean): boolean {
    const next = force ?? !this.classes.has(name);
    if (next) {
      this.classes.add(name);
    } else {
      this.classes.delete(name);
    }
    return next;
  }
}

class FakeNode {
  public parentNode: FakeElement | null = null;
  public constructor(public readonly nodeType: number) {}
}

class FakeTextNode extends FakeNode {
  public nodeValue: string;
  public constructor(value: string) {
    super(3);
    this.nodeValue = value;
  }
  public get parentElement(): FakeElement | null {
    return this.parentNode;
  }
  public splitText(offset: number): FakeTextNode {
    const tail = new FakeTextNode(this.nodeValue.slice(offset));
    this.nodeValue = this.nodeValue.slice(0, offset);
    if (this.parentNode) {
      const idx = this.parentNode.childNodes.indexOf(this);
      tail.parentNode = this.parentNode;
      this.parentNode.childNodes.splice(idx + 1, 0, tail);
    }
    return tail;
  }
}

class FakeElement extends FakeNode {
  public readonly tagName: string;
  public readonly classList: FakeClassList;
  public readonly childNodes: FakeNode[] = [];
  public readonly attributes = new Map<string, string>();
  public readonly listeners = new Map<string, Array<(event: unknown) => void>>();
  public value = '';
  public className = '';
  public scrolledCalls = 0;
  public normalizeCalls = 0;
  private text = '';

  public constructor(tagName: string, initialClasses: string[] = []) {
    super(1);
    this.tagName = tagName.toUpperCase();
    this.classList = new FakeClassList(initialClasses);
  }
  public get parentElement(): FakeElement | null {
    return this.parentNode;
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
  public get textContent(): string {
    if (this.childNodes.length === 0) {
      return this.text;
    }
    return this.childNodes
      .map((child) => (child instanceof FakeTextNode ? child.nodeValue : (child as FakeElement).textContent))
      .join('');
  }
  public set textContent(value: string) {
    this.text = value;
    this.childNodes.length = 0;
  }
  public appendChild<T extends FakeNode>(child: T): T {
    child.parentNode = this;
    this.childNodes.push(child);
    return child;
  }
  public replaceChild(next: FakeNode, prev: FakeNode): void {
    const idx = this.childNodes.indexOf(prev);
    if (idx >= 0) {
      prev.parentNode = null;
      next.parentNode = this;
      this.childNodes[idx] = next;
    }
  }
  public normalize(): void {
    this.normalizeCalls += 1;
    for (let index = this.childNodes.length - 1; index > 0; index -= 1) {
      const current = this.childNodes[index];
      const previous = this.childNodes[index - 1];
      if (current instanceof FakeTextNode && previous instanceof FakeTextNode) {
        previous.nodeValue += current.nodeValue;
        this.childNodes.splice(index, 1);
      }
    }
  }
  public addEventListener(type: string, listener: (event: unknown) => void): void {
    const list = this.listeners.get(type) ?? [];
    list.push(listener);
    this.listeners.set(type, list);
  }
  public dispatch(type: string, event: Record<string, unknown> = {}): void {
    for (const listener of this.listeners.get(type) ?? []) {
      listener(event);
    }
  }
  public focus(): void { /* no-op */ }
  public select(): void { /* no-op */ }
  public scrollIntoView(): void {
    this.scrolledCalls += 1;
  }
}

function collectNodes(root: FakeElement): FakeNode[] {
  const result: FakeNode[] = [];
  const visit = (node: FakeNode) => {
    for (const child of (node instanceof FakeElement ? node.childNodes : [])) {
      result.push(child);
      if (child instanceof FakeElement) {
        visit(child);
      }
    }
  };
  visit(root);
  return result;
}

function collectMarks(root: FakeElement): FakeElement[] {
  return collectNodes(root).filter(
    (node): node is FakeElement => node instanceof FakeElement && node.tagName === 'MARK',
  );
}

function withFakeSearchDom(
  run: (ctx: {
    container: FakeElement;
    setParagraphs(lines: readonly string[]): void;
    countLabel: FakeElement;
    bar: FakeElement;
    input: FakeElement;
    clearButton: FakeElement;
    caseButton: FakeElement;
    wholeWordButton: FakeElement;
    flushFrames(maxFrames?: number): number;
    pendingFrameCount(): number;
    search: SearchController;
  }) => void,
): void {
  const previousDocument = (globalThis as Record<string, unknown>).document;
  const previousWindow = (globalThis as Record<string, unknown>).window;
  const previousNode = (globalThis as Record<string, unknown>).Node;
  const previousNodeFilter = (globalThis as Record<string, unknown>).NodeFilter;
  const previousHtmlElement = (globalThis as Record<string, unknown>).HTMLElement;
  const previousHtmlInputElement = (globalThis as Record<string, unknown>).HTMLInputElement;
  const previousHtmlButtonElement = (globalThis as Record<string, unknown>).HTMLButtonElement;

  const bar = new FakeElement('div', ['hidden']);
  const input = new FakeElement('input');
  const countLabel = new FakeElement('span');
  const prevButton = new FakeElement('button');
  const nextButton = new FakeElement('button');
  const closeButton = new FakeElement('button');
  const clearButton = new FakeElement('button', ['hidden']);
  const caseButton = new FakeElement('button');
  const wholeWordButton = new FakeElement('button');
  const container = new FakeElement('div');
  const elements: Record<string, FakeElement> = {
    'search-bar': bar,
    'search-input': input,
    'search-count': countLabel,
    'search-prev': prevButton,
    'search-next': nextButton,
    'search-close': closeButton,
    'search-clear': clearButton,
    'search-case': caseButton,
    'search-whole-word': wholeWordButton,
  };

  (globalThis as Record<string, unknown>).HTMLElement = FakeElement;
  (globalThis as Record<string, unknown>).HTMLInputElement = FakeElement;
  (globalThis as Record<string, unknown>).HTMLButtonElement = FakeElement;
  (globalThis as Record<string, unknown>).Node = { ELEMENT_NODE: 1, TEXT_NODE: 3 };
  (globalThis as Record<string, unknown>).NodeFilter = {
    SHOW_ELEMENT: 1,
    SHOW_TEXT: 4,
    FILTER_ACCEPT: 1,
    FILTER_REJECT: 2,
    FILTER_SKIP: 3,
  };
  const pendingTimers = new Map<number, () => void>();
  let nextTimerId = 1;
  const pendingFrames = new Map<number, () => void>();
  let nextFrameId = 1;
  (globalThis as Record<string, unknown>).window = {
    setTimeout: (cb: () => void) => {
      const id = nextTimerId;
      nextTimerId += 1;
      pendingTimers.set(id, cb);
      return id;
    },
    clearTimeout: (id: number) => {
      pendingTimers.delete(id);
    },
    requestAnimationFrame: (cb: () => void) => {
      const id = nextFrameId;
      nextFrameId += 1;
      pendingFrames.set(id, cb);
      return id;
    },
    cancelAnimationFrame: (id: number) => {
      pendingFrames.delete(id);
    },
  };
  const flushFrames = (maxFrames = 100): number => {
    let executed = 0;
    while (pendingFrames.size > 0 && executed < maxFrames) {
      const batch = [...pendingFrames.entries()];
      pendingFrames.clear();
      for (const [, cb] of batch) {
        cb();
        executed += 1;
      }
    }
    return executed;
  };
  (globalThis as Record<string, unknown>).document = {
    getElementById: (id: string) => elements[id] ?? null,
    createElement: (tag: string) => new FakeElement(tag),
    createTextNode: (text: string) => new FakeTextNode(text),
    querySelectorAll: (selector: string) => (
      selector === 'mark.showdocx-search-match' ? collectMarks(container) : []
    ),
    createTreeWalker: (
      root: FakeElement,
      _whatToShow: number,
      filter: { acceptNode(node: FakeNode): number },
    ) => {
      const nodes = collectNodes(root);
      let cursor = -1;
      const walker = {
        currentNode: root as FakeNode,
        nextNode(): boolean {
          while (cursor + 1 < nodes.length) {
            cursor += 1;
            const candidate = nodes[cursor]!;
            const verdict = filter.acceptNode(candidate);
            if (verdict === 1) {
              walker.currentNode = candidate;
              return true;
            }
          }
          return false;
        },
      };
      return walker;
    },
  };

  const setParagraphs = (lines: readonly string[]) => {
    container.childNodes.length = 0;
    for (const line of lines) {
      const p = new FakeElement('p');
      p.appendChild(new FakeTextNode(line));
      container.appendChild(p);
    }
  };

  try {
    const search = new SearchController(() => container as unknown as HTMLElement);
    run({
      container,
      setParagraphs,
      countLabel,
      bar,
      input,
      clearButton,
      caseButton,
      wholeWordButton,
      flushFrames,
      pendingFrameCount: () => pendingFrames.size,
      search,
    });
  } finally {
    (globalThis as Record<string, unknown>).document = previousDocument;
    (globalThis as Record<string, unknown>).window = previousWindow;
    (globalThis as Record<string, unknown>).Node = previousNode;
    (globalThis as Record<string, unknown>).NodeFilter = previousNodeFilter;
    (globalThis as Record<string, unknown>).HTMLElement = previousHtmlElement;
    (globalThis as Record<string, unknown>).HTMLInputElement = previousHtmlInputElement;
    (globalThis as Record<string, unknown>).HTMLButtonElement = previousHtmlButtonElement;
  }
}

describe('Workspace search match indexing and hit reveal', () => {
  it('records zero-based in-file matchIndex per document and forwards it from openAtHit', async () => {
    const { module, executedCommands } = loadWorkspaceSearch();
    const firstUri = makeUri('/workspace/a.docx');
    const secondUri = makeUri('/workspace/b.docx');
    const files = new Map<string, Uint8Array>([
      [firstUri.toString(), await buildDocx([
        'Clause one applies.',
        'Unrelated paragraph.',
        'Clause two and clause three apply.',
      ])],
      [secondUri.toString(), await buildDocx([
        'Another clause here.',
        'Final clause there.',
      ])],
    ]);

    const index = new module.DocumentTextIndex({
      stat: async (target) => ({ ctime: 1, mtime: 1, size: files.get(target.toString())!.byteLength }),
      readFile: async (target) => files.get(target.toString())!,
    });

    const outcome = await module.searchDocuments([firstUri, secondUri], 'clause', index);
    assert.equal(outcome.hits.length, 5);
    assert.deepEqual(
      Array.from(outcome.hits, (hit) => ({ file: hit.uri.path, line: hit.line, matchIndex: hit.matchIndex })),
      [
        { file: '/workspace/a.docx', line: 0, matchIndex: 0 },
        { file: '/workspace/a.docx', line: 2, matchIndex: 1 },
        { file: '/workspace/a.docx', line: 2, matchIndex: 2 },
        { file: '/workspace/b.docx', line: 0, matchIndex: 0 },
        { file: '/workspace/b.docx', line: 1, matchIndex: 1 },
      ],
    );

    const chosenHit = outcome.hits[2]!;
    await module.openAtHit(chosenHit, 'clause');
    assert.equal(executedCommands.length, 2);
    assert.equal(executedCommands[0]?.command, 'vscode.openWith');
    assert.equal(executedCommands[0]?.args[0], firstUri);
    assert.equal(executedCommands[0]?.args[1], 'showDocx.docxViewer');
    assert.equal(executedCommands[1]?.command, 'showDocx.searchFor');
    assert.equal(executedCommands[1]?.args[0], 'clause');
    const targetArg = executedCommands[1]?.args[1] as { uri?: FakeUri; matchIndex?: number; line?: number };
    assert.equal(targetArg.uri, firstUri);
    assert.equal(targetArg.matchIndex, 2);
    assert.equal(targetArg.line, 2);
  });
});

describe('SearchController reveal target and deferred refresh', () => {
  it('selects and clamps target match indices cleanly', () => {
    assert.equal(selectMatchIndex(0, 2), -1);
    assert.equal(selectMatchIndex(4, undefined), 0);
    assert.equal(selectMatchIndex(4, -1), 0);
    assert.equal(selectMatchIndex(4, 2), 2);
    assert.equal(selectMatchIndex(4, 10), 3);
  });

  it('reveals the requested match index immediately when the container is already rendered', () => {
    withFakeSearchDom(({ container, setParagraphs, countLabel, search }) => {
      setParagraphs([
        'Alpha one',
        'Alpha two',
        'Alpha three',
        'Alpha four',
      ]);

      search.open('alpha', { targetIndex: 2 });

      assert.equal(countLabel.textContent, '3/4');
      assert.equal(search.hasPendingReveal, false);
      const marks = collectMarks(container);
      assert.equal(marks.length, 4);
      assert.equal(marks[2]?.classList.contains('showdocx-search-current'), true);
      assert.equal(marks[2]?.scrolledCalls, 1);
      assert.equal(marks[0]?.scrolledCalls, 0);
    });
  });

  it('defers scanning while unrendered, consumes pendingReveal once on refresh, and preserves navigation on later refreshes', () => {
    withFakeSearchDom(({ container, setParagraphs, countLabel, search }) => {
      // Container is empty before rendering completes.
      search.open('alpha', { targetIndex: 0, defer: true });
      search.open('alpha', { targetIndex: 2, defer: true });
      assert.equal(search.hasPendingReveal, true);
      assert.equal(collectMarks(container).length, 0);

      // Rendering finishes: refresh applies only the latest deferred reveal once.
      setParagraphs([
        'Alpha one',
        'Alpha two',
        'Alpha three',
        'Alpha four',
      ]);
      const revealed = search.refresh();
      assert.equal(revealed, true);
      assert.equal(search.hasPendingReveal, false);
      assert.equal(countLabel.textContent, '3/4');

      // User advances to the next match; a subsequent refresh (mode switch)
      // must not jump back to the already-consumed reveal target.
      search.next();
      assert.equal(countLabel.textContent, '4/4');

      const refreshedAgain = search.refresh();
      assert.equal(refreshedAgain, true);
      assert.equal(countLabel.textContent, '4/4');
    });
  });

  it('flushes a pending debounced search on Enter and lands on the first match instead of skipping to the second (O24)', () => {
    withFakeSearchDom(({ container, setParagraphs, countLabel, input, search }) => {
      setParagraphs([
        'Alpha one',
        'Alpha two',
        'Alpha three',
      ]);

      search.open();
      input.value = 'alpha';
      // Typing schedules the 150ms debounced search; it has not fired yet.
      input.dispatch('input');
      assert.equal(collectMarks(container).length, 0);

      // Pressing Enter before the debounce expires executes immediately and stays on match 1/3.
      let prevented = false;
      input.dispatch('keydown', {
        key: 'Enter',
        shiftKey: false,
        preventDefault: () => { prevented = true; },
      });
      assert.equal(prevented, true);
      assert.equal(countLabel.textContent, '1/3');
      const marks = collectMarks(container);
      assert.equal(marks[0]?.classList.contains('showdocx-search-current'), true);
      assert.equal(marks[1]?.classList.contains('showdocx-search-current'), false);

      // A second Enter advances normally to match 2/3.
      input.dispatch('keydown', {
        key: 'Enter',
        shiftKey: false,
        preventDefault: () => undefined,
      });
      assert.equal(countLabel.textContent, '2/3');

      // Typing a new query and pressing Shift+Enter before debounce also lands on match 1/3.
      input.value = 'Alpha';
      input.dispatch('input');
      input.dispatch('keydown', {
        key: 'Enter',
        shiftKey: true,
        preventDefault: () => undefined,
      });
      assert.equal(countLabel.textContent, '1/3');
    });
  });

  it('normalizes each unique parent once when clearing many marks in one paragraph (O47)', () => {
    withFakeSearchDom(({ container, setParagraphs, search }) => {
      setParagraphs(['cat cat cat cat cat cat', 'another cat']);
      search.open('cat');
      assert.equal(collectMarks(container).length, 7);

      const firstParagraph = container.childNodes[0] as FakeElement;
      const secondParagraph = container.childNodes[1] as FakeElement;
      firstParagraph.normalizeCalls = 0;
      secondParagraph.normalizeCalls = 0;

      search.close();
      assert.equal(firstParagraph.normalizeCalls, 1);
      assert.equal(secondParagraph.normalizeCalls, 1);
      assert.equal(firstParagraph.textContent, 'cat cat cat cat cat cat');
    });
  });

  it('chunks match highlighting across animation frames for large documents, wraps target immediately, and cancels cleanly (O47)', () => {
    withFakeSearchDom(({ container, setParagraphs, countLabel, flushFrames, pendingFrameCount, search }) => {
      const totalParagraphs = HIGHLIGHT_CHUNK_SIZE * 2 + 25;
      setParagraphs(Array.from({ length: totalParagraphs }, (_, index) => `Clause ${index}`));

      // Open directly at the last match: frame 0 must wrap that target plus the first chunk only.
      search.open('Clause', { targetIndex: totalParagraphs - 1 });
      assert.equal(countLabel.textContent, `${totalParagraphs}/${totalParagraphs}`);
      const initialMarks = collectMarks(container);
      assert.equal(initialMarks.length, HIGHLIGHT_CHUNK_SIZE + 1);
      assert.equal(
        initialMarks.some((mark) => mark.classList.contains('showdocx-search-current')),
        true,
      );
      assert.equal(pendingFrameCount(), 1);

      // Navigating backward to an unhighlighted match wraps it on demand before scrolling.
      search.prev();
      assert.equal(countLabel.textContent, `${totalParagraphs - 1}/${totalParagraphs}`);
      assert.equal(
        collectMarks(container).filter((mark) => mark.classList.contains('showdocx-search-current')).length,
        1,
      );

      // Flushing animation frames completes the remaining chunks.
      const ran = flushFrames();
      assert.ok(ran >= 2);
      assert.equal(collectMarks(container).length, totalParagraphs);
      assert.equal(pendingFrameCount(), 0);

      // Starting a new chunked search and closing cancels pending frames without injecting stale marks.
      search.open('Clause');
      assert.equal(pendingFrameCount(), 1);
      search.close();
      assert.equal(pendingFrameCount(), 0);
      assert.equal(collectMarks(container).length, 0);
    });
  });

  it('does not jump scroll on mode-switch refresh({ scrollToMatch: false }) unless a pendingReveal exists (O47)', () => {
    withFakeSearchDom(({ container, setParagraphs, search }) => {
      setParagraphs(['Alpha one', 'Alpha two']);
      search.open('Alpha');
      assert.equal(collectMarks(container)[0]?.scrolledCalls, 1);

      const jumped = search.refresh({ scrollToMatch: false });
      assert.equal(jumped, false);
      assert.equal(collectMarks(container)[0]?.scrolledCalls, 0);

      // A deferred reveal still scrolls and reports true even with scrollToMatch: false.
      search.open('Alpha', { targetIndex: 1, defer: true });
      const revealed = search.refresh({ scrollToMatch: false });
      assert.equal(revealed, true);
      assert.equal(collectMarks(container)[1]?.scrolledCalls, 1);
    });
  });
});

describe('Search options, F3 navigation, clear button, and no-match feedback (O48)', () => {
  it('supports matchCase, Unicode wholeWord, and combined matching in findSearchMatches', () => {
    const sample = 'Cat scatter cat cat_1 \u0130STANBUL istanbulx';
    assert.deepEqual(
      findSearchMatches(sample, 'cat', 100, { matchCase: true }).matches.map((m) => sample.slice(m.start, m.end)),
      ['cat', 'cat', 'cat'],
    );
    assert.deepEqual(
      findSearchMatches(sample, 'cat', 100, { wholeWord: true }).matches.map((m) => sample.slice(m.start, m.end)),
      ['Cat', 'cat'],
    );
    assert.deepEqual(
      findSearchMatches(sample, 'cat', 100, { matchCase: true, wholeWord: true }).matches.map((m) => sample.slice(m.start, m.end)),
      ['cat'],
    );
    assert.deepEqual(
      findSearchMatches(sample, 'istanbul', 100, { wholeWord: true }).matches.map((m) => sample.slice(m.start, m.end)),
      ['\u0130STANBUL'],
    );
    // Limit counts only accepted whole-word matches, not rejected substring hits.
    const limited = findSearchMatches('scatter scatter cat cat', 'cat', 1, { wholeWord: true });
    assert.equal(limited.matches.length, 1);
    assert.equal(limited.truncated, true);
  });

  it('wires Match Case, Whole Word, Clear button, F3/Shift+F3, and 0/0 visual no-match state', () => {
    withFakeSearchDom(({
      setParagraphs,
      countLabel,
      bar,
      input,
      clearButton,
      caseButton,
      wholeWordButton,
      search,
    }) => {
      setParagraphs(['Cat scatter cat']);
      search.open('cat');

      assert.equal(clearButton.classList.contains('hidden'), false);
      assert.equal(countLabel.textContent, '1/3');
      assert.equal(bar.classList.contains('search-no-matches'), false);

      // F3 advances and Shift+F3 moves backward.
      bar.dispatch('keydown', {
        key: 'F3',
        shiftKey: false,
        altKey: false,
        ctrlKey: false,
        metaKey: false,
        preventDefault: () => undefined,
        stopPropagation: () => undefined,
      });
      assert.equal(countLabel.textContent, '2/3');
      bar.dispatch('keydown', {
        key: 'F3',
        shiftKey: true,
        altKey: false,
        ctrlKey: false,
        metaKey: false,
        preventDefault: () => undefined,
        stopPropagation: () => undefined,
      });
      assert.equal(countLabel.textContent, '1/3');

      // Match Case reduces 3 -> 2 ("scatter" and "cat").
      caseButton.dispatch('click');
      assert.equal(caseButton.getAttribute('aria-pressed'), 'true');
      assert.equal(caseButton.classList.contains('active'), true);
      assert.equal(countLabel.textContent, '1/2');

      // Whole Word further narrows to only standalone lowercase "cat".
      wholeWordButton.dispatch('click');
      assert.equal(wholeWordButton.getAttribute('aria-pressed'), 'true');
      assert.equal(countLabel.textContent, '1/1');

      // Non-matching query highlights 0/0 error state.
      search.executeSearch('missing');
      assert.equal(countLabel.textContent, '0/0');
      assert.equal(bar.classList.contains('search-no-matches'), true);
      assert.equal(input.getAttribute('aria-invalid'), 'true');

      // Clear button resets query, hides itself, and clears the no-match state.
      clearButton.dispatch('click');
      assert.equal(input.value, '');
      assert.equal(clearButton.classList.contains('hidden'), true);
      assert.equal(bar.classList.contains('search-no-matches'), false);
      assert.equal(input.getAttribute('aria-invalid'), null);
    });
  });
});

describe('Whole Word boundaries by code point and deferred reveals across option toggles', () => {
  const wholeWords = (text: string, query: string, matchCase = false): string[] => (
    findSearchMatches(text, query, 100, { wholeWord: true, matchCase })
      .matches.map((match) => `${match.start}-${match.end}`)
  );

  it('treats combining marks and joiners as part of the word around a match', () => {
    // "cafe" followed by a combining acute is the word "café", not "cafe".
    const decomposed = 'café cafe';
    assert.deepEqual(wholeWords(decomposed, 'cafe'), ['6-10']);
    assert.deepEqual(wholeWords(decomposed, 'cafe', true), ['6-10']);
    // Marks before the match attach to the letter they follow, however many there are.
    assert.deepEqual(wholeWords('é̂cafe', 'cafe'), []);
    assert.deepEqual(wholeWords('é̂cafe', 'cafe', true), []);
    // A zero-width non-joiner sits inside a Persian word; a zero-width space separates words.
    const persian = 'می‌خواهم';
    assert.deepEqual(wholeWords(persian, 'خواهم'), []);
    assert.deepEqual(wholeWords('a​cafe', 'cafe'), ['2-6']);
  });

  it('reads astral neighbors as whole code points and keeps folded offsets', () => {
    // An astral letter (two code units) continues the word on either side.
    assert.deepEqual(wholeWords('\u{1D400}cafe', 'cafe'), []);
    assert.deepEqual(wholeWords('cafe\u{1D400}', 'cafe'), []);
    // An emoji, even one built from a ZWJ sequence, is not a word character.
    assert.deepEqual(wholeWords('\u{1F469}‍\u{1F4BB} cafe \u{1F600}', 'cafe'), ['6-10']);
    assert.deepEqual(wholeWords('cafe\u{1F600}', 'cafe'), ['0-4']);
    // Folding drops the combining dot of "İ"; the match still ends after it.
    assert.deepEqual(wholeWords('İstanbul city', 'istanbul'), ['0-9']);
    assert.deepEqual(wholeWords('İSTANBUĹ', 'istanbul'), []);
  });

  it('keeps a deferred reveal when Match Case or Whole Word change before the document renders', () => {
    withFakeSearchDom(({ container, setParagraphs, countLabel, caseButton, wholeWordButton, search }) => {
      search.open('alpha', { targetIndex: 2, defer: true });
      caseButton.dispatch('click');
      wholeWordButton.dispatch('click');
      assert.equal(search.isMatchCase, true);
      assert.equal(search.isWholeWord, true);
      assert.equal(search.hasPendingReveal, true);
      assert.equal(collectMarks(container).length, 0);

      // A direct search of the still-empty container does not use the reveal up either.
      assert.equal(search.executeSearch('alpha'), false);
      assert.equal(search.hasPendingReveal, true);

      setParagraphs(['alpha one', 'Alpha two', 'alpha three', 'alphabet', 'alpha five']);
      assert.equal(search.refresh({ scrollToMatch: false }), true);
      assert.equal(search.hasPendingReveal, false);
      // Case-sensitive whole words: "alpha" x3; the third is the requested target.
      assert.equal(countLabel.textContent, '3/3');
      const current = collectMarks(container).filter((mark) => mark.classList.contains('showdocx-search-current'));
      assert.equal(current.length, 1);
      assert.equal(current[0]?.parentNode, container.childNodes[4]);
    });
  });
});
