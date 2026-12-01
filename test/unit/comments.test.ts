import { strict as assert } from 'node:assert';
import { describe, it } from 'mocha';
import {
  CommentsController,
  TEXT_BLOCK_SELECTOR,
  VISUAL_COMMENTS_HIGHLIGHT,
  VISUAL_COMMENT_ACTIVE_HIGHLIGHT,
  buildCommentEntries,
  clearVisualCommentHighlights,
  createTextAnchorMatcher,
  filterCommentEntries,
  findTextAnchor,
  formatCommentDate,
  formatCommentsAsMarkdown,
  syncVisualCommentHighlights,
} from '../../webview-src/comments';
import type { CommentEntry } from '../../webview-src/comments';
import type { DocumentStructure } from '../../webview-src/types';

interface FakeBlock {
  readonly tagName: string;
  readonly textContent: string;
  readonly children?: readonly FakeBlock[];
  readonly hidden?: boolean;
}

function makeBlock(
  tagName: string,
  textContent: string,
  options: { children?: readonly FakeBlock[]; hidden?: boolean } = {},
): HTMLElement {
  const childElements = options.children ?? [];
  const block = {
    tagName: tagName.toUpperCase(),
    textContent,
    nodeType: 1,
    dataset: {},
    classList: {
      contains: (cls: string) => cls === 'hidden' && Boolean(options.hidden),
    },
    closest: (selector: string) => (selector === '.hidden' && options.hidden ? block : null),
    matches: (selector: string) => selector === TEXT_BLOCK_SELECTOR,
    querySelector: (selector: string) => (
      selector === TEXT_BLOCK_SELECTOR && childElements.length > 0 ? childElements[0] : null
    ),
    childNodes: childElements,
  };
  return block as unknown as HTMLElement;
}

function makeContainer(
  blocks: readonly HTMLElement[],
  options: {
    commentRefs?: Readonly<Record<string, HTMLElement>>;
    revisionRefs?: Readonly<Record<string, HTMLElement>>;
  } = {},
): HTMLElement {
  const commentElements = Object.entries(options.commentRefs ?? {}).map(([id, element]) => {
    (element as unknown as { dataset: Record<string, string> }).dataset.commentId = id;
    return element;
  });
  const revisionElements = Object.entries(options.revisionRefs ?? {}).map(([id, element]) => {
    (element as unknown as { dataset: Record<string, string> }).dataset.revisionId = id;
    return element;
  });

  return {
    querySelectorAll: (selector: string) => {
      if (selector === TEXT_BLOCK_SELECTOR) {
        return blocks;
      }
      if (selector.includes('data-comment-id')) {
        return commentElements;
      }
      if (selector.includes('data-revision-id')) {
        return revisionElements;
      }
      return [];
    },
  } as unknown as HTMLElement;
}

describe('Text mode comment and revision anchor resolution', () => {
  it('matches normalized anchor text against leaf content blocks', () => {
    const heading = makeBlock('h1', 'Reviewed   Document');
    const paragraph = makeBlock('p', 'A sentence that\n  carries a reviewer comment.');
    const container = makeContainer([heading, paragraph]);

    const resolved = findTextAnchor(container, 'carries   a reviewer comment');

    assert.equal(resolved, paragraph);
  });

  it('prefers inner leaf blocks over wrapper td or blockquote elements', () => {
    const innerParagraph = makeBlock('p', 'Cell paragraph text');
    const wrapperTd = makeBlock('td', 'Cell paragraph text', {
      children: [innerParagraph as unknown as FakeBlock],
    });
    const directTd = makeBlock('td', 'Direct cell text');
    const container = makeContainer([wrapperTd, innerParagraph, directTd]);

    assert.equal(findTextAnchor(container, 'Cell paragraph'), innerParagraph);
    assert.equal(findTextAnchor(container, 'Direct cell'), directTd);
  });

  it('walks in reading order so repeated phrases attach to successive blocks', () => {
    const first = makeBlock('p', 'Clause with repeated phrase in first block.');
    const second = makeBlock('p', 'Clause with repeated phrase in second block.');
    const container = makeContainer([first, second]);
    const match = createTextAnchorMatcher(container);

    assert.equal(match('repeated phrase'), first);
    assert.equal(match('repeated phrase'), second);
  });

  it('matches multiple distinct anchors within the same block in reading order', () => {
    const paragraph = makeBlock('p', 'First phrase and second phrase in one paragraph.');
    const next = makeBlock('p', 'Another paragraph.');
    const container = makeContainer([paragraph, next]);
    const match = createTextAnchorMatcher(container);

    assert.equal(match('First phrase'), paragraph);
    assert.equal(match('second phrase'), paragraph);
    assert.equal(match('Another paragraph'), next);
  });

  it('matches the first non-empty block when anchorText spans multiple blocks', () => {
    const intro = makeBlock('p', 'Unrelated introduction.');
    const firstSpanned = makeBlock('p', 'First spanned block.');
    const secondSpanned = makeBlock('p', 'Second spanned block.');
    const container = makeContainer([intro, firstSpanned, secondSpanned]);

    assert.equal(
      findTextAnchor(container, 'First spanned block. Second spanned block.'),
      firstSpanned,
    );
    assert.equal(
      findTextAnchor(container, 'First spanned\nSecond spanned'),
      firstSpanned,
    );
  });

  it('resolves comments and tracked insertions in Text mode while leaving deletions unanchored', () => {
    const commentBlock = makeBlock('p', 'A sentence that carries a reviewer comment.');
    const revisionBlock = makeBlock('p', 'Base text with an inserted phrase and .');
    const container = makeContainer([commentBlock, revisionBlock]);

    const structure: DocumentStructure = {
      headingStyles: [],
      comments: [
        {
          id: '0',
          author: 'Alice Reviewer',
          text: 'Please clarify this sentence.',
          anchorText: 'A sentence that carries a reviewer comment.',
        },
      ],
      commentOrder: ['0'],
      revisions: [
        {
          id: '1',
          type: 'insertion',
          author: 'Alice Reviewer',
          text: 'an inserted phrase',
        },
        {
          id: '2',
          type: 'deletion',
          author: 'Alice Reviewer',
          text: 'Base text',
        },
      ],
    };

    const entries = buildCommentEntries(container, structure);

    assert.equal(entries.length, 3);
    assert.equal(entries[0]?.anchor, commentBlock);
    assert.equal(entries[1]?.anchor, revisionBlock);
    assert.equal(entries[2]?.anchor, undefined);
  });

  it('keeps a reply comment anchored to its parent block without advancing past repeated phrases', () => {
    const firstParagraph = makeBlock('p', 'Paragraph one with Repeated phrase.');
    const secondParagraph = makeBlock('p', 'Paragraph two with Repeated phrase.');
    const container = makeContainer([firstParagraph, secondParagraph]);

    const structure: DocumentStructure = {
      headingStyles: [],
      comments: [
        {
          id: '1',
          author: 'Alice',
          text: 'Comment on first occurrence.',
          anchorText: 'Repeated phrase',
        },
        {
          id: '2',
          author: 'Bob',
          text: 'Reply to Alice.',
          replyTo: '1',
          anchorText: 'Repeated phrase',
        },
        {
          id: '3',
          author: 'Carol',
          text: 'Comment on second occurrence.',
          anchorText: 'Repeated phrase',
        },
      ],
      commentOrder: ['1', '2', '3'],
      revisions: [],
    };

    const entries = buildCommentEntries(container, structure);

    assert.equal(entries.length, 3);
    assert.equal(entries[0]?.anchor, firstParagraph);
    assert.equal(entries[1]?.anchor, firstParagraph);
    assert.equal(entries[2]?.anchor, secondParagraph);
  });

  it('anchors every reply in a thread longer than the call stack is deep', () => {
    const paragraph = makeBlock('p', 'The clause under discussion.');
    const container = makeContainer([paragraph]);
    const length = 100_000;
    const comments = Array.from({ length }, (_, index) => ({
      id: String(index),
      author: 'A',
      text: `Reply ${index}`,
      ...(index === 0 ? { anchorText: 'clause under discussion' } : { replyTo: String(index - 1) }),
    }));

    // The deepest reply first, so the whole thread is walked from its end.
    const entries = buildCommentEntries(container, {
      headingStyles: [],
      comments,
      commentOrder: comments.map((comment) => comment.id).reverse(),
      revisions: [],
    });

    assert.equal(entries.length, length);
    assert.ok(entries.every((entry) => entry.anchor === paragraph));
  });

  it('anchors a thread that answers itself by each comment\'s own text', () => {
    const first = makeBlock('p', 'First paragraph.');
    const second = makeBlock('p', 'Second paragraph.');
    const container = makeContainer([first, second]);

    const entries = buildCommentEntries(container, {
      headingStyles: [],
      comments: [
        { id: 'a', author: 'A', text: 'one', replyTo: 'b', anchorText: 'Second paragraph' },
        { id: 'b', author: 'B', text: 'two', replyTo: 'a', anchorText: 'Second paragraph' },
      ],
      commentOrder: ['a', 'b'],
      revisions: [],
    });

    assert.deepEqual(entries.map((entry) => entry.anchor), [second, second]);
  });

  it('stops comparing anchors with blocks once its budget is spent', () => {
    const blocks = Array.from({ length: 10 }, (_, index) => makeBlock('p', `Block ${index} text.`));
    const container = makeContainer(blocks);

    assert.equal(createTextAnchorMatcher(container)('Block 8'), blocks[8]);

    const limited = createTextAnchorMatcher(container, 5);
    assert.equal(limited('Block 3'), blocks[3]);
    // Block 9 is six blocks on, and two visits are left.
    assert.equal(limited('Block 9'), undefined);
    assert.equal(limited('Block 0'), undefined);
  });
});

describe('Filtering and exporting comments and tracked changes', () => {
  const sampleEntries: CommentEntry[] = [
    {
      author: 'Alice',
      text: 'Open comment.',
      type: 'comment',
      date: '2026-01-15T10:00:00Z',
    },
    {
      author: 'Bob',
      text: 'Reply to Alice.',
      type: 'comment',
      isReply: true,
    },
    {
      author: 'Carol',
      text: 'Done and resolved.',
      type: 'comment',
      resolved: true,
    },
    {
      author: 'Alice',
      text: 'Added clause.',
      type: 'insertion',
    },
    {
      author: 'Bob',
      text: 'Removed clause.',
      type: 'deletion',
    },
  ];

  it('filters entries by All, Open, Resolved, and Changes', () => {
    assert.equal(filterCommentEntries(sampleEntries, 'all').length, 5);
    assert.deepEqual(
      filterCommentEntries(sampleEntries, 'open').map((entry) => entry.text),
      ['Open comment.', 'Reply to Alice.'],
    );
    assert.deepEqual(
      filterCommentEntries(sampleEntries, 'resolved').map((entry) => entry.text),
      ['Done and resolved.'],
    );
    assert.deepEqual(
      filterCommentEntries(sampleEntries, 'changes').map((entry) => entry.text),
      ['Added clause.', 'Removed clause.'],
    );
  });

  it('formats comment and revision entries as Markdown and returns empty string for none', () => {
    assert.equal(formatCommentsAsMarkdown([]), '');

    const expectedDate = formatCommentDate('2026-01-15T10:00:00Z');
    const markdown = formatCommentsAsMarkdown(sampleEntries);

    assert.equal(
      markdown,
      [
        '# Comments and Tracked Changes',
        '',
        `- **[Comment]** **Alice** (${expectedDate}): Open comment.`,
        '- **[Reply]** **Bob**: Reply to Alice.',
        '- **[Resolved]** **Carol**: Done and resolved.',
        '- **[Added]** **Alice**: Added clause.',
        '- **[Deleted]** **Bob**: Removed clause.',
        '',
      ].join('\n'),
    );
  });
});

describe('CommentsController keyboard and ARIA accessibility', () => {
  type Listener = (event: unknown) => void;

  class FakeClassList {
    private readonly values = new Set<string>();
    public constructor(initial: readonly string[] = []) {
      for (const name of initial) {
        this.values.add(name);
      }
    }
    public add(...names: string[]): void {
      for (const name of names) {
        this.values.add(name);
      }
    }
    public remove(...names: string[]): void {
      for (const name of names) {
        this.values.delete(name);
      }
    }
    public contains(name: string): boolean {
      return this.values.has(name);
    }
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

  class FakeDomElement {
    public readonly tagName: string;
    public readonly classList: FakeClassList;
    public readonly children: FakeDomElement[] = [];
    public readonly attributes = new Map<string, string>();
    public readonly dataset: Record<string, string> = {};
    public readonly listeners = new Map<string, Listener[]>();
    public readonly styleProps = new Map<string, string>();
    public readonly style = {
      setProperty: (name: string, value: string) => { this.styleProps.set(name, value); },
      getPropertyValue: (name: string) => this.styleProps.get(name) ?? '',
    };
    public parentElement: FakeDomElement | null = null;
    public type = '';
    public title = '';
    public textContent = '';
    public disabled = false;
    public isConnected = true;
    public scrollCalls: Array<{ behavior?: string; block?: string }> = [];

    public constructor(
      tagName: string,
      private readonly onFocus: (el: FakeDomElement) => void,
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

    public get className(): string {
      return this.attributes.get('class') ?? '';
    }

    public setAttribute(name: string, value: string): void {
      this.attributes.set(name, value);
      if (name === 'data-comment-filter') {
        this.dataset.commentFilter = value;
      }
    }

    public getAttribute(name: string): string | null {
      return this.attributes.get(name) ?? null;
    }

    public removeAttribute(name: string): void {
      this.attributes.delete(name);
    }

    public appendChild(child: FakeDomElement): FakeDomElement {
      child.parentElement = this;
      this.children.push(child);
      return child;
    }

    public append(...nodes: FakeDomElement[]): void {
      for (const node of nodes) {
        this.appendChild(node);
      }
    }

    public insertBefore(node: FakeDomElement, reference: FakeDomElement | null): FakeDomElement {
      node.parentElement = this;
      const idx = reference ? this.children.indexOf(reference) : -1;
      if (idx >= 0) {
        this.children.splice(idx, 0, node);
      } else {
        this.children.push(node);
      }
      return node;
    }

    public replaceChildren(...nodes: FakeDomElement[]): void {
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

    public closest(selector: string): FakeDomElement | null {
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

    public querySelectorAll(selector: string): FakeDomElement[] {
      const matches: FakeDomElement[] = [];
      const visit = (node: FakeDomElement) => {
        for (const child of node.children) {
          if (
            selector === 'button.comment-card.comment-anchored'
            && child.tagName === 'BUTTON'
            && child.classList.contains('comment-card')
            && child.classList.contains('comment-anchored')
          ) {
            matches.push(child);
          }
          visit(child);
        }
      };
      visit(this);
      return matches;
    }

    public focus(): void {
      this.onFocus(this);
    }

    public scrollIntoView(options?: { behavior?: string; block?: string }): void {
      this.scrollCalls.push(options ?? {});
    }
  }

  function withFakeCommentsDom(
    options: { reducedMotion?: boolean },
    run: (ctx: {
      sidebar: FakeDomElement;
      list: FakeDomElement;
      toggleButton: FakeDomElement;
      viewport: FakeDomElement;
      getActiveElement(): FakeDomElement | null;
      setActiveElement(el: FakeDomElement | null): void;
      controller: CommentsController;
      commentAnchor: FakeDomElement;
    }) => void,
  ): void {
    const globals = globalThis as Record<string, unknown>;
    const saved = {
      document: globals.document,
      window: globals.window,
      HTMLElement: globals.HTMLElement,
      HTMLButtonElement: globals.HTMLButtonElement,
    };

    let activeElement: FakeDomElement | null = null;
    const setActive = (el: FakeDomElement | null) => {
      activeElement = el;
    };

    const sidebar = new FakeDomElement('aside', setActive, ['hidden']);
    const list = new FakeDomElement('div', setActive);
    sidebar.appendChild(list);
    const closeButton = new FakeDomElement('button', setActive);
    sidebar.appendChild(closeButton);
    const toggleButton = new FakeDomElement('button', setActive);
    const countBadge = new FakeDomElement('span', setActive, ['hidden']);
    const viewport = new FakeDomElement('main', setActive);

    const byId: Record<string, FakeDomElement> = {
      'comments-sidebar': sidebar,
      'comments-list': list,
      'comments-close': closeButton,
      'comments-toggle': toggleButton,
      'comment-count': countBadge,
      viewport,
    };

    globals.HTMLElement = FakeDomElement;
    globals.HTMLButtonElement = FakeDomElement;
    globals.window = {
      matchMedia: (query: string) => ({
        matches: query.includes('prefers-reduced-motion') && Boolean(options.reducedMotion),
      }),
    };
    globals.document = {
      body: new FakeDomElement('body', setActive),
      documentElement: new FakeDomElement('html', setActive),
      get activeElement() {
        return activeElement;
      },
      getElementById: (id: string) => byId[id] ?? null,
      createElement: (tag: string) => new FakeDomElement(tag, setActive),
    };

    const commentAnchor = new FakeDomElement('span', setActive);
    const container = makeContainer([], {
      commentRefs: { '0': commentAnchor as unknown as HTMLElement },
    });

    try {
      const controller = new CommentsController(() => container);
      run({
        sidebar,
        list,
        toggleButton,
        viewport,
        getActiveElement: () => activeElement,
        setActiveElement: setActive,
        controller,
        commentAnchor,
      });
    } finally {
      globals.document = saved.document;
      globals.window = saved.window;
      globals.HTMLElement = saved.HTMLElement;
      globals.HTMLButtonElement = saved.HTMLButtonElement;
    }
  }

  it('renders anchored cards as buttons, sets filter aria-pressed, announces badge counts, and restores focus on Escape', () => {
    withFakeCommentsDom({ reducedMotion: true }, ({
      sidebar,
      list,
      toggleButton,
      getActiveElement,
      setActiveElement,
      controller,
      commentAnchor,
    }) => {
      assert.equal(toggleButton.getAttribute('aria-controls'), 'comments-sidebar');
      assert.equal(toggleButton.getAttribute('aria-expanded'), 'false');

      controller.setStructure({
        headingStyles: [],
        comments: [
          { id: '0', author: 'Alice', text: 'Clarify this.', anchorText: 'Clarify' },
        ],
        commentOrder: ['0'],
        revisions: [
          { id: '9', type: 'deletion', author: 'Bob', text: 'Removed wording' },
        ],
      });
      assert.equal(toggleButton.getAttribute('aria-label'), 'Toggle comments and changes (2)');

      setActiveElement(toggleButton);
      controller.open();
      assert.equal(toggleButton.getAttribute('aria-expanded'), 'true');

      const toolbar = sidebar.children[0];
      assert.equal(toolbar?.getAttribute('role'), 'group');
      const filterButtons = toolbar?.children.filter((el) => el.getAttribute('data-comment-filter') !== null) ?? [];
      assert.equal(filterButtons.length, 4);
      assert.equal(filterButtons[0]?.getAttribute('aria-pressed'), 'true');
      assert.equal(filterButtons[3]?.getAttribute('aria-pressed'), 'false');

      // Anchored comment renders as <button type="button">, unanchored deletion as <div>.
      assert.equal(list.children.length, 2);
      assert.equal(list.children[0]?.tagName, 'BUTTON');
      assert.equal(list.children[0]?.type, 'button');
      assert.equal(list.children[1]?.tagName, 'DIV');

      // Activating the anchored card respects prefers-reduced-motion: reduce.
      list.children[0]?.dispatch('click');
      assert.equal(commentAnchor.scrollCalls.length, 1);
      assert.equal(commentAnchor.scrollCalls[0]?.behavior, 'auto');

      // Changing filter updates aria-pressed on filter buttons.
      controller.setFilter('changes');
      assert.equal(filterButtons[0]?.getAttribute('aria-pressed'), 'false');
      assert.equal(filterButtons[3]?.getAttribute('aria-pressed'), 'true');

      // Pressing Escape inside sidebar closes it and restores focus to trigger.
      let prevented = false;
      sidebar.dispatch('keydown', {
        key: 'Escape',
        preventDefault: () => { prevented = true; },
        stopPropagation: () => undefined,
      });
      assert.equal(prevented, true);
      assert.equal(controller.isOpen, false);
      assert.equal(toggleButton.getAttribute('aria-expanded'), 'false');
      assert.equal(getActiveElement(), toggleButton);
    });
  });

  it('uses smooth scroll behavior when prefers-reduced-motion is not active', () => {
    withFakeCommentsDom({ reducedMotion: false }, ({ list, controller, commentAnchor }) => {
      controller.setStructure({
        headingStyles: [],
        comments: [{ id: '0', author: 'Alice', text: 'Note' }],
        commentOrder: ['0'],
        revisions: [],
      });
      controller.open();
      list.children[0]?.dispatch('click');
      assert.equal(commentAnchor.scrollCalls[0]?.behavior, 'smooth');
    });
  });

  it('groups reply chains with indentation, renders anchor quotes, disables Copy MD when empty, and flashes targets (O25)', () => {
    withFakeCommentsDom({ reducedMotion: true }, ({ sidebar, list, controller, commentAnchor }) => {
      controller.open();
      const toolbar = sidebar.children[0];
      const copyButton = toolbar?.children.find((el) => el.classList.contains('comments-copy-md'));
      assert.ok(copyButton);
      assert.equal(copyButton.disabled, true);

      controller.setStructure({
        headingStyles: [],
        comments: [
          { id: '0', author: 'Alice', text: 'Line 1\nLine 2', anchorText: 'Quoted clause' },
          { id: '2', author: 'Carol', text: 'Second thread', resolved: true, anchorText: 'Another clause' },
          { id: '1', author: 'Bob', text: 'Reply to Alice', replyTo: '0', anchorText: 'Quoted clause' },
          { id: '3', author: 'Dan', text: 'Nested reply', replyTo: '1', anchorText: 'Quoted clause' },
        ],
        commentOrder: ['0', '2', '1', '3'],
        revisions: [],
      });

      assert.equal(copyButton.disabled, false);
      // Replies 1 and 3 are grouped directly beneath parent 0, before thread 2.
      assert.equal(list.children.length, 4);
      const cards = list.children;
      assert.equal(cards[0]?.classList.contains('comment-reply'), false);
      assert.equal(cards[1]?.classList.contains('comment-reply'), true);
      assert.equal(cards[1]?.dataset.replyDepth, '1');
      assert.equal(cards[1]?.styleProps.get('--comment-depth'), '1');
      assert.equal(cards[2]?.classList.contains('comment-reply'), true);
      assert.equal(cards[2]?.dataset.replyDepth, '2');
      assert.equal(cards[3]?.classList.contains('comment-resolved'), true);

      // Root comment shows anchorText quote; replies sharing the same anchorText do not duplicate it.
      assert.equal(cards[0]?.children.some((el) => el.classList.contains('comment-quote') && el.textContent === 'Quoted clause'), true);
      assert.equal(cards[1]?.children.some((el) => el.classList.contains('comment-quote')), false);

      // Clicking anchored card applies temporary target flash class.
      cards[0]?.dispatch('click');
      assert.equal(commentAnchor.classList.contains('showdocx-annotation-flash'), true);

      // Filtering to an empty category disables Copy MD.
      controller.setFilter('changes');
      assert.equal(copyButton.disabled, true);
    });
  });

  it('shows a reply whose parent the open/resolved filter hides as a thread start with its own context quote', () => {
    withFakeCommentsDom({ reducedMotion: true }, ({ list, controller }) => {
      controller.open();
      controller.setStructure({
        headingStyles: [],
        comments: [
          { id: '0', author: 'Alice', text: 'Open question', anchorText: 'Quoted clause' },
          { id: '1', author: 'Bob', text: 'Settled answer', replyTo: '0', resolved: true, anchorText: 'Quoted clause' },
        ],
        commentOrder: ['0', '1'],
        revisions: [],
      });

      // All: the reply sits under its parent and leaves the shared quote to it.
      let cards = list.children;
      assert.equal(cards[1]?.classList.contains('comment-reply'), true);
      assert.equal(cards[1]?.children.some((el) => el.classList.contains('comment-quote')), false);

      controller.setFilter('resolved');
      cards = list.children;
      assert.equal(cards.length, 1);
      assert.equal(cards[0]?.classList.contains('comment-reply'), false);
      assert.equal(cards[0]?.dataset.replyDepth, undefined);
      assert.equal(
        cards[0]?.children.some((el) => el.classList.contains('comment-quote') && el.textContent === 'Quoted clause'),
        true,
      );
    });
  });

  it('syncs Visual comment ranges via CSS Custom Highlight API when available and skips silently when absent (O25)', () => {
    const globals = globalThis as Record<string, unknown>;
    const saved = {
      CSS: globals.CSS,
      Highlight: globals.Highlight,
      Range: globals.Range,
      NodeFilter: globals.NodeFilter,
      document: globals.document,
    };

    try {
      // Absent API: must skip silently without throwing.
      delete globals.CSS;
      delete globals.Highlight;
      delete globals.Range;
      assert.equal(syncVisualCommentHighlights({} as HTMLElement).size, 0);
      clearVisualCommentHighlights();

      // Present API: builds ranges from comment boundary nodes and registers them.
      const registry = new Map<string, unknown>();
      class FakeHighlight {
        public readonly ranges: unknown[];
        public constructor(...ranges: unknown[]) {
          this.ranges = ranges;
        }
      }
      class FakeRange {
        public startNode: unknown;
        public endNode: unknown;
        public setStart(node: unknown): void { this.startNode = node; }
        public setEnd(node: unknown): void { this.endNode = node; }
      }
      const commentNodes = [
        { nodeValue: 'start of comment #10' },
        { nodeValue: 'end of comment #10' },
      ];
      globals.CSS = { highlights: registry };
      globals.Highlight = FakeHighlight;
      globals.Range = FakeRange;
      globals.NodeFilter = { SHOW_COMMENT: 128 };
      globals.document = {
        createTreeWalker: () => {
          let index = -1;
          return {
            get currentNode() { return commentNodes[index]; },
            nextNode: () => {
              index += 1;
              return index < commentNodes.length;
            },
          };
        },
      };

      const ranges = syncVisualCommentHighlights({} as HTMLElement);
      assert.equal(ranges.size, 1);
      assert.ok(registry.has(VISUAL_COMMENTS_HIGHLIGHT));
      assert.equal(registry.has(VISUAL_COMMENT_ACTIVE_HIGHLIGHT), false);
      const registered = registry.get(VISUAL_COMMENTS_HIGHLIGHT) as FakeHighlight;
      assert.equal(registered.ranges.length, 1);

      clearVisualCommentHighlights();
      assert.equal(registry.has(VISUAL_COMMENTS_HIGHLIGHT), false);
    } finally {
      globals.CSS = saved.CSS;
      globals.Highlight = saved.Highlight;
      globals.Range = saved.Range;
      globals.NodeFilter = saved.NodeFilter;
      globals.document = saved.document;
    }
  });
});

describe('Re-threading replies under the open and resolved filters', () => {
  const structure: DocumentStructure = {
    headingStyles: [],
    comments: [
      { id: 'a', author: 'Alice', text: 'Root, open', anchorText: 'Shared clause' },
      { id: 'b', author: 'Bob', text: 'Middle, resolved', replyTo: 'a', resolved: true, anchorText: 'Shared clause' },
      { id: 'c', author: 'Carol', text: 'Leaf, open', replyTo: 'b', anchorText: 'Shared clause' },
      { id: 'd', author: 'Dan', text: 'Leaf, resolved, no anchor of its own', replyTo: 'a', resolved: true },
    ],
    commentOrder: ['a', 'b', 'c', 'd'],
    revisions: [],
  };
  const entries = buildCommentEntries(makeContainer([]), structure);
  const view = (filter: 'all' | 'open' | 'resolved') => filterCommentEntries(entries, filter)
    .map((entry) => ({ id: entry.id, depth: entry.replyDepth, quote: entry.anchorText }));

  it('keeps the thread as built under All', () => {
    assert.deepEqual(view('all'), [
      { id: 'a', depth: 0, quote: 'Shared clause' },
      { id: 'b', depth: 1, quote: undefined },
      { id: 'c', depth: 2, quote: undefined },
      { id: 'd', depth: 1, quote: undefined },
    ]);
  });

  it('places a reply under its nearest listed ancestor when its parent is filtered out', () => {
    assert.deepEqual(view('open'), [
      { id: 'a', depth: 0, quote: 'Shared clause' },
      { id: 'c', depth: 1, quote: undefined },
    ]);
  });

  it('lets a reply with no listed ancestor stand alone with its own, or its thread\'s, context quote', () => {
    assert.deepEqual(view('resolved'), [
      { id: 'b', depth: 0, quote: 'Shared clause' },
      // d answers the hidden root; it has no anchor text and borrows the thread's.
      { id: 'd', depth: 0, quote: 'Shared clause' },
    ]);
  });
});
