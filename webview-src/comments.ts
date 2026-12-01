import {
  focusSafely,
  getButton,
  getElement,
  handleLinearListNavigation,
  preferredScrollBehavior,
  restoreFocus,
} from './dom';
import { VISUAL_CLASS } from './types';
import type { DocumentComment, DocumentStructure } from './types';

export const TEXT_BLOCK_SELECTOR = 'p, h1, h2, h3, h4, h5, h6, li, td, th, blockquote';

export type CommentFilter = 'all' | 'open' | 'resolved' | 'changes';

export interface CommentEntry {
  id?: string;
  author: string;
  text: string;
  type: 'comment' | 'insertion' | 'deletion';
  date?: string;
  resolved?: boolean;
  isReply?: boolean;
  replyDepth?: number;
  /** The quoted context shown on the card; left out where the parent shows the same. */
  anchorText?: string;
  /** The comment this one answers, when it is a reply. */
  replyTo?: string;
  /** The comment's own normalized anchor text, whether or not the card shows it. */
  ownAnchorText?: string;
  /**
   * Where clicking the card scrolls to: the rendered annotation in Visual mode,
   * or the block carrying its text in Text mode. Absent for a deletion in Text
   * mode, where mammoth drops deleted text from the view.
   */
  anchor?: HTMLElement;
}

export const VISUAL_COMMENTS_HIGHLIGHT = `${VISUAL_CLASS}-comments`;
export const VISUAL_COMMENT_ACTIVE_HIGHLIGHT = `${VISUAL_CLASS}-comment-active`;

const COMMENT_START_RE = /^start of comment #(.+)$/;
const COMMENT_END_RE = /^end of comment #(.+)$/;
const TARGET_FLASH_MS = 1800;

interface CommentRangeLike {
  setStart(node: Node, offset: number): void;
  setEnd(node: Node, offset: number): void;
}

interface HighlightRegistryLike {
  set(name: string, highlight: unknown): void;
  delete(name: string): boolean;
}

type HighlightCtor = new (...ranges: CommentRangeLike[]) => unknown;
type RangeCtor = new () => CommentRangeLike;

function getHighlightApi(): { highlights: HighlightRegistryLike; HighlightCtor: HighlightCtor; RangeCtor: RangeCtor } | undefined {
  const globals = globalThis as unknown as {
    CSS?: { highlights?: HighlightRegistryLike };
    Highlight?: HighlightCtor;
    Range?: RangeCtor;
  };
  if (
    !globals.CSS?.highlights
    || typeof globals.Highlight !== 'function'
    || typeof globals.Range !== 'function'
  ) {
    return undefined;
  }
  return {
    highlights: globals.CSS.highlights,
    HighlightCtor: globals.Highlight,
    RangeCtor: globals.Range,
  };
}

/**
 * Highlights Visual-mode comment text ranges using the CSS Custom Highlight API.
 * Silently skips when the API is unavailable.
 */
export function syncVisualCommentHighlights(container: HTMLElement): Map<string, CommentRangeLike> {
  const ranges = new Map<string, CommentRangeLike>();
  const api = getHighlightApi();
  if (!api) {
    return ranges;
  }

  api.highlights.delete(VISUAL_COMMENT_ACTIVE_HIGHLIGHT);

  if (
    typeof document === 'undefined'
    || typeof document.createTreeWalker !== 'function'
    || typeof NodeFilter === 'undefined'
  ) {
    api.highlights.delete(VISUAL_COMMENTS_HIGHLIGHT);
    return ranges;
  }

  const starts = new Map<string, Node>();
  const walker = document.createTreeWalker(container, NodeFilter.SHOW_COMMENT);
  while (walker.nextNode()) {
    const node = walker.currentNode;
    const text = (node.nodeValue ?? '').trim();
    const startMatch = COMMENT_START_RE.exec(text);
    if (startMatch?.[1]) {
      starts.set(startMatch[1], node);
      continue;
    }
    const endMatch = COMMENT_END_RE.exec(text);
    if (endMatch?.[1]) {
      const startNode = starts.get(endMatch[1]);
      if (startNode) {
        try {
          const range = new api.RangeCtor();
          range.setStart(startNode, 0);
          range.setEnd(node, 0);
          ranges.set(endMatch[1], range);
        } catch {
          // Malformed or inverted comment markers: skip this range cleanly.
        }
      }
    }
  }

  if (ranges.size > 0) {
    api.highlights.set(VISUAL_COMMENTS_HIGHLIGHT, new api.HighlightCtor(...ranges.values()));
  } else {
    api.highlights.delete(VISUAL_COMMENTS_HIGHLIGHT);
  }
  return ranges;
}

/** Clears Visual-mode comment highlights when the API is available. */
export function clearVisualCommentHighlights(): void {
  const api = getHighlightApi();
  if (!api) {
    return;
  }
  api.highlights.delete(VISUAL_COMMENTS_HIGHLIGHT);
  api.highlights.delete(VISUAL_COMMENT_ACTIVE_HIGHLIGHT);
}

const FILTER_OPTIONS: ReadonlyArray<{ readonly filter: CommentFilter; readonly label: string }> = [
  { filter: 'all', label: 'All' },
  { filter: 'open', label: 'Open' },
  { filter: 'resolved', label: 'Resolved' },
  { filter: 'changes', label: 'Changes' },
];

export class CommentsController {
  private readonly sidebar = getElement('comments-sidebar');
  private readonly list = getElement('comments-list');
  private readonly closeButton = getButton('comments-close');
  private readonly toggleButton = getButton('comments-toggle');
  private readonly countBadge = getElement('comment-count');

  private entries: CommentEntry[] = [];
  private structure: DocumentStructure | undefined;
  private activeContainerGetter: () => HTMLElement;
  private activeFilter: CommentFilter = 'all';
  private filterButtons: HTMLButtonElement[] = [];
  private copyMdButton: HTMLButtonElement | undefined;
  private previousFocus: HTMLElement | null = null;
  private visualCommentRanges = new Map<string, CommentRangeLike>();
  private activeFlashElement: HTMLElement | undefined;
  private activeFlashTimer: ReturnType<typeof setTimeout> | undefined;
  private copyConfirmTimer: ReturnType<typeof setTimeout> | undefined;

  public constructor(
    getActiveContainer: () => HTMLElement,
    private readonly onToggleCallback?: (isOpen: boolean) => void,
    private readonly onCopyMarkdown?: (markdown: string) => void,
  ) {
    this.activeContainerGetter = getActiveContainer;

    this.toggleButton.setAttribute?.('aria-controls', 'comments-sidebar');
    this.toggleButton.setAttribute?.('aria-expanded', 'false');
    this.toggleButton.removeAttribute?.('aria-pressed');

    this.closeButton.addEventListener('click', () => this.close(true));
    this.toggleButton.addEventListener('click', () => this.toggle());
    this.sidebar.addEventListener('keydown', (event) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        this.close(true);
      }
    });
    this.list.addEventListener('keydown', (event) => {
      const cards = [...this.list.querySelectorAll<HTMLElement>('button.comment-card.comment-anchored')];
      handleLinearListNavigation(event, cards);
    });

    if (typeof document !== 'undefined' && typeof this.sidebar.insertBefore === 'function') {
      const toolbar = document.createElement('div');
      toolbar.className = 'comments-toolbar';
      toolbar.setAttribute('role', 'group');
      toolbar.setAttribute('aria-label', 'Filter comments and changes');

      for (const option of FILTER_OPTIONS) {
        const button = document.createElement('button');
        button.type = 'button';
        const isActive = option.filter === this.activeFilter;
        button.className = `comments-filter-btn${isActive ? ' active' : ''}`;
        button.setAttribute('data-comment-filter', option.filter);
        button.setAttribute('aria-pressed', String(isActive));
        button.textContent = option.label;
        button.addEventListener('click', () => {
          this.setFilter(option.filter);
        });
        this.filterButtons.push(button);
        toolbar.appendChild(button);
      }

      const copyButton = document.createElement('button');
      copyButton.type = 'button';
      copyButton.className = 'comments-copy-md';
      copyButton.title = 'Copy comments and changes as Markdown';
      copyButton.setAttribute('aria-label', 'Copy comments and changes as Markdown');
      copyButton.textContent = 'Copy MD';
      copyButton.disabled = true;
      copyButton.addEventListener('click', () => {
        const filtered = filterCommentEntries(this.entries, this.activeFilter);
        const markdown = formatCommentsAsMarkdown(filtered);
        if (markdown !== '') {
          this.onCopyMarkdown?.(markdown);
          this.flashCopyButton(copyButton);
        }
      });
      this.copyMdButton = copyButton;
      toolbar.appendChild(copyButton);

      this.sidebar.insertBefore(toolbar, this.list);
    }
  }

  public get isOpen(): boolean {
    return !this.sidebar.classList.contains('hidden');
  }

  /** The comments and tracked changes the document records. */
  public setStructure(structure: DocumentStructure | undefined): void {
    this.structure = structure;
    this.refresh();
  }

  public open(): void {
    if (!this.isOpen && typeof document !== 'undefined') {
      const active = document.activeElement;
      this.previousFocus = active instanceof HTMLElement && !this.sidebar.contains?.(active)
        ? active
        : null;
    }
    this.sidebar.classList.remove('hidden');
    this.toggleButton.classList.add('active');
    this.toggleButton.setAttribute?.('aria-expanded', 'true');
    this.refresh();
    this.onToggleCallback?.(true);
    const activeFilterButton = this.filterButtons.find((btn) => btn.classList.contains('active'));
    focusSafely(activeFilterButton ?? this.closeButton);
  }

  public close(shouldRestoreFocus = false): void {
    const wasOpen = this.isOpen;
    const hadFocus = typeof document !== 'undefined'
      && typeof this.sidebar.contains === 'function'
      && this.sidebar.contains(document.activeElement);
    this.sidebar.classList.add('hidden');
    this.toggleButton.classList.remove('active');
    this.toggleButton.setAttribute?.('aria-expanded', 'false');
    const target = this.previousFocus ?? this.toggleButton;
    this.previousFocus = null;
    this.onToggleCallback?.(false);
    if (wasOpen && (shouldRestoreFocus || hadFocus)) {
      restoreFocus(target, typeof document !== 'undefined' ? document.getElementById('viewport') : null);
    }
  }

  public toggle(): void {
    if (this.isOpen) {
      this.close(true);
    } else {
      this.open();
    }
  }

  public setFilter(filter: CommentFilter): void {
    this.activeFilter = filter;
    for (const button of this.filterButtons) {
      const btnFilter = button.dataset?.commentFilter ?? button.getAttribute('data-comment-filter');
      const isActive = btnFilter === filter;
      button.classList.toggle('active', isActive);
      button.setAttribute('aria-pressed', String(isActive));
    }
    this.renderEntries();
  }

  public refresh(): void {
    const container = this.activeContainerGetter();
    this.visualCommentRanges = syncVisualCommentHighlights(container);

    if (!this.isOpen) {
      this.entries = [];
      const structure = this.structure;
      const count = (structure?.comments.length ?? 0) + (structure?.revisions.length ?? 0);
      this.updateBadge(count);
      if (this.copyMdButton) {
        this.copyMdButton.disabled = count === 0;
      }
      return;
    }

    this.entries = this.buildEntries(container);
    this.updateBadge(this.entries.length);
    this.renderEntries();
  }

  private renderEntries(): void {
    this.list.replaceChildren();

    const filtered = filterCommentEntries(this.entries, this.activeFilter);
    if (this.copyMdButton) {
      this.copyMdButton.disabled = filtered.length === 0;
    }

    if (this.entries.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'sidebar-empty';
      empty.textContent = 'No comments or tracked changes in this document.';
      this.list.appendChild(empty);
      return;
    }

    if (filtered.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'sidebar-empty';
      empty.textContent = 'No matching comments or changes.';
      this.list.appendChild(empty);
      return;
    }

    for (let index = 0; index < filtered.length; index += 1) {
      const entry = filtered[index];
      if (!entry) {
        continue;
      }

      const { anchor } = entry;
      const classes = [`comment-card`, `comment-${entry.type}`];
      if (anchor) {
        classes.push('comment-anchored');
      }
      const indent = entry.replyDepth ?? (entry.isReply ? 1 : 0);
      if (indent > 0) {
        classes.push('comment-reply');
      }
      if (entry.resolved) {
        classes.push('comment-resolved');
      }

      let card: HTMLElement;
      if (anchor) {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = classes.join(' ');
        button.title = 'Jump to annotation in document';
        button.addEventListener('click', () => {
          anchor.scrollIntoView({ behavior: preferredScrollBehavior(), block: 'center' });
          this.flashTarget(anchor, entry.id);
        });
        card = button;
      } else {
        card = document.createElement('div');
        card.className = classes.join(' ');
      }

      if (indent > 0) {
        const depth = Math.min(indent, 4);
        card.dataset.replyDepth = String(depth);
        card.style?.setProperty?.('--comment-depth', String(depth));
      }

      const header = document.createElement('span');
      header.className = 'comment-header';

      const authorSpan = document.createElement('span');
      authorSpan.className = 'comment-author';
      authorSpan.textContent = entry.author;

      const typeBadge = document.createElement('span');
      typeBadge.className = `comment-type-badge type-${entry.type}${entry.resolved ? ' type-resolved' : ''}`;
      typeBadge.textContent = describeType(entry);

      header.append(authorSpan, typeBadge);

      const when = formatCommentDate(entry.date);
      if (when) {
        const date = document.createElement('span');
        date.className = 'comment-date';
        date.textContent = when;
        header.append(date);
      }

      card.append(header);

      if (entry.anchorText) {
        const quote = document.createElement('span');
        quote.className = 'comment-quote';
        quote.textContent = entry.anchorText;
        card.append(quote);
      }

      const body = document.createElement('span');
      body.className = 'comment-body';
      body.textContent = entry.text;

      card.append(body);
      this.list.appendChild(card);
    }
  }

  private flashCopyButton(button: HTMLButtonElement): void {
    if (this.copyConfirmTimer !== undefined) {
      clearTimeout(this.copyConfirmTimer);
    }
    button.textContent = 'Copied';
    button.classList.add('copied');
    this.copyConfirmTimer = setTimeout(() => {
      this.copyConfirmTimer = undefined;
      button.textContent = 'Copy MD';
      button.classList.remove('copied');
    }, 1500);
  }

  private flashTarget(anchor: HTMLElement, commentId?: string): void {
    if (this.activeFlashTimer !== undefined) {
      clearTimeout(this.activeFlashTimer);
      this.activeFlashTimer = undefined;
    }
    this.activeFlashElement?.classList?.remove?.('showdocx-annotation-flash');
    this.activeFlashElement = anchor;
    anchor.classList?.add?.('showdocx-annotation-flash');

    const api = getHighlightApi();
    const activeRange = commentId !== undefined ? this.visualCommentRanges.get(commentId) : undefined;
    if (api) {
      if (activeRange) {
        api.highlights.set(VISUAL_COMMENT_ACTIVE_HIGHLIGHT, new api.HighlightCtor(activeRange));
      } else {
        api.highlights.delete(VISUAL_COMMENT_ACTIVE_HIGHLIGHT);
      }
    }

    this.activeFlashTimer = setTimeout(() => {
      this.activeFlashTimer = undefined;
      anchor.classList?.remove?.('showdocx-annotation-flash');
      if (this.activeFlashElement === anchor) {
        this.activeFlashElement = undefined;
      }
      getHighlightApi()?.highlights.delete(VISUAL_COMMENT_ACTIVE_HIGHLIGHT);
    }, TARGET_FLASH_MS);
  }

  private updateBadge(count: number): void {
    this.countBadge.textContent = String(count);
    this.countBadge.classList.toggle('hidden', count === 0);
    const label = count > 0
      ? `Toggle comments and changes (${count})`
      : 'Toggle comments and changes';
    this.toggleButton.setAttribute?.('aria-label', label);
  }

  /**
   * The annotations the document records, in reading order: its comments where
   * the body anchors them, then its tracked changes.
   *
   * These come from the document's own parts rather than from the rendered
   * page, which is why the panel is no longer empty in Text mode — where
   * mammoth drops deletions entirely and renders no comments at all.
   */
  private buildEntries(container: HTMLElement): CommentEntry[] {
    return buildCommentEntries(container, this.structure);
  }
}

/**
 * Filters sidebar comment and revision entries by category. The open and
 * resolved filters can keep a reply while dropping the comment it answers; such
 * a reply is placed under its nearest ancestor still listed, or stands on its
 * own with its own context quote when none is.
 */
export function filterCommentEntries(
  entries: readonly CommentEntry[],
  filter: CommentFilter,
): CommentEntry[] {
  switch (filter) {
    case 'open':
      return rethreadVisibleComments(entries, (entry) => entry.type === 'comment' && !entry.resolved);
    case 'resolved':
      return rethreadVisibleComments(entries, (entry) => entry.type === 'comment' && Boolean(entry.resolved));
    case 'changes':
      return entries.filter((entry) => entry.type === 'insertion' || entry.type === 'deletion');
    case 'all':
    default:
      return [...entries];
  }
}

/**
 * The entries `keep` accepts, with each reply's depth and context quote worked
 * out again against the comments that are still listed. Entries come in thread
 * order, so an ancestor that is listed has already been seen; a thread that
 * loops back on itself therefore cannot send the walk round forever.
 */
function rethreadVisibleComments(
  entries: readonly CommentEntry[],
  keep: (entry: CommentEntry) => boolean,
): CommentEntry[] {
  const byId = new Map<string, CommentEntry>();
  for (const entry of entries) {
    if (entry.type === 'comment' && entry.id !== undefined && !byId.has(entry.id)) {
      byId.set(entry.id, entry);
    }
  }
  const shown = new Map<string, { readonly depth: number; readonly context: string }>();
  const result: CommentEntry[] = [];

  for (const entry of entries) {
    if (!keep(entry)) {
      continue;
    }
    if (entry.type !== 'comment' || entry.replyTo === undefined) {
      if (entry.id !== undefined && entry.type === 'comment') {
        shown.set(entry.id, { depth: entry.replyDepth ?? 0, context: entry.ownAnchorText ?? '' });
      }
      result.push(entry);
      continue;
    }

    // Walk up to the nearest listed ancestor, remembering the first context
    // quote along the way for a reply that has to stand on its own.
    const own = entry.ownAnchorText ?? '';
    let inherited = own;
    let listedAncestor: { readonly depth: number; readonly context: string } | undefined;
    const visited = new Set<string>(entry.id === undefined ? [] : [entry.id]);
    let parentId: string | undefined = entry.replyTo;
    while (parentId !== undefined && !visited.has(parentId)) {
      visited.add(parentId);
      listedAncestor = shown.get(parentId);
      if (listedAncestor) {
        break;
      }
      const parent = byId.get(parentId);
      if (!parent) {
        break;
      }
      if (inherited === '') {
        inherited = parent.ownAnchorText ?? '';
      }
      parentId = parent.replyTo;
    }

    const depth = listedAncestor ? listedAncestor.depth + 1 : 0;
    const context = listedAncestor ? own : inherited;
    const anchorText = context !== '' && (!listedAncestor || context !== listedAncestor.context)
      ? context
      : undefined;
    if (entry.id !== undefined) {
      shown.set(entry.id, { depth, context });
    }
    result.push({ ...entry, replyDepth: depth, anchorText });
  }
  return result;
}

/** Formats comment and revision entries as a Markdown summary report. */
export function formatCommentsAsMarkdown(entries: readonly CommentEntry[]): string {
  if (entries.length === 0) {
    return '';
  }
  const lines = entries.map((entry) => {
    const label = describeType(entry);
    const when = formatCommentDate(entry.date);
    const datePart = when ? ` (${when})` : '';
    const body = normalizeBlockText(entry.text);
    return `- **[${label}]** **${entry.author}**${datePart}: ${body}`;
  });
  return `# Comments and Tracked Changes\n\n${lines.join('\n')}\n`;
}

/**
 * Builds the sidebar entries for `structure` and attaches each one to its
 * rendered anchor in `container` (Visual mode attribute match first, then
 * Text mode block fallback for comments and tracked insertions).
 */
export function buildCommentEntries(
  container: HTMLElement,
  structure: DocumentStructure | undefined,
): CommentEntry[] {
  if (!structure) {
    return [];
  }

  const byId = new Map(structure.comments.map((comment) => [comment.id, comment]));
  const orderSet = new Set(structure.commentOrder);
  const ordered = [
    ...structure.commentOrder.map((id) => byId.get(id)).filter(isComment),
    ...structure.comments.filter((comment) => !orderSet.has(comment.id)),
  ];

  // The renderer writes ids onto anchors; indexing them once avoids one full
  // DOM walk for every card and keeps a card attached to its own annotation.
  const commentAnchors = new Map<string, HTMLElement>();
  for (const element of container.querySelectorAll<HTMLElement>(`.${VISUAL_CLASS}-comment-ref[data-comment-id]`)) {
    const id = element.dataset.commentId;
    if (id && !commentAnchors.has(id)) {
      commentAnchors.set(id, element);
    }
  }
  const revisionAnchors = new Map<string, HTMLElement>();
  for (const element of container.querySelectorAll<HTMLElement>('ins[data-revision-id], del[data-revision-id]')) {
    const id = element.dataset.revisionId;
    if (id && !revisionAnchors.has(id)) {
      revisionAnchors.set(id, element);
    }
  }

  let matchCommentBlock: ((anchorText: string | undefined) => HTMLElement | undefined) | undefined;
  let matchRevisionBlock: ((anchorText: string | undefined) => HTMLElement | undefined) | undefined;
  const resolvedCommentAnchors = new Map<string, HTMLElement | undefined>();

  /**
   * A reply sits where the comment it answers does. The thread is walked up in
   * a loop rather than by recursion, because the document decides how long a
   * thread is; then, from the top down, each comment the thread left without
   * an anchor looks for its own text.
   */
  const resolveCommentAnchor = (comment: DocumentComment): HTMLElement | undefined => {
    const thread: DocumentComment[] = [];
    const inThread = new Set<string>();
    let anchor: HTMLElement | undefined;
    let current: DocumentComment | undefined = comment;
    while (current) {
      if (resolvedCommentAnchors.has(current.id)) {
        anchor = resolvedCommentAnchors.get(current.id);
        break;
      }
      if (inThread.has(current.id)) {
        // A thread that answers itself: the comment closing the loop has no
        // parent to sit with and looks for its own text.
        break;
      }
      inThread.add(current.id);
      const visualAnchor = commentAnchors.get(current.id);
      if (visualAnchor) {
        resolvedCommentAnchors.set(current.id, visualAnchor);
        anchor = visualAnchor;
        break;
      }
      thread.push(current);
      const parent: DocumentComment | undefined = current.replyTo === undefined
        ? undefined
        : byId.get(current.replyTo);
      current = parent && (current.anchorText === undefined || current.anchorText === parent.anchorText)
        ? parent
        : undefined;
    }
    for (let index = thread.length - 1; index >= 0; index -= 1) {
      const link = thread[index];
      if (!link) {
        continue;
      }
      anchor ??= (matchCommentBlock ??= createTextAnchorMatcher(container))(link.anchorText);
      resolvedCommentAnchors.set(link.id, anchor);
    }
    return anchor;
  };

  const threaded = groupCommentsInThreads(ordered, byId);

  const entries: CommentEntry[] = threaded.map(({ comment, depth }) => {
    const parent = comment.replyTo !== undefined ? byId.get(comment.replyTo) : undefined;
    const normalizedAnchor = normalizeBlockText(comment.anchorText ?? '');
    const parentAnchor = parent ? normalizeBlockText(parent.anchorText ?? '') : '';
    const displayAnchorText = normalizedAnchor !== '' && (depth === 0 || normalizedAnchor !== parentAnchor)
      ? normalizedAnchor
      : undefined;
    return {
      id: comment.id,
      author: comment.author,
      text: comment.text,
      type: 'comment' as const,
      date: comment.date,
      resolved: comment.resolved,
      isReply: comment.replyTo !== undefined,
      replyDepth: depth,
      anchorText: displayAnchorText,
      ...(parent ? { replyTo: parent.id } : {}),
      ownAnchorText: normalizedAnchor,
      anchor: resolveCommentAnchor(comment),
    };
  });

  for (const revision of structure.revisions) {
    const visualAnchor = revision.id === undefined ? undefined : revisionAnchors.get(revision.id);
    const anchor = visualAnchor ?? (
      revision.type === 'insertion'
        ? (matchRevisionBlock ??= createTextAnchorMatcher(container))(revision.text)
        : undefined
    );
    entries.push({
      author: revision.author,
      text: revision.text,
      type: revision.type,
      date: revision.date,
      anchor,
    });
  }
  return entries;
}

interface TextBlock {
  readonly element: HTMLElement;
  readonly text: string;
}

/**
 * How many blocks one matcher compares an anchor with, over all its lookups.
 * An anchor that matches nothing is compared with every block, so a document
 * of ten thousand such comments and a hundred thousand paragraphs would stall
 * the panel; past this, the remaining cards are listed without a jump target.
 */
export const MAX_ANCHOR_BLOCK_VISITS = 5_000_000;

/**
 * Resolves anchored phrases to leaf-ish content blocks inside `container` in
 * reading order, so repeated phrases attach to successive blocks when present.
 */
export function createTextAnchorMatcher(
  container: HTMLElement,
  maxBlockVisits = MAX_ANCHOR_BLOCK_VISITS,
): (anchorText: string | undefined) => HTMLElement | undefined {
  const blocks: TextBlock[] = [];
  for (const element of container.querySelectorAll<HTMLElement>(TEXT_BLOCK_SELECTOR)) {
    if (element.closest?.('.hidden') || element.classList?.contains('hidden')) {
      continue;
    }
    const text = ownBlockText(element);
    if (text !== '') {
      blocks.push({ element, text });
    }
  }

  let cursorBlock = 0;
  let cursorOffset = 0;
  let visitsLeft = maxBlockVisits;

  return (anchorText: string | undefined): HTMLElement | undefined => {
    const target = normalizeBlockText(anchorText ?? '');
    if (target === '' || blocks.length === 0 || visitsLeft <= 0) {
      return undefined;
    }
    const firstLine = (anchorText ?? '')
      .split(/\r?\n/)
      .map(normalizeBlockText)
      .find((line) => line !== '');
    const needles = firstLine !== undefined && firstLine !== target
      ? [target, firstLine]
      : [target];

    const searchContains = (startBlock: number, endBlock: number, initialOffset: number): HTMLElement | undefined => {
      for (let index = startBlock; index < endBlock && visitsLeft > 0; index += 1, visitsLeft -= 1) {
        const block = blocks[index];
        if (!block) {
          continue;
        }
        const offset = index === startBlock ? initialOffset : 0;
        for (const needle of needles) {
          const pos = block.text.indexOf(needle, offset);
          if (pos >= 0) {
            cursorBlock = index;
            cursorOffset = pos + needle.length;
            return block.element;
          }
        }
      }
      return undefined;
    };

    const forwardHit = searchContains(cursorBlock, blocks.length, cursorOffset);
    if (forwardHit) {
      return forwardHit;
    }
    if (cursorBlock > 0 || cursorOffset > 0) {
      const wrapEnd = Math.min(blocks.length, cursorBlock + 1);
      const wrappedHit = searchContains(0, wrapEnd, 0);
      if (wrappedHit) {
        return wrappedHit;
      }
    }

    const spanStart = cursorOffset > 0 ? cursorBlock + 1 : cursorBlock;
    for (let index = spanStart; index < blocks.length && visitsLeft > 0; index += 1, visitsLeft -= 1) {
      const block = blocks[index];
      if (block && target.includes(block.text)) {
        cursorBlock = index;
        cursorOffset = block.text.length;
        return block.element;
      }
    }
    for (let index = 0; index < Math.min(blocks.length, spanStart) && visitsLeft > 0; index += 1, visitsLeft -= 1) {
      const block = blocks[index];
      if (block && target.includes(block.text)) {
        cursorBlock = index;
        cursorOffset = block.text.length;
        return block.element;
      }
    }
    return undefined;
  };
}

/** Finds the first leaf-ish content block in `container` matching `anchorText`. */
export function findTextAnchor(
  container: HTMLElement,
  anchorText: string | undefined,
): HTMLElement | undefined {
  return createTextAnchorMatcher(container)(anchorText);
}

function ownBlockText(element: HTMLElement): string {
  if (!element.querySelector?.(TEXT_BLOCK_SELECTOR)) {
    return normalizeBlockText(element.textContent ?? '');
  }
  return normalizeBlockText(collectOwnText(element, element));
}

function collectOwnText(node: Node, root: Element): string {
  if (node.nodeType === 3) {
    return node.textContent ?? '';
  }
  if (
    node !== root
    && node.nodeType === 1
    && typeof (node as Element).matches === 'function'
    && (node as Element).matches(TEXT_BLOCK_SELECTOR)
  ) {
    return '';
  }
  let text = '';
  for (const child of node.childNodes ?? []) {
    text += collectOwnText(child, root);
  }
  return text;
}

function normalizeBlockText(value: string): string {
  return value.replaceAll(/\s+/g, ' ').trim();
}

function describeType(entry: CommentEntry): string {
  if (entry.type === 'insertion') {
    return 'Added';
  }
  if (entry.type === 'deletion') {
    return 'Deleted';
  }
  if (entry.resolved) {
    return 'Resolved';
  }
  return entry.isReply ? 'Reply' : 'Comment';
}

function isComment(value: DocumentComment | undefined): value is DocumentComment {
  return value !== undefined;
}

/**
 * Groups reply chains directly beneath their parent comment in reading order
 * using an explicit stack so arbitrarily deep or cyclic reply chains never
 * overflow the call stack.
 */
function groupCommentsInThreads(
  ordered: readonly DocumentComment[],
  byId: ReadonlyMap<string, DocumentComment>,
): Array<{ comment: DocumentComment; depth: number }> {
  const childrenByParent = new Map<string, DocumentComment[]>();
  const roots: DocumentComment[] = [];

  for (const comment of ordered) {
    const parentId = comment.replyTo;
    if (parentId !== undefined && parentId !== comment.id && byId.has(parentId)) {
      let bucket = childrenByParent.get(parentId);
      if (!bucket) {
        bucket = [];
        childrenByParent.set(parentId, bucket);
      }
      bucket.push(comment);
    } else {
      roots.push(comment);
    }
  }

  const result: Array<{ comment: DocumentComment; depth: number }> = [];
  const visited = new Set<string>();

  const walkFrom = (seed: DocumentComment): void => {
    const stack: Array<{ comment: DocumentComment; depth: number }> = [{ comment: seed, depth: 0 }];
    while (stack.length > 0) {
      const current = stack.pop()!;
      if (visited.has(current.comment.id)) {
        continue;
      }
      visited.add(current.comment.id);
      result.push(current);
      const children = childrenByParent.get(current.comment.id);
      if (children) {
        for (let i = children.length - 1; i >= 0; i -= 1) {
          const child = children[i];
          if (child && !visited.has(child.id)) {
            stack.push({ comment: child, depth: current.depth + 1 });
          }
        }
      }
    }
  };

  for (const root of roots) {
    walkFrom(root);
  }
  // Cycles (e.g. A replies to B and B replies to A) have no root above; visit
  // any remaining comments starting from the earliest one in reading order.
  for (const comment of ordered) {
    if (!visited.has(comment.id)) {
      walkFrom(comment);
    }
  }

  return result;
}

/** A date as the reader's machine writes it; anything unparseable is left out. */
export function formatCommentDate(value: string | undefined): string | undefined {
  if (!value) {
    return undefined;
  }
  const parsed = new Date(value);
  return Number.isNaN(parsed.getTime())
    ? undefined
    : parsed.toLocaleDateString(undefined, { year: 'numeric', month: 'short', day: 'numeric' });
}
