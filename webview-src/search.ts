import { findFolded, foldForSearch, originalOffset } from '../shared/searchFold';
import type { FoldedMatch } from '../shared/searchFold';
import {
  getButton,
  getElement,
  getInput,
  preferredScrollBehavior,
  restoreFocus,
} from './dom';

/** A single match: one mark per text node the match spans. */
type MatchGroup = HTMLElement[];

/** Long enough to skip the intermediate states of fast typing, short enough to feel live. */
const SEARCH_DEBOUNCE_MS = 150;

/**
 * Upper bound on marks created per search. A single common letter matches nearly
 * every paragraph of a long document; without a cap that is thousands of DOM
 * nodes built synchronously on each keystroke.
 */
const MAX_MATCHES = 2000;

/**
 * Maximum matched text slices wrapped synchronously per animation frame so
 * large documents do not freeze the main thread when highlighting hundreds of
 * matches. The active target match is always wrapped on frame zero.
 */
export const HIGHLIGHT_CHUNK_SIZE = 200;

/** Letters, combining marks, digits and the underscore continue a word. */
const WORD_CHAR_RE = /^[\p{L}\p{M}\p{N}_]$/u;
/**
 * Characters that never stand on their own but attach to the one before them:
 * combining marks and format characters such as the zero-width joiner and
 * non-joiner, the soft hyphen or a bidi mark (UAX #29, WB4). The zero-width
 * space is a format character too, but it is a word separator, so it is left out.
 */
const ATTACHED_CHAR_RE = /^(?!\u200B)[\p{M}\p{Cf}]$/u;

export interface SearchMatchOptions {
  readonly matchCase?: boolean;
  readonly wholeWord?: boolean;
}

export interface SearchOpenOptions {
  /** Zero-based occurrence index to reveal within the document. */
  readonly targetIndex?: number;
  /**
   * Hold the reveal without scanning an unrendered container; the next
   * `refresh()` after rendering consumes it once.
   */
  readonly defer?: boolean;
}

export interface SearchRefreshOptions {
  /**
   * Whether re-applying an already-active search (without a pending reveal)
   * should scroll the viewport to the current match. Defaults to `true` for
   * direct callers; mode switches pass `false` so proportional scroll
   * restoration is not clobbered.
   */
  readonly scrollToMatch?: boolean;
}

interface PendingReveal {
  readonly query: string;
  readonly targetIndex?: number;
}

interface SliceSegment {
  readonly group: number;
  readonly from: number;
  readonly to: number;
}

interface SliceMarkTask {
  readonly slice: TextSlice;
  readonly segments: SliceSegment[];
  done: boolean;
}

export class SearchController {
  private readonly bar = getElement('search-bar');
  private readonly input = getInput('search-input');
  private readonly countLabel = getElement('search-count');
  private readonly prevButton = getButton('search-prev');
  private readonly nextButton = getButton('search-next');
  private readonly closeButton = getButton('search-close');
  private readonly clearButton = optionalElement('search-clear');
  private readonly caseButton = optionalElement('search-case');
  private readonly wholeWordButton = optionalElement('search-whole-word');
  private readonly toggleButton = optionalElement('search-toggle');

  private matches: MatchGroup[] = [];
  private tasksByGroup: SliceMarkTask[][] = [];
  private pendingHighlightTasks: SliceMarkTask[] = [];
  private pendingHighlightCursor = 0;
  private highlightFrame: number | undefined;
  private highlightGeneration = 0;
  private truncated = false;
  private currentIndex = -1;
  private highlightedIndex = -1;
  private currentQuery = '';
  private matchCase = false;
  private wholeWord = false;
  private pendingSearch: number | undefined;
  private pendingReveal: PendingReveal | undefined;
  private activeContainerGetter: () => HTMLElement;
  private previousFocus: HTMLElement | null = null;

  public constructor(getActiveContainer: () => HTMLElement) {
    this.activeContainerGetter = getActiveContainer;

    this.countLabel.setAttribute?.('role', 'status');
    this.countLabel.setAttribute?.('aria-live', 'polite');
    this.countLabel.setAttribute?.('aria-atomic', 'true');
    this.toggleButton?.setAttribute?.('aria-controls', 'search-bar');
    this.toggleButton?.setAttribute?.('aria-expanded', 'false');
    this.syncOptionButtons();
    this.syncClearButton();

    this.input.addEventListener('input', () => {
      this.syncClearButton();
      this.scheduleSearch(this.input.value);
    });

    this.input.addEventListener('keydown', (event) => {
      if (event.key === 'Enter') {
        event.preventDefault();
        if (event.shiftKey) {
          this.prev();
        } else {
          this.next();
        }
      }
    });

    this.bar.addEventListener('keydown', (event) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        this.close(true);
      } else if (event.key === 'F3' && !event.altKey && !event.ctrlKey && !event.metaKey) {
        event.preventDefault();
        event.stopPropagation();
        if (event.shiftKey) {
          this.prev();
        } else {
          this.next();
        }
      }
    });

    this.prevButton.addEventListener('click', () => this.prev());
    this.nextButton.addEventListener('click', () => this.next());
    this.closeButton.addEventListener('click', () => this.close(true));
    this.clearButton?.addEventListener('click', () => this.clear());
    this.caseButton?.addEventListener('click', () => this.toggleMatchCase());
    this.wholeWordButton?.addEventListener('click', () => this.toggleWholeWord());
  }

  public get isOpen(): boolean {
    return !this.bar.classList.contains('hidden');
  }

  public get hasPendingReveal(): boolean {
    return this.pendingReveal !== undefined;
  }

  public get isMatchCase(): boolean {
    return this.matchCase;
  }

  public get isWholeWord(): boolean {
    return this.wholeWord;
  }

  public toggleMatchCase(): void {
    this.matchCase = !this.matchCase;
    this.syncOptionButtons();
    this.applyOptionChange();
  }

  public toggleWholeWord(): void {
    this.wholeWord = !this.wholeWord;
    this.syncOptionButtons();
    this.applyOptionChange();
  }

  public clear(): void {
    this.input.value = '';
    this.syncClearButton();
    this.executeSearch('');
    this.input.focus();
  }

  /**
   * Opens the search bar, optionally on a query chosen elsewhere — the
   * workspace search hands over the term it found the document by and the
   * occurrence index to reveal.
   */
  public open(query?: string, options?: SearchOpenOptions): void {
    if (!this.isOpen && typeof document !== 'undefined') {
      const active = document.activeElement;
      const inBar = typeof this.bar.contains === 'function' && this.bar.contains(active);
      this.previousFocus = active instanceof HTMLElement && !inBar ? active : null;
    }
    this.bar.classList.remove('hidden');
    this.toggleButton?.classList?.add('active');
    this.toggleButton?.setAttribute?.('aria-expanded', 'true');
    if (query !== undefined && query !== '') {
      this.input.value = query;
    }
    this.syncClearButton();
    this.input.focus();
    this.input.select();

    const trimmed = this.input.value.trim();
    if (!trimmed) {
      this.pendingReveal = undefined;
      return;
    }

    const targetIndex = normalizeTargetIndex(options?.targetIndex);
    if (options?.defer) {
      // The document is not rendered yet: record one pending reveal instead of
      // scanning an empty container, so the render completion applies it once.
      this.cancelPendingSearch();
      this.currentQuery = trimmed;
      this.pendingReveal = { query: trimmed, targetIndex };
      return;
    }

    this.pendingReveal = undefined;
    this.executeSearch(this.input.value, targetIndex);
  }

  public close(shouldRestoreFocus = false): void {
    const wasOpen = this.isOpen;
    const hadFocus = typeof document !== 'undefined'
      && typeof this.bar.contains === 'function'
      && this.bar.contains(document.activeElement);
    this.cancelPendingSearch();
    this.pendingReveal = undefined;
    this.bar.classList.add('hidden');
    this.toggleButton?.classList?.remove('active');
    this.toggleButton?.setAttribute?.('aria-expanded', 'false');
    this.clearHighlights();
    this.matches = [];
    this.tasksByGroup = [];
    this.truncated = false;
    this.currentIndex = -1;
    this.highlightedIndex = -1;
    this.currentQuery = '';
    this.updateCountLabel(0, 0, false, '');
    const target = this.previousFocus;
    this.previousFocus = null;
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

  /**
   * Re-applies the active search or consumes a deferred reveal once the active
   * container has rendered. Returns true when a match was highlighted and
   * scrolled into view, so the caller can skip restoring an older scroll offset.
   */
  public refresh(options?: SearchRefreshOptions): boolean {
    if (this.pendingReveal) {
      const reveal = this.pendingReveal;
      this.pendingReveal = undefined;
      if (!this.isOpen) {
        return false;
      }
      return this.executeSearch(reveal.query, reveal.targetIndex, true);
    }
    if (this.isOpen && this.currentQuery) {
      const preservedIndex = this.currentIndex >= 0 ? this.currentIndex : undefined;
      const shouldScroll = options?.scrollToMatch ?? true;
      const matched = this.executeSearch(this.currentQuery, preservedIndex, shouldScroll);
      return shouldScroll && matched;
    }
    return false;
  }

  public next(): void {
    if (this.flushPendingSearch()) {
      return;
    }
    if (this.matches.length === 0) {
      return;
    }
    this.currentIndex = (this.currentIndex + 1) % this.matches.length;
    this.highlightCurrent(true);
  }

  public prev(): void {
    if (this.flushPendingSearch()) {
      return;
    }
    if (this.matches.length === 0) {
      return;
    }
    this.currentIndex = (this.currentIndex - 1 + this.matches.length) % this.matches.length;
    this.highlightCurrent(true);
  }

  public executeSearch(rawQuery: string, targetIndex?: number, scrollToMatch = true): boolean {
    this.cancelPendingSearch();
    const reveal = this.pendingReveal;
    this.pendingReveal = undefined;
    this.clearHighlights();
    const query = rawQuery.trim();
    this.currentQuery = query;
    this.syncClearButton();

    const slices = query ? collectVisibleText(this.activeContainerGetter()) : [];
    if (!query || (reveal && slices.length === 0)) {
      if (query && reveal) {
        // Nothing is rendered yet: scanning now would find nothing and lose the
        // occurrence the workspace search asked for, so the render completion
        // still applies it.
        this.pendingReveal = reveal.query === query ? reveal : { query };
      }
      this.matches = [];
      this.tasksByGroup = [];
      this.truncated = false;
      this.currentIndex = -1;
      this.highlightedIndex = -1;
      this.updateCountLabel(0, 0, false, '');
      return false;
    }

    this.truncated = false;
    this.highlightedIndex = -1;
    const prepared = this.prepareMatches(slices, query, targetIndex);
    this.matches = prepared.groups;
    this.tasksByGroup = prepared.tasksByGroup;
    this.currentIndex = prepared.selectedIndex;
    this.highlightCurrent(scrollToMatch);
    return this.currentIndex >= 0;
  }

  /**
   * Searching a rendered document means searching what the reader sees, not the
   * DOM's text nodes one at a time. Word starts a new run at every formatting,
   * language or revision change, so a phrase the reader sees as continuous is
   * routinely spread across several text nodes.
   *
   * The container's visible text is flattened into one string and matched there,
   * then each match is mapped back to the nodes it covers — one mark per node, so
   * no element is ever split and clearHighlights can undo the whole thing by
   * replacing each mark with its own text. On large documents with many matched
   * slices, the target match and the first chunk wrap synchronously while the
   * remaining slices wrap in rAF chunks so the UI stays responsive.
   */
  private prepareMatches(
    slices: readonly TextSlice[],
    query: string,
    targetIndex?: number,
  ): { groups: MatchGroup[]; tasksByGroup: SliceMarkTask[][]; selectedIndex: number } {
    if (slices.length === 0) {
      return { groups: [], tasksByGroup: [], selectedIndex: -1 };
    }

    // Folded rather than lowercased, and mapped back: lowercasing changes the
    // length of some letters (Turkish İ), which used to move every later match.
    let combinedText = '';
    for (const slice of slices) {
      combinedText += '\n'.repeat(slice.start - combinedText.length) + slice.text;
    }

    const found = findSearchMatches(combinedText, query, MAX_MATCHES, {
      matchCase: this.matchCase,
      wholeWord: this.wholeWord,
    });
    this.truncated = found.truncated;
    const ranges = found.matches;
    if (ranges.length === 0) {
      return { groups: [], tasksByGroup: [], selectedIndex: -1 };
    }

    // Slices and matches are both in document order, so one pass over each
    // finds every overlap: a match that ends inside a slice is done with, and
    // the next slice starts from the first match not yet finished.
    const groups: MatchGroup[] = ranges.map(() => []);
    const tasksByGroup: SliceMarkTask[][] = ranges.map(() => []);
    const tasks: SliceMarkTask[] = [];
    let first = 0;

    for (const slice of slices) {
      const sliceEnd = slice.start + slice.text.length;
      const segments: SliceSegment[] = [];

      while (first < ranges.length && (ranges[first]?.end ?? 0) <= slice.start) {
        first += 1;
      }
      for (let index = first; index < ranges.length; index += 1) {
        const range = ranges[index];
        if (!range || range.start >= sliceEnd) {
          break;
        }
        segments.push({
          group: index,
          from: Math.max(range.start, slice.start) - slice.start,
          to: Math.min(range.end, sliceEnd) - slice.start,
        });
      }

      if (segments.length > 0) {
        const task: SliceMarkTask = { slice, segments, done: false };
        tasks.push(task);
        for (const segment of segments) {
          tasksByGroup[segment.group]?.push(task);
        }
      }
    }

    const selectedIndex = selectMatchIndex(ranges.length, targetIndex);
    // Always wrap the selected target match synchronously so the initial scroll
    // and current highlight never wait on background chunks.
    if (selectedIndex >= 0) {
      for (const task of tasksByGroup[selectedIndex] ?? []) {
        applySliceTask(task, groups);
      }
    }

    const canChunk = tasks.length > HIGHLIGHT_CHUNK_SIZE
      && typeof window !== 'undefined'
      && typeof window.requestAnimationFrame === 'function';

    if (!canChunk) {
      for (const task of tasks) {
        applySliceTask(task, groups);
      }
      return { groups, tasksByGroup, selectedIndex };
    }

    let wrapped = 0;
    let cursor = 0;
    while (cursor < tasks.length && wrapped < HIGHLIGHT_CHUNK_SIZE) {
      const task = tasks[cursor]!;
      cursor += 1;
      if (!task.done) {
        applySliceTask(task, groups);
        wrapped += 1;
      }
    }

    if (cursor < tasks.length) {
      this.pendingHighlightTasks = tasks;
      this.pendingHighlightCursor = cursor;
      this.scheduleNextHighlightChunk(this.highlightGeneration, groups);
    }

    return { groups, tasksByGroup, selectedIndex };
  }

  private scheduleNextHighlightChunk(generation: number, groups: MatchGroup[]): void {
    if (typeof window === 'undefined' || typeof window.requestAnimationFrame !== 'function') {
      return;
    }
    this.highlightFrame = window.requestAnimationFrame(() => {
      this.highlightFrame = undefined;
      if (generation !== this.highlightGeneration) {
        return;
      }
      let wrapped = 0;
      while (
        this.pendingHighlightCursor < this.pendingHighlightTasks.length
        && wrapped < HIGHLIGHT_CHUNK_SIZE
      ) {
        const task = this.pendingHighlightTasks[this.pendingHighlightCursor]!;
        this.pendingHighlightCursor += 1;
        if (!task.done) {
          applySliceTask(task, groups);
          wrapped += 1;
        }
      }
      if (this.pendingHighlightCursor < this.pendingHighlightTasks.length) {
        this.scheduleNextHighlightChunk(generation, groups);
      } else {
        this.pendingHighlightTasks = [];
        this.pendingHighlightCursor = 0;
      }
    });
  }

  private cancelPendingHighlights(): void {
    this.highlightGeneration += 1;
    if (this.highlightFrame !== undefined) {
      window.cancelAnimationFrame?.(this.highlightFrame);
      this.highlightFrame = undefined;
    }
    this.pendingHighlightTasks = [];
    this.pendingHighlightCursor = 0;
  }

  private ensureMatchHighlighted(index: number): void {
    const tasks = this.tasksByGroup[index];
    if (!tasks || tasks.length === 0) {
      return;
    }
    for (const task of tasks) {
      if (!task.done) {
        applySliceTask(task, this.matches);
      }
    }
  }

  /**
   * Re-runs the active query under the new Match Case / Whole Word options. A
   * reveal still waiting for the document to render only takes the options
   * with it: the render completion runs it once, on the occurrence it named.
   */
  private applyOptionChange(): void {
    const query = this.input.value.trim();
    if (query === '') {
      return;
    }
    const reveal = this.pendingReveal;
    if (reveal) {
      this.cancelPendingSearch();
      this.currentQuery = query;
      this.pendingReveal = reveal.query === query ? reveal : { query };
      return;
    }
    this.executeSearch(query);
  }

  private scheduleSearch(query: string): void {
    this.cancelPendingSearch();
    this.pendingReveal = undefined;
    this.pendingSearch = window.setTimeout(() => {
      this.pendingSearch = undefined;
      this.executeSearch(query);
    }, SEARCH_DEBOUNCE_MS);
  }

  private cancelPendingSearch(): void {
    if (this.pendingSearch !== undefined) {
      window.clearTimeout(this.pendingSearch);
      this.pendingSearch = undefined;
    }
  }

  /**
   * Runs a debounced search immediately so Enter never navigates stale results.
   * Returns true when a pending search ran (already landing on the first match).
   */
  private flushPendingSearch(): boolean {
    if (this.pendingSearch !== undefined) {
      this.executeSearch(this.input.value);
      return true;
    }
    return false;
  }

  private clearHighlights(): void {
    this.cancelPendingHighlights();
    const marks = document.querySelectorAll('mark.showdocx-search-match');
    const parents = new Set<Node>();
    for (const mark of Array.from(marks)) {
      const parent = mark.parentNode;
      if (!parent) {
        continue;
      }
      const text = document.createTextNode(mark.textContent ?? '');
      parent.replaceChild(text, mark);
      parents.add(parent);
    }
    for (const parent of parents) {
      parent.normalize();
    }
  }

  private highlightCurrent(scrollToMatch = true): void {
    if (this.highlightedIndex >= 0 && this.highlightedIndex !== this.currentIndex) {
      const previous = this.matches[this.highlightedIndex];
      if (previous) {
        for (const mark of previous) {
          mark.classList.remove('showdocx-search-current');
        }
      }
    }

    if (this.currentIndex >= 0) {
      this.ensureMatchHighlighted(this.currentIndex);
      const currentGroup = this.matches[this.currentIndex];
      if (currentGroup) {
        for (const mark of currentGroup) {
          mark.classList.add('showdocx-search-current');
        }
        if (scrollToMatch) {
          currentGroup[0]?.scrollIntoView({ behavior: preferredScrollBehavior(), block: 'center' });
        }
      }
    }
    this.highlightedIndex = this.currentIndex;

    const total = this.matches.length;
    const current = total > 0 ? this.currentIndex + 1 : 0;
    this.updateCountLabel(current, total, this.truncated, this.currentQuery);
  }

  private syncOptionButtons(): void {
    this.caseButton?.classList?.toggle('active', this.matchCase);
    this.caseButton?.setAttribute?.('aria-pressed', String(this.matchCase));
    this.wholeWordButton?.classList?.toggle('active', this.wholeWord);
    this.wholeWordButton?.setAttribute?.('aria-pressed', String(this.wholeWord));
  }

  private syncClearButton(): void {
    this.clearButton?.classList?.toggle('hidden', this.input.value === '');
  }

  private updateCountLabel(current: number, total: number, truncated: boolean, query: string): void {
    const noMatches = query !== '' && total === 0;
    this.bar.classList.toggle('search-no-matches', noMatches);
    if (noMatches) {
      this.input.setAttribute?.('aria-invalid', 'true');
    } else {
      this.input.removeAttribute?.('aria-invalid');
    }

    this.countLabel.textContent = `${current}/${total}${truncated ? '+' : ''}`;
    if (typeof this.countLabel.setAttribute !== 'function') {
      return;
    }
    if (!query) {
      this.countLabel.removeAttribute?.('aria-label');
    } else if (total === 0) {
      this.countLabel.setAttribute('aria-label', 'No matches');
    } else {
      this.countLabel.setAttribute(
        'aria-label',
        `Match ${current} of ${total}${truncated ? ' or more' : ''}`,
      );
    }
  }
}

interface TextSlice {
  node: Text;
  /** Offset of this node's text within the flattened container text. */
  start: number;
  text: string;
}

function optionalElement(id: string): HTMLElement | null {
  return typeof document !== 'undefined' ? document.getElementById(id) : null;
}

function applySliceTask(task: SliceMarkTask, groups: MatchGroup[]): void {
  if (task.done) {
    return;
  }
  task.done = true;
  // Segments inside one node are wrapped last-first so the offsets of earlier
  // segments stay valid as splitText reshapes the node.
  for (let index = task.segments.length - 1; index >= 0; index -= 1) {
    const segment = task.segments[index]!;
    task.slice.node.splitText(segment.to);
    const matched = task.slice.node.splitText(segment.from);
    const mark = document.createElement('mark');
    mark.className = 'showdocx-search-match';
    mark.textContent = matched.nodeValue;
    matched.parentNode?.replaceChild(mark, matched);
    groups[segment.group]?.unshift(mark);
  }
}

/**
 * Finds non-overlapping matches of `query` in `text`, honoring optional
 * case-sensitivity and Unicode whole-word boundaries while preserving Turkish
 * dotted/dotless I folding in case-insensitive mode.
 */
export function findSearchMatches(
  text: string,
  query: string,
  limit = Number.POSITIVE_INFINITY,
  options?: SearchMatchOptions,
): { matches: FoldedMatch[]; truncated: boolean } {
  const matchCase = Boolean(options?.matchCase);
  const wholeWord = Boolean(options?.wholeWord);
  if (query === '' || text === '') {
    return { matches: [], truncated: false };
  }

  if (!matchCase && !wholeWord) {
    return findFolded(text, query, limit);
  }

  const matches: FoldedMatch[] = [];
  if (matchCase) {
    let cursor = 0;
    while (cursor <= text.length - query.length) {
      const at = text.indexOf(query, cursor);
      if (at === -1) {
        break;
      }
      const end = at + query.length;
      if (wholeWord && !isWholeWordBoundary(text, at, end)) {
        cursor = at + 1;
        continue;
      }
      if (matches.length >= limit) {
        return { matches, truncated: true };
      }
      matches.push({ start: at, end });
      cursor = end;
    }
    return { matches, truncated: false };
  }

  const needle = foldForSearch(query).text;
  if (needle === '') {
    return { matches, truncated: false };
  }
  const haystack = foldForSearch(text);
  let cursor = 0;
  while (cursor <= haystack.text.length - needle.length) {
    const at = haystack.text.indexOf(needle, cursor);
    if (at === -1) {
      break;
    }
    const start = originalOffset(haystack, at);
    const end = originalOffset(haystack, at + needle.length);
    if (!isWholeWordBoundary(text, start, end)) {
      cursor = at + 1;
      continue;
    }
    if (matches.length >= limit) {
      return { matches, truncated: true };
    }
    matches.push({ start, end });
    cursor = at + needle.length;
  }
  return { matches, truncated: false };
}

/**
 * Whether `text.slice(start, end)` stands as a whole word. Offsets are original
 * code-unit offsets, as `findFolded` and `originalOffset` report them; the
 * neighbors are read as whole code points, so an astral letter or a letter
 * followed by its combining marks is never split in two.
 */
function isWholeWordBoundary(text: string, start: number, end: number): boolean {
  // A mark or joiner right after the match belongs to the match's last
  // character, so the word goes on: "cafe" is not a whole word in "cafe\u0301".
  if (end < text.length) {
    const after = codePointAt(text, end);
    if (WORD_CHAR_RE.test(after) || ATTACHED_CHAR_RE.test(after)) {
      return false;
    }
  }
  // Before the match, skip whatever attaches to the character it follows and
  // look at that character itself.
  let cursor = start;
  while (cursor > 0) {
    const before = codePointBefore(text, cursor);
    if (WORD_CHAR_RE.test(before)) {
      return false;
    }
    if (!ATTACHED_CHAR_RE.test(before)) {
      break;
    }
    cursor -= before.length;
  }
  return true;
}

/** The whole code point starting at `offset`. */
function codePointAt(text: string, offset: number): string {
  const code = text.codePointAt(offset);
  return code === undefined ? '' : String.fromCodePoint(code);
}

/** The whole code point ending at `offset`, a surrogate pair included. */
function codePointBefore(text: string, offset: number): string {
  const low = text.charCodeAt(offset - 1);
  if (offset >= 2 && low >= 0xdc00 && low <= 0xdfff) {
    const high = text.charCodeAt(offset - 2);
    if (high >= 0xd800 && high <= 0xdbff) {
      return text.slice(offset - 2, offset);
    }
  }
  return text.slice(offset - 1, offset);
}

/**
 * Collects the container's text nodes in document order, skipping anything the
 * reader cannot see. Rejecting an element skips its whole subtree, which is what
 * keeps display:none content — docx-preview's comment popovers, for one — out of
 * the match count.
 */
function collectVisibleText(container: HTMLElement): TextSlice[] {
  const walker = document.createTreeWalker(
    container,
    NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT,
    {
      acceptNode: (node) => {
        if (node.nodeType !== Node.ELEMENT_NODE) {
          return NodeFilter.FILTER_ACCEPT;
        }
        const element = node as HTMLElement;
        const tagName = element.tagName.toLowerCase();
        if (tagName === 'script' || tagName === 'style' || tagName === 'noscript') {
          return NodeFilter.FILTER_REJECT;
        }
        if (!isRendered(element)) {
          return NodeFilter.FILTER_REJECT;
        }
        return tagName === 'br' ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_SKIP;
      },
    },
  );

  const slices: TextSlice[] = [];
  let offset = 0;
  let currentBlock: HTMLElement | null = null;

  while (walker.nextNode()) {
    if (walker.currentNode.nodeType === Node.ELEMENT_NODE) {
      // Visible line breaks separate runs just as paragraph boundaries do.
      offset += 1;
      continue;
    }
    const node = walker.currentNode as Text;
    const text = node.nodeValue ?? '';
    if (!text) {
      continue;
    }

    // Find the block container (p, h1, h2, h3, h4, h5, h6, li, tr, div, blockquote, etc.)
    let blockEl: HTMLElement | null = null;
    let parent: HTMLElement | null = node.parentElement;
    while (parent && parent !== container) {
      const tag = parent.tagName.toLowerCase();
      if (/^(p|h[1-6]|li|td|th|tr|div|blockquote|section|article)$/.test(tag)) {
        blockEl = parent;
        break;
      }
      parent = parent.parentElement;
    }
    if (!blockEl) {
      blockEl = container;
    }

    if (currentBlock !== null && currentBlock !== blockEl) {
      offset += 1; // separator for block boundary
    }
    currentBlock = blockEl;

    slices.push({ node, start: offset, text });
    offset += text.length;
  }
  return slices;
}

function isRendered(element: HTMLElement): boolean {
  if (element.classList.contains('hidden')) {
    return false;
  }
  if (typeof element.checkVisibility === 'function') {
    return element.checkVisibility();
  }
  return true;
}

function normalizeTargetIndex(targetIndex: number | undefined): number | undefined {
  return typeof targetIndex === 'number' && Number.isInteger(targetIndex) && targetIndex >= 0
    ? targetIndex
    : undefined;
}

/**
 * Resolves the match index to highlight within `matchCount` matches.
 * Invalid indices fall back to the first match; indices past the end clamp
 * to the last available match.
 */
export function selectMatchIndex(matchCount: number, targetIndex?: number): number {
  if (matchCount <= 0) {
    return -1;
  }
  const normalized = normalizeTargetIndex(targetIndex);
  if (normalized === undefined) {
    return 0;
  }
  return Math.min(normalized, matchCount - 1);
}
