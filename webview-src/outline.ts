import {
  MC_NAMESPACE,
  WELL_KNOWN_PREFIX_URIS,
  WORD_MAIN_NAMESPACE,
  WORD_NAMESPACES,
  WORD_STRICT_NAMESPACE,
  isMcChoiceSupported,
} from '../shared/ooxmlCompatibility';
import { foldForSearch } from '../shared/searchFold';
import {
  focusSafely,
  getButton,
  getElement,
  handleLinearListNavigation,
  preferredScrollBehavior,
  restoreFocus,
} from './dom';
import { VISUAL_CLASS } from './types';
import type { HeadingStyle } from './types';

export interface OutlineItem {
  title: string;
  level: number;
  element: HTMLElement;
}

const DEFAULT_ACTIVATION_OFFSET = 24;
export const TEXT_OUTLINE_LEVEL_PREFIX = 'showdocx-outline-level-';

const BASE_TEXT_STYLE_MAP: readonly string[] = [
  "p[style-name='toc 1'] => p.toc-1:fresh",
  "p[style-name='toc 2'] => p.toc-2:fresh",
  "p[style-name='toc 3'] => p.toc-3:fresh",
  "p[style-name='toc 4'] => p.toc-4:fresh",
  "p[style-name='toc 5'] => p.toc-5:fresh",
  "p[style-name='Table of Contents'] => p.toc-title:fresh",
  "p[style-name='Title'] => h1.document-title:fresh",
  "p[style-name='Subtitle'] => p.document-subtitle:fresh",
];

const BUILT_IN_LEVELS: Record<string, number> = {
  title: 1,
  subtitle: 2,
};

export class OutlineController {
  private readonly sidebar = getElement('outline-sidebar');
  private readonly list = getElement('outline-list');
  private readonly closeButton = getButton('outline-close');
  private readonly toggleButton = getButton('outline-toggle');

  private items: OutlineItem[] = [];
  private headingStyles: HeadingStyle[] = [];
  private hasHeadingStyles = false;
  private activeContainerGetter: () => HTMLElement;
  private filterQuery = '';
  private activeIndex = -1;
  /**
   * The heading the reader picked. A heading near the end of the document can
   * never scroll up to the top, so the scroll position alone would hand the
   * highlight back to an earlier heading the moment the jump scrolls.
   */
  private pickedIndex = -1;
  /** Whether the picked heading has been on screen since it was picked. */
  private pickedSeen = false;
  /**
   * The furthest heading the scroll position alone has reached since the pick.
   * The jump only ever scrolls down to the picked heading, so reaching an
   * earlier one again means the reader scrolled back up.
   */
  private pickedFurthestScrolled = -1;
  private buttonByIndex = new Map<number, HTMLElement>();
  private cachedOffsets: number[] | null = null;
  private cachedScrollHeight = -1;
  private filterInput: HTMLInputElement | null = null;
  private previousFocus: HTMLElement | null = null;

  public constructor(
    getActiveContainer: () => HTMLElement,
    private readonly onToggleCallback?: (isOpen: boolean) => void,
  ) {
    this.activeContainerGetter = getActiveContainer;

    this.toggleButton.setAttribute?.('aria-controls', 'outline-sidebar');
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
      const buttons = [...this.list.querySelectorAll<HTMLElement>('.outline-item')];
      handleLinearListNavigation(event, buttons);
    });

    if (typeof document !== 'undefined' && typeof this.sidebar.insertBefore === 'function') {
      const filterBar = document.createElement('div');
      filterBar.className = 'sidebar-filter';
      const input = document.createElement('input');
      input.type = 'search';
      input.className = 'sidebar-filter-input';
      input.placeholder = 'Filter headings...';
      input.setAttribute('aria-label', 'Filter headings');
      input.addEventListener('input', () => {
        this.filterQuery = input.value;
        this.renderList();
      });
      input.addEventListener('keydown', (event) => {
        if (event.key === 'ArrowDown') {
          const first = this.list.querySelector<HTMLElement>('.outline-item');
          if (first) {
            event.preventDefault();
            focusSafely(first);
          }
        } else if (event.key === 'Enter') {
          const first = this.list.querySelector<HTMLElement>('.outline-item');
          const rawIndex = first?.dataset?.outlineIndex ?? first?.getAttribute?.('data-outline-index');
          const parsed = rawIndex === undefined || rawIndex === null ? Number.NaN : Number.parseInt(rawIndex, 10);
          if (Number.isInteger(parsed)) {
            event.preventDefault();
            this.selectItem(parsed);
          }
        }
      });
      this.filterInput = input;
      filterBar.appendChild(input);
      this.sidebar.insertBefore(filterBar, this.list);
    }
  }

  public get isOpen(): boolean {
    return !this.sidebar.classList.contains('hidden');
  }

  /** The heading styles the document declares, read in the extension host. */
  public setHeadingStyles(styles: HeadingStyle[], authoritative = true): void {
    this.headingStyles = styles;
    this.hasHeadingStyles = authoritative;
    if (this.isOpen) {
      this.refresh();
    }
  }

  /** Invalidates cached heading offsets after zoom or viewport resize. */
  public invalidateLayout(): void {
    this.cachedOffsets = null;
    this.cachedScrollHeight = -1;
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
    focusSafely(this.filterInput ?? this.closeButton);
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

  public refresh(): void {
    const container = this.activeContainerGetter();
    this.items = this.extractHeadings(container);
    this.invalidateLayout();
    if (this.activeIndex >= this.items.length) {
      this.activeIndex = -1;
    }
    if (this.pickedIndex >= this.items.length) {
      this.clearPicked();
    }
    this.renderList();
  }

  public selectItem(index: number): void {
    const item = this.items[index];
    if (!item) {
      return;
    }

    this.pickedIndex = index;
    this.pickedSeen = false;
    this.pickedFurthestScrolled = -1;
    this.setActiveIndex(index, true);
    item.element.scrollIntoView({ behavior: preferredScrollBehavior(), block: 'start' });
  }

  /** Updates the highlighted outline item to match the heading currently in view. */
  public updateActiveFromScroll(viewport: HTMLElement): void {
    if (!this.isOpen || this.items.length === 0) {
      return;
    }
    const scrollTop = viewport.scrollTop ?? 0;
    const offsets = this.getHeadingOffsets(viewport);
    let active = findActiveOutlineIndex(offsets, scrollTop);
    const picked = this.items[this.pickedIndex];
    if (picked && this.pickedIndex > active) {
      // The picked heading is further on than the scroll position reaches. While
      // it is on screen it is still the reader's place; on the way to it the
      // heading at the top is. Once the reader scrolls back up to an earlier
      // heading, or the picked one leaves the screen after reaching it, the
      // pick is over and the scroll position decides again.
      if (active < this.pickedFurthestScrolled) {
        this.clearPicked();
      } else {
        this.pickedFurthestScrolled = active;
        const viewportRect = viewport.getBoundingClientRect();
        const rect = picked.element.getBoundingClientRect();
        if (rect.top < viewportRect.bottom && rect.bottom > viewportRect.top) {
          this.pickedSeen = true;
          active = this.pickedIndex;
        } else if (this.pickedSeen) {
          this.clearPicked();
        }
      }
    } else if (active > this.pickedIndex) {
      // Scrolled past it: the scroll position can point at every heading from here.
      this.clearPicked();
    }
    this.setActiveIndex(active, true);
  }

  private clearPicked(): void {
    this.pickedIndex = -1;
    this.pickedSeen = false;
    this.pickedFurthestScrolled = -1;
  }

  private getHeadingOffsets(viewport: HTMLElement): readonly number[] {
    const scrollHeight = viewport.scrollHeight ?? 0;
    if (this.cachedOffsets !== null && this.cachedScrollHeight === scrollHeight) {
      return this.cachedOffsets;
    }
    const viewportTop = viewport.getBoundingClientRect().top;
    const scrollTop = viewport.scrollTop ?? 0;
    this.cachedOffsets = this.items.map(
      (item) => item.element.getBoundingClientRect().top - viewportTop + scrollTop,
    );
    this.cachedScrollHeight = scrollHeight;
    return this.cachedOffsets;
  }

  private renderList(): void {
    this.list.replaceChildren();
    this.buttonByIndex.clear();

    if (this.items.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'sidebar-empty';
      empty.textContent = 'No headings found in this document.';
      this.list.appendChild(empty);
      return;
    }

    const filtered = filterOutlineItems(this.items, this.filterQuery);
    if (filtered.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'sidebar-empty';
      empty.textContent = 'No matching headings.';
      this.list.appendChild(empty);
      return;
    }

    for (const { item, index } of filtered) {
      const button = document.createElement('button');
      button.type = 'button';
      button.className = `outline-item outline-level-${item.level}`;
      if (index === this.activeIndex) {
        button.classList.add('active');
        button.setAttribute('aria-current', 'location');
      }
      button.setAttribute('data-outline-index', String(index));
      button.title = item.title;

      const bullet = document.createElement('span');
      bullet.className = 'outline-bullet';
      bullet.setAttribute('aria-hidden', 'true');
      bullet.textContent = '#'.repeat(Math.min(item.level, 3));

      const label = document.createElement('span');
      label.className = 'outline-label';
      label.textContent = item.title;

      button.append(bullet, label);
      button.addEventListener('click', () => {
        this.selectItem(index);
      });

      this.buttonByIndex.set(index, button);
      this.list.appendChild(button);
    }
  }

  private setActiveIndex(index: number, scrollIntoListView = false): void {
    if (index === this.activeIndex) {
      return;
    }
    const previousButton = this.buttonByIndex.get(this.activeIndex);
    if (previousButton) {
      previousButton.classList.remove('active');
      previousButton.removeAttribute?.('aria-current');
    }

    this.activeIndex = index;

    const nextButton = this.buttonByIndex.get(index);
    if (nextButton) {
      nextButton.classList.add('active');
      nextButton.setAttribute?.('aria-current', 'location');
      if (scrollIntoListView) {
        nextButton.scrollIntoView?.({ block: 'nearest' });
      }
    }
  }

  /**
   * The headings in the rendered page.
   *
   * In Text mode mammoth emits real h1-h6 elements plus explicit outline-level
   * classes for Subtitle and levels 7-9 generated from the document's heading
   * styles. In Visual mode docx-preview names every paragraph after the style
   * it uses, and the document's own styles say which of those are headings and
   * how deep.
   */
  private extractHeadings(container: HTMLElement): OutlineItem[] {
    const byClass = this.headingClasses();
    const selector = ['h1', 'h2', 'h3', 'h4', 'h5', 'h6', ...byClass.keys()]
      .map((name) => (name.startsWith('h') && name.length === 2 ? name : `.${cssEscape(name)}`))
      .join(', ');

    const headings: OutlineItem[] = [];
    for (const element of container.querySelectorAll<HTMLElement>(selector)) {
      if (element.closest('.hidden') || element.classList.contains('hidden')) {
        continue;
      }
      const title = (element.textContent ?? '').trim();
      if (title === '' || title.length > 200) {
        continue;
      }
      // Matches come in document order, so a heading nested in an earlier one
      // is inside the last one kept: asking every earlier heading made a
      // document of many headings quadratic to outline.
      if (headings[headings.length - 1]?.element.contains(element)) {
        continue;
      }
      headings.push({ title, level: this.levelOf(element, byClass), element });
    }
    return headings;
  }

  /** Class name to heading level, from Text-mode markers and the styles the document declares. */
  private headingClasses(): Map<string, number> {
    const classes = new Map<string, number>();
    for (let level = 1; level <= 9; level += 1) {
      classes.set(`${TEXT_OUTLINE_LEVEL_PREFIX}${level}`, level);
    }
    const subtitleStyle = this.headingStyles.find(isSubtitleStyle);
    if (subtitleStyle) {
      classes.set('document-subtitle', clampHeadingLevel(subtitleStyle.level));
    } else if (!this.hasHeadingStyles) {
      classes.set('document-subtitle', 2);
    }
    for (const style of this.headingStyles) {
      classes.set(`${VISUAL_CLASS}_${escapeStyleClass(style.styleId)}`, clampHeadingLevel(style.level));
    }
    return classes;
  }

  private levelOf(element: HTMLElement, byClass: Map<string, number>): number {
    // Check explicit class levels first so Text-mode level 7-9 headings (emitted
    // as h6.showdocx-outline-level-7..9) preserve their true outline depth.
    for (const name of element.classList) {
      const level = byClass.get(name);
      if (level !== undefined) {
        return level;
      }
    }
    const tag = element.tagName.toLowerCase();
    if (/^h[1-6]$/.test(tag)) {
      return Number.parseInt(tag[1] ?? '1', 10);
    }
    return 2;
  }
}

/**
 * Builds mammoth `styleMap` rules from the document's declared heading styles so
 * Text mode preserves `Subtitle`, localized/custom `w:outlineLvl` headings, and
 * heading levels 7-9 consistently with Visual mode.
 */
export function buildTextStyleMap(headingStyles: readonly HeadingStyle[]): string[] {
  const rules: string[] = [];
  const seen = new Set<string>();
  const addRule = (rule: string): void => {
    if (!seen.has(rule)) {
      seen.add(rule);
      rules.push(rule);
    }
  };

  for (const style of headingStyles) {
    const level = clampHeadingLevel(style.level);
    const target = targetHtmlPathForStyle(style, level);
    if (style.styleId) {
      addRule(`p.${escapeMammothIdentifier(style.styleId)} => ${target}`);
    }
    if (style.name) {
      addRule(`p[style-name='${escapeMammothString(style.name)}'] => ${target}`);
    }
  }

  for (const baseRule of BASE_TEXT_STYLE_MAP) {
    addRule(baseRule);
  }
  return rules;
}

interface XmlNodeLike {
  readonly nodeType: number;
}

interface XmlNodeListLike<T> {
  readonly length: number;
  item(index: number): T | null;
}

interface XmlElementLike extends XmlNodeLike {
  readonly localName: string | null;
  readonly nodeName: string;
  readonly prefix?: string | null;
  readonly namespaceURI?: string | null;
  readonly childNodes: XmlNodeListLike<XmlNodeLike>;
  getAttribute(name: string): string | null;
  getAttributeNS?(namespace: string | null, localName: string): string | null;
  lookupNamespaceURI?(prefix: string | null): string | null;
}

interface XmlDocumentLike {
  readonly documentElement: XmlElementLike | null;
  getElementsByTagName(name: string): XmlNodeListLike<XmlElementLike>;
}

interface XmlParserLike {
  parseFromString(input: string, mimeType: 'application/xml'): XmlDocumentLike;
}

/**
 * Lightweight browser-side parser for `word/styles.xml` used when Text mode
 * renders before host `documentDetails` arrives, avoiding a missing-heading race
 * on initial open. Mirrors `readHeadingStyles` rules including `w:outlineLvl="9"`
 * body-text overrides, `w:basedOn` inheritance, ignoring `w:pPrChange`, Strict
 * OOXML's namespace, and `mc:AlternateContent` resolved the way Word does: the
 * first supported `mc:Choice`, otherwise `mc:Fallback`.
 */
export function parseHeadingStylesXml(
  stylesXml: string,
  ParserCtor: (new () => XmlParserLike) | undefined = (
    (globalThis as { DOMParser?: new () => XmlParserLike }).DOMParser
  ),
): HeadingStyle[] {
  if (!stylesXml || !stylesXml.includes('style') || !ParserCtor) {
    return [];
  }
  const doc = new ParserCtor().parseFromString(stylesXml, 'application/xml');
  if (!doc?.documentElement || doc.getElementsByTagName('parsererror').length > 0) {
    return [];
  }

  interface StyleRecord {
    readonly styleId: string;
    readonly name: string;
    readonly basedOn?: string;
    readonly outlineLevel?: number;
  }

  const byId = new Map<string, StyleRecord>();
  for (const el of wordStyleElements(doc.documentElement)) {
    const type = wordAttr(el, 'type') ?? 'paragraph';
    const styleId = wordAttr(el, 'styleId');
    if (type !== 'paragraph' || !styleId) {
      continue;
    }

    let name: string | undefined;
    let basedOn: string | undefined;
    let outlineLevel: number | undefined;

    for (const childEl of effectiveChildren(el)) {
      if (!isWordElement(childEl)) {
        continue;
      }
      if (childEl.localName === 'name') {
        name = wordAttr(childEl, 'val');
      } else if (childEl.localName === 'basedOn') {
        basedOn = wordAttr(childEl, 'val');
      } else if (childEl.localName === 'pPr') {
        // Inspect direct children of pPr only so historical w:pPrChange is ignored.
        for (const propEl of effectiveChildren(childEl)) {
          if (isWordElement(propEl) && propEl.localName === 'outlineLvl') {
            const raw = (wordAttr(propEl, 'val') ?? '').trim();
            if (/^\d+$/.test(raw)) {
              const parsed = Number.parseInt(raw, 10);
              if (Number.isSafeInteger(parsed)) {
                outlineLevel = parsed;
              }
            }
          }
        }
      }
    }

    byId.set(styleId, {
      styleId,
      name: name ?? styleId,
      ...(basedOn ? { basedOn } : {}),
      ...(outlineLevel !== undefined ? { outlineLevel } : {}),
    });
  }

  const levels = new Map<string, number | undefined>();
  const resolve = (styleId: string): number | undefined => {
    if (levels.has(styleId)) {
      return levels.get(styleId);
    }
    const chain: string[] = [];
    const seen = new Set<string>();
    let currentId: string | undefined = styleId;
    let level: number | undefined;

    while (currentId !== undefined) {
      if (levels.has(currentId)) {
        level = levels.get(currentId);
        break;
      }
      if (seen.has(currentId)) {
        break;
      }
      seen.add(currentId);
      const record = byId.get(currentId);
      if (!record) {
        break;
      }
      if (record.outlineLevel !== undefined) {
        level = record.outlineLevel >= 0 && record.outlineLevel <= 8
          ? record.outlineLevel + 1
          : undefined;
        levels.set(currentId, level);
        break;
      }
      const named = levelFromStyleName(record.name) ?? levelFromStyleName(record.styleId);
      if (named !== undefined) {
        level = named;
        levels.set(currentId, level);
        break;
      }
      chain.push(currentId);
      currentId = record.basedOn;
    }

    for (let index = chain.length - 1; index >= 0; index -= 1) {
      const id = chain[index];
      if (id !== undefined) {
        levels.set(id, level);
      }
    }
    return level;
  };

  const headings: HeadingStyle[] = [];
  for (const record of byId.values()) {
    const level = resolve(record.styleId);
    if (level !== undefined) {
      headings.push({ styleId: record.styleId, name: record.name, level });
    }
  }
  return headings.sort((left, right) => left.level - right.level
    || left.styleId.localeCompare(right.styleId));
}

/**
 * Filters outline headings by a case-insensitive substring query while
 * preserving each item's original index in the document outline.
 */
export function filterOutlineItems(
  items: readonly OutlineItem[],
  query: string,
): Array<{ item: OutlineItem; index: number }> {
  const needle = normalizeOutlineText(query);
  const matches: Array<{ item: OutlineItem; index: number }> = [];
  for (let index = 0; index < items.length; index += 1) {
    const item = items[index];
    if (!item) {
      continue;
    }
    if (needle === '' || normalizeOutlineText(item.title).includes(needle)) {
      matches.push({ item, index });
    }
  }
  return matches;
}

/**
 * Returns the index of the last heading whose vertical offset is at or above
 * `scrollTop + activationOffset` (or `0` when scrolled above the first heading,
 * or `-1` when there are no headings) using binary search.
 */
export function findActiveOutlineIndex(
  headingOffsets: readonly number[],
  scrollTop: number,
  activationOffset = DEFAULT_ACTIVATION_OFFSET,
): number {
  if (headingOffsets.length === 0) {
    return -1;
  }
  const threshold = scrollTop + activationOffset;
  let low = 0;
  let high = headingOffsets.length - 1;
  let active = 0;
  while (low <= high) {
    const mid = (low + high) >>> 1;
    const offset = headingOffsets[mid];
    if (offset !== undefined && offset <= threshold) {
      active = mid;
      low = mid + 1;
    } else {
      high = mid - 1;
    }
  }
  return active;
}

/**
 * The class docx-preview builds from a style id. It lowercases and replaces the
 * same characters, so this has to agree with it exactly.
 */
export function escapeStyleClass(styleId: string): string {
  return styleId.replaceAll(/[ .]+/g, '-').replaceAll(/[&]+/g, 'and').toLowerCase();
}

function normalizeOutlineText(value: string): string {
  return foldForSearch(value.replaceAll(/\s+/g, ' ').trim()).text;
}

function clampHeadingLevel(level: number): number {
  return Math.min(9, Math.max(1, Math.round(level)));
}

function isTitleStyle(style: HeadingStyle): boolean {
  return style.name.trim().toLowerCase() === 'title' || style.styleId.trim().toLowerCase() === 'title';
}

function isSubtitleStyle(style: HeadingStyle): boolean {
  return style.name.trim().toLowerCase() === 'subtitle' || style.styleId.trim().toLowerCase() === 'subtitle';
}

function targetHtmlPathForStyle(style: HeadingStyle, level: number): string {
  if (isSubtitleStyle(style)) {
    return `p.document-subtitle.${TEXT_OUTLINE_LEVEL_PREFIX}${level}:fresh`;
  }
  const tag = `h${Math.min(level, 6)}`;
  if (isTitleStyle(style)) {
    return level > 6
      ? `${tag}.document-title.${TEXT_OUTLINE_LEVEL_PREFIX}${level}:fresh`
      : `${tag}.document-title:fresh`;
  }
  return level > 6
    ? `${tag}.${TEXT_OUTLINE_LEVEL_PREFIX}${level}:fresh`
    : `${tag}:fresh`;
}

function escapeMammothIdentifier(value: string): string {
  let out = '';
  for (let index = 0; index < value.length; index += 1) {
    const ch = value[index]!;
    if (ch === '\n') {
      out += '\\n';
    } else if (ch === '\r') {
      out += '\\r';
    } else if (ch === '\t') {
      out += '\\t';
    } else if ((index === 0 && /[a-zA-Z_-]/.test(ch)) || (index > 0 && /[a-zA-Z0-9_-]/.test(ch))) {
      out += ch;
    } else {
      out += `\\${ch}`;
    }
  }
  return out;
}

function escapeMammothString(value: string): string {
  return value
    .replaceAll('\\', '\\\\')
    .replaceAll("'", "\\'")
    .replaceAll('\n', '\\n')
    .replaceAll('\r', '\\r')
    .replaceAll('\t', '\\t');
}

function levelFromStyleName(name: string): number | undefined {
  const normalized = name.trim().toLowerCase();
  const built = BUILT_IN_LEVELS[normalized];
  if (built !== undefined) {
    return built;
  }
  const heading = /^heading\s*([1-9])$/.exec(normalized);
  return heading ? Number.parseInt(heading[1] ?? '', 10) : undefined;
}

function isWordElement(element: XmlElementLike): boolean {
  const ns = element.namespaceURI;
  return ns ? WORD_NAMESPACES.has(ns) : (element.prefix === 'w' || element.nodeName.startsWith('w:'));
}

function isMcElement(element: XmlElementLike, localName: string): boolean {
  if (element.localName !== localName) {
    return false;
  }
  const ns = element.namespaceURI;
  return ns ? ns === MC_NAMESPACE : (element.prefix === 'mc' || element.nodeName.startsWith('mc:'));
}

function wordAttr(element: XmlElementLike, localName: string): string | undefined {
  const value = element.getAttributeNS?.(WORD_MAIN_NAMESPACE, localName)
    || element.getAttributeNS?.(WORD_STRICT_NAMESPACE, localName)
    || element.getAttribute(`w:${localName}`)
    || element.getAttribute(localName);
  return value === null || value === '' ? undefined : value;
}

/**
 * The branch of an `mc:AlternateContent` Word reads: the first `mc:Choice`
 * whose `Requires` prefixes all name understood namespaces, otherwise the
 * `mc:Fallback`, otherwise nothing.
 */
function chooseAlternateBranch(alternate: XmlElementLike): XmlElementLike | undefined {
  let fallback: XmlElementLike | undefined;
  for (let index = 0; index < alternate.childNodes.length; index += 1) {
    const node = alternate.childNodes.item(index);
    if (!node || node.nodeType !== 1) {
      continue;
    }
    const branch = node as XmlElementLike;
    if (isMcElement(branch, 'Choice')) {
      const supported = isMcChoiceSupported(
        branch.getAttribute('Requires'),
        (prefix) => resolvePrefix(branch, prefix),
      );
      if (supported) {
        return branch;
      }
    } else if (isMcElement(branch, 'Fallback')) {
      fallback ??= branch;
    }
  }
  return fallback;
}

/**
 * The namespace `prefix` is bound to at `element`. A parser that does not
 * track namespaces at all is given the well-known bindings, as the host
 * scanner does for XML that declares none.
 */
function resolvePrefix(element: XmlElementLike, prefix: string): string | undefined {
  if (typeof element.lookupNamespaceURI === 'function' && element.namespaceURI) {
    return element.lookupNamespaceURI(prefix) ?? undefined;
  }
  return WELL_KNOWN_PREFIX_URIS[prefix];
}

/**
 * An element's child elements with every `mc:AlternateContent` replaced by
 * the children of the branch Word would read, at any nesting depth. Walked
 * with a stack, because the document decides how deep the nesting goes.
 */
function effectiveChildren(element: XmlElementLike): XmlElementLike[] {
  const result: XmlElementLike[] = [];
  const stack: Array<{ readonly nodes: XmlNodeListLike<XmlNodeLike>; index: number }> = [
    { nodes: element.childNodes, index: 0 },
  ];
  while (stack.length > 0) {
    const frame = stack[stack.length - 1]!;
    if (frame.index >= frame.nodes.length) {
      stack.pop();
      continue;
    }
    const node = frame.nodes.item(frame.index);
    frame.index += 1;
    if (!node || node.nodeType !== 1) {
      continue;
    }
    const child = node as XmlElementLike;
    if (isMcElement(child, 'AlternateContent')) {
      const branch = chooseAlternateBranch(child);
      if (branch) {
        stack.push({ nodes: branch.childNodes, index: 0 });
      }
      continue;
    }
    result.push(child);
  }
  return result;
}

/** Every Word `style` element in document order, outside branches Word skips. */
function wordStyleElements(root: XmlElementLike): XmlElementLike[] {
  const styles: XmlElementLike[] = [];
  const pending: XmlElementLike[] = [root];
  while (pending.length > 0) {
    const element = pending.pop()!;
    if (element.localName === 'style' && isWordElement(element)) {
      styles.push(element);
      continue;
    }
    const children = effectiveChildren(element);
    for (let index = children.length - 1; index >= 0; index -= 1) {
      pending.push(children[index]!);
    }
  }
  return styles;
}

/**
 * Escapes a class name for a selector. A style id comes from the document, so it
 * can hold characters a selector would otherwise read as syntax.
 */
function cssEscape(value: string): string {
  return CSS.escape(value);
}
