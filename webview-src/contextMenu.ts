import { focusSafely, getElement, restoreFocus } from './dom';
import { isExternalLink, linkTarget } from './sanitize';
import type { CopyKind } from './types';

/**
 * A right-click menu on selected text or a table.
 *
 * "Where else does this term appear?" comes up constantly while reading, and
 * the answer was to open the find bar and retype the phrase. Every entry here
 * is a shortcut into something the viewer already does; none of them is a new
 * capability, which is why the menu only appears when there is a selection or
 * table to act on.
 */

export interface ContextMenuActions {
  copySelection(text: string, kind?: CopyKind): void;
  findInDocument(text: string): void;
  searchWorkspace(text: string): void;
  copyDocumentAsMarkdown(): void;
}

/** Longer than this and the menu label becomes the whole paragraph. */
const LABEL_LIMIT = 28;

/** HTML itself caps colspan at 1000; a larger value only comes from a malformed or hostile file. */
const MAX_TABLE_SPAN = 1000;

/** Most grid slots one table copy may fill before it gives up. */
const MAX_TABLE_GRID_CELLS = 100_000;

export class ContextMenu {
  private readonly menu = getElement('context-menu');
  private selection = '';
  private table: HTMLElement | null = null;
  private linkHref: string | null = null;
  private previousFocus: HTMLElement | null = null;

  public constructor(
    private readonly viewport: HTMLElement,
    private readonly actions: ContextMenuActions,
  ) {
    this.menu.setAttribute?.('role', 'menu');
    if (!this.menu.getAttribute?.('aria-label')) {
      this.menu.setAttribute?.('aria-label', 'Document actions');
    }
    this.viewport.addEventListener('contextmenu', (event) => this.onContextMenu(event));
    this.menu.addEventListener('click', (event) => this.onMenuClick(event));
    this.menu.addEventListener('keydown', (event) => this.onMenuKeyDown(event));
    this.menu.addEventListener('focusin', (event) => this.onMenuFocusIn(event));
    // Anything else the reader does dismisses it, including scrolling, resize, or losing focus.
    document.addEventListener('pointerdown', (event) => {
      if (this.isOpen && !this.menu.contains(event.target as Node)) {
        this.hide(false);
      }
    });
    document.addEventListener('keydown', (event) => {
      if (event.key === 'Escape' && this.isOpen) {
        event.preventDefault();
        event.stopPropagation();
        this.hide(true);
      }
    });
    this.viewport.addEventListener('scroll', () => this.hide(false));
    if (typeof window !== 'undefined' && typeof window.addEventListener === 'function') {
      window.addEventListener('blur', () => this.hide(false));
      window.addEventListener('resize', () => this.hide(false));
    }
  }

  public get isOpen(): boolean {
    return !this.menu.classList.contains('hidden');
  }

  public hide(shouldRestoreFocus = false): void {
    if (!this.isOpen) {
      return;
    }
    this.menu.classList.add('hidden');
    const target = this.previousFocus;
    this.previousFocus = null;
    if (shouldRestoreFocus) {
      restoreFocus(target, this.viewport);
    }
  }

  private onContextMenu(event: MouseEvent): void {
    const text = readSelection(this.viewport);
    // Right-clicking inside any table or external link opens this menu even without a selection.
    const table = findTableFromTarget(event.target, this.viewport)
      ?? findTableFromSelection(this.viewport);
    const link = findExternalLinkFromEvent(event, this.viewport);
    const linkHref = link ? linkTarget(link) : null;
    if (text === '' && !table && !linkHref) {
      // No selection, link, or table: leave the editor's own menu alone.
      this.hide(false);
      return;
    }
    event.preventDefault();
    if (!this.isOpen && typeof document !== 'undefined') {
      const active = document.activeElement;
      const inMenu = typeof this.menu.contains === 'function' && this.menu.contains(active);
      this.previousFocus = active instanceof HTMLElement && !inMenu ? active : null;
    }
    this.selection = text;
    this.table = table;
    this.linkHref = linkHref;
    this.build(text, table !== null, linkHref);
    const { x, y } = this.resolvePosition(event, table ?? (link as HTMLElement | null));
    this.show(x, y);
  }

  private build(text: string, hasTable: boolean, linkHref: string | null): void {
    const entries: HTMLElement[] = [];
    if (text !== '') {
      const quoted = `"${truncate(text)}"`;
      entries.push(
        item('copy', 'Copy'),
        item('find', `Find ${quoted} in this document`),
        item('search', `Find ${quoted} in all Word documents`),
      );
    }
    if (linkHref) {
      if (entries.length > 0) {
        entries.push(separator());
      }
      const copyLink = item('copy-link', 'Copy link address');
      copyLink.title = linkHref;
      entries.push(copyLink);
    }
    if (hasTable) {
      if (entries.length > 0) {
        entries.push(separator());
      }
      entries.push(
        item('copy-table-md', 'Copy table as Markdown'),
        item('copy-table-tsv', 'Copy table as TSV'),
      );
    }
    entries.push(
      separator(),
      item('markdown', 'Copy the whole document as Markdown'),
    );
    this.menu.replaceChildren(...entries);
  }

  private onMenuClick(event: MouseEvent): void {
    const target = (event.target as HTMLElement | null)?.closest?.<HTMLElement>('[data-action]')
      ?? null;
    if (!target) {
      return;
    }
    this.activateItem(target);
  }

  private onMenuFocusIn(event: { readonly target: unknown }): void {
    const target = (event.target as HTMLElement | null)?.closest?.<HTMLElement>('[role="menuitem"]')
      ?? null;
    if (!target) {
      return;
    }
    for (const entry of this.menuItems()) {
      entry.setAttribute('tabindex', entry === target ? '0' : '-1');
    }
  }

  private onMenuKeyDown(event: {
    readonly key: string;
    readonly target: unknown;
    readonly ctrlKey: boolean;
    readonly metaKey: boolean;
    readonly altKey: boolean;
    preventDefault(): void;
    stopPropagation(): void;
  }): void {
    const items = this.menuItems();
    if (items.length === 0) {
      return;
    }

    const active = typeof document !== 'undefined' ? document.activeElement : null;
    let currentIndex = items.findIndex((entry) => entry === active || entry === event.target);
    if (currentIndex === -1) {
      currentIndex = Math.max(0, items.findIndex((entry) => entry.getAttribute('tabindex') === '0'));
    }

    switch (event.key) {
      case 'ArrowDown':
        event.preventDefault();
        this.focusItemAt(currentIndex + 1);
        return;
      case 'ArrowUp':
        event.preventDefault();
        this.focusItemAt(currentIndex - 1);
        return;
      case 'Home':
        event.preventDefault();
        this.focusItemAt(0);
        return;
      case 'End':
        event.preventDefault();
        this.focusItemAt(items.length - 1);
        return;
      case 'Enter':
      case ' ': {
        event.preventDefault();
        const focused = items[currentIndex];
        if (focused) {
          this.activateItem(focused);
        }
        return;
      }
      case 'Escape':
        event.preventDefault();
        event.stopPropagation();
        this.hide(true);
        return;
      case 'Tab':
        this.hide(false);
        return;
      default:
        break;
    }

    if (event.key.length === 1 && !event.ctrlKey && !event.metaKey && !event.altKey) {
      const letter = event.key.toLowerCase();
      for (let offset = 1; offset <= items.length; offset += 1) {
        const candidateIndex = (currentIndex + offset) % items.length;
        const text = (items[candidateIndex]?.textContent ?? '').trim().toLowerCase();
        if (text.startsWith(letter)) {
          event.preventDefault();
          this.focusItemAt(candidateIndex);
          return;
        }
      }
    }
  }

  private activateItem(element: HTMLElement): void {
    const action = element.dataset?.action ?? element.getAttribute?.('data-action');
    if (!action) {
      return;
    }
    this.hide(action !== 'find');
    switch (action) {
      case 'copy':
        this.actions.copySelection(this.selection, 'selection');
        break;
      case 'copy-link':
        if (this.linkHref) {
          this.actions.copySelection(this.linkHref, 'link');
        }
        break;
      case 'find':
        this.actions.findInDocument(this.selection);
        break;
      case 'search':
        this.actions.searchWorkspace(this.selection);
        break;
      case 'copy-table-md':
        if (this.table) {
          const formatted = tableToMarkdown(this.table);
          if (formatted !== '') {
            this.actions.copySelection(formatted, 'table-markdown');
          }
        }
        break;
      case 'copy-table-tsv':
        if (this.table) {
          const formatted = tableToTsv(this.table);
          if (formatted !== '') {
            this.actions.copySelection(formatted, 'table-tsv');
          }
        }
        break;
      case 'markdown':
        this.actions.copyDocumentAsMarkdown();
        break;
      default:
        break;
    }
  }

  private menuItems(): HTMLElement[] {
    return [...this.menu.querySelectorAll<HTMLElement>('[role="menuitem"]')];
  }

  private focusItemAt(index: number): void {
    const items = this.menuItems();
    if (items.length === 0) {
      return;
    }
    const normalized = ((index % items.length) + items.length) % items.length;
    for (let i = 0; i < items.length; i += 1) {
      items[i]?.setAttribute('tabindex', i === normalized ? '0' : '-1');
    }
    focusSafely(items[normalized]);
  }

  private resolvePosition(event: MouseEvent, table: HTMLElement | null): { x: number; y: number } {
    if (event.clientX !== 0 || event.clientY !== 0) {
      return { x: event.clientX, y: event.clientY };
    }
    const selection = typeof window !== 'undefined' ? window.getSelection?.() : null;
    if (selection && selection.rangeCount > 0) {
      const rect = selection.getRangeAt(0).getBoundingClientRect();
      if (rect.width > 0 || rect.height > 0) {
        return { x: rect.left, y: rect.bottom + 4 };
      }
    }
    const fallbackRect = (table ?? this.viewport).getBoundingClientRect?.();
    if (fallbackRect) {
      return { x: fallbackRect.left + 12, y: fallbackRect.top + 12 };
    }
    return { x: 8, y: 8 };
  }

  /** Places the menu at the pointer, pulled back inside the window if needed. */
  private show(x: number, y: number): void {
    this.menu.classList.remove('hidden');
    const offsetWidth = this.menu.offsetWidth ?? 0;
    const offsetHeight = this.menu.offsetHeight ?? 0;
    const innerWidth = typeof window !== 'undefined' && typeof window.innerWidth === 'number'
      ? window.innerWidth
      : 1024;
    const innerHeight = typeof window !== 'undefined' && typeof window.innerHeight === 'number'
      ? window.innerHeight
      : 768;
    const left = Math.max(4, Math.min(x, innerWidth - offsetWidth - 4));
    const top = Math.max(4, Math.min(y, innerHeight - offsetHeight - 4));
    this.menu.style.left = `${left}px`;
    this.menu.style.top = `${top}px`;
    this.focusItemAt(0);
  }
}

function findTableFromTarget(target: unknown, scope: HTMLElement): HTMLElement | null {
  const element = toElement(target);
  const table = element?.closest?.('table') ?? null;
  return table && isWithinScope(scope, table) ? table : null;
}

function findTableFromSelection(scope: HTMLElement): HTMLElement | null {
  const anchor = typeof window !== 'undefined' ? window.getSelection?.()?.anchorNode : null;
  if (!anchor || !isWithinScope(scope, anchor)) {
    return null;
  }
  const element = toElement(anchor);
  const table = element?.closest?.('table') ?? null;
  return table && isWithinScope(scope, table) ? table : null;
}

function findExternalLinkFromEvent(event: MouseEvent, scope: HTMLElement): Element | null {
  const path = typeof event.composedPath === 'function' ? event.composedPath() : [];
  for (const node of path) {
    if (isExternalAnchorElement(node, scope)) {
      return node;
    }
  }
  const element = toElement(event.target);
  const anchor = element?.closest?.('a[href], a[xlink\\:href]') ?? null;
  return anchor && isExternalAnchorElement(anchor, scope) ? anchor : null;
}

function isExternalAnchorElement(node: unknown, scope: HTMLElement): node is Element {
  if (!node || typeof node !== 'object') {
    return false;
  }
  const candidate = node as Partial<Element> & { tagName?: string };
  const name = (candidate.localName ?? candidate.tagName ?? '').toLowerCase();
  if (name !== 'a' || typeof candidate.getAttribute !== 'function') {
    return false;
  }
  if (!isWithinScope(scope, candidate as unknown as Node)) {
    return false;
  }
  return isExternalLink(linkTarget(candidate as Pick<Element, 'getAttribute'>));
}

function toElement(node: unknown): HTMLElement | null {
  if (!node || typeof node !== 'object') {
    return null;
  }
  const candidate = node as { nodeType?: number; parentElement?: HTMLElement | null; closest?: unknown };
  if (candidate.nodeType === 1 || typeof candidate.closest === 'function') {
    return candidate as HTMLElement;
  }
  return candidate.parentElement ?? null;
}

function isWithinScope(scope: Pick<Node, 'contains'>, node: unknown): boolean {
  if (typeof scope.contains !== 'function') {
    return true;
  }
  return scope.contains(node as Node);
}

export function readSelection(scope?: Pick<Node, 'contains'>): string {
  const selection = typeof window !== 'undefined' ? window.getSelection?.() : null;
  if (!selection) {
    return '';
  }
  if (scope && typeof scope.contains === 'function') {
    const { anchorNode, focusNode } = selection;
    if (!anchorNode || !scope.contains(anchorNode)) {
      return '';
    }
    if (focusNode && !scope.contains(focusNode)) {
      return '';
    }
  }
  return (selection.toString() ?? '').trim();
}

export function truncate(text: string, limit = LABEL_LIMIT): string {
  const single = text.replaceAll(/\s+/g, ' ').trim();
  return single.length <= limit ? single : `${single.slice(0, limit - 1)}…`;
}

/** Converts a rendered HTML table into a Markdown pipe table. */
export function tableToMarkdown(table: Pick<Element, 'querySelectorAll'>): string {
  const rows = readTableRows(table);
  const header = rows[0];
  if (!header) {
    return '';
  }
  const columnCount = Math.max(0, ...rows.map((row) => row.length));
  if (columnCount === 0) {
    return '';
  }

  const escapeCell = (value: string): string => value.replaceAll('\\', '\\\\').replaceAll('|', '\\|');
  const formatRow = (row: readonly string[]): string => {
    const cells = Array.from({ length: columnCount }, (_, index) => escapeCell(row[index] ?? ''));
    return `| ${cells.join(' | ')} |`;
  };
  const separatorRow = `| ${Array.from({ length: columnCount }, () => '---').join(' | ')} |`;

  const lines = [
    formatRow(header),
    separatorRow,
    ...rows.slice(1).map(formatRow),
  ];
  return `${lines.join('\n')}\n`;
}

// eslint-disable-next-line no-control-regex
const TSV_CONTROL_CHARS_RE = /[\u0000-\u001f\u007f]+/g;
const TSV_FORMULA_TRIGGER_RE = /^["\s]*[=+\-@]/;

/** Neutralizes spreadsheet formula injection and collapses cell whitespace. */
export function sanitizeTsvCell(text: string): string {
  const normalized = text.replace(TSV_CONTROL_CHARS_RE, ' ').replaceAll(/\s+/g, ' ').trim();
  if (TSV_FORMULA_TRIGGER_RE.test(normalized)) {
    return `'${normalized}`;
  }
  return normalized;
}

/** Converts a rendered HTML table into tab-separated values for spreadsheet paste. */
export function tableToTsv(table: Pick<Element, 'querySelectorAll'>): string {
  const rows = readTableRows(table);
  if (rows.length === 0) {
    return '';
  }
  return `${rows.map((row) => row.map(sanitizeTsvCell).join('\t')).join('\n')}\n`;
}

function clampSpan(raw: string | null | undefined): number {
  const parsed = Number.parseInt(raw || '1', 10);
  return Number.isFinite(parsed) ? Math.min(Math.max(1, parsed), MAX_TABLE_SPAN) : 1;
}

function readTableRows(table: Pick<Element, 'querySelectorAll'>): string[][] {
  const grid: string[][] = [];
  let gridWrites = 0;
  let rowIndex = 0;
  for (const row of table.querySelectorAll('tr')) {
    const ownerTable = row.closest?.('table');
    if (ownerTable && ownerTable !== table) {
      continue;
    }
    if (!grid[rowIndex]) {
      grid[rowIndex] = [];
    }
    let colIndex = 0;
    for (const cell of row.querySelectorAll('th, td')) {
      const ownerRow = cell.closest?.('tr');
      if (ownerRow && ownerRow !== row) {
        continue;
      }
      while (grid[rowIndex]![colIndex] !== undefined) {
        colIndex += 1;
      }
      const rawColspan = typeof (cell as Element).getAttribute === 'function'
        ? (cell as Element).getAttribute('colspan')
        : undefined;
      const rawRowspan = typeof (cell as Element).getAttribute === 'function'
        ? (cell as Element).getAttribute('rowspan')
        : undefined;
      const colspan = clampSpan(rawColspan);
      const rowspan = clampSpan(rawRowspan);

      const text = (cell.textContent ?? '').replaceAll(/\s+/g, ' ').trim();
      grid[rowIndex]![colIndex] = text;
      gridWrites += 1;
      if (gridWrites > MAX_TABLE_GRID_CELLS) {
        return [];
      }

      for (let r = rowIndex; r < rowIndex + rowspan; r += 1) {
        if (!grid[r]) {
          grid[r] = [];
        }
        for (let c = colIndex; c < colIndex + colspan; c += 1) {
          if (r === rowIndex && c === colIndex) {
            continue;
          }
          gridWrites += 1;
          if (gridWrites > MAX_TABLE_GRID_CELLS) {
            return [];
          }
          grid[r]![c] = '';
        }
      }
      colIndex += 1;
    }
    rowIndex += 1;
  }
  for (const r of grid) {
    for (let c = 0; c < r.length; c += 1) {
      if (r[c] === undefined) {
        r[c] = '';
      }
    }
  }
  return grid.filter((r) => r.length > 0);
}

function item(action: string, label: string): HTMLElement {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'context-menu-item';
  button.setAttribute('role', 'menuitem');
  button.setAttribute('tabindex', '-1');
  button.dataset.action = action;
  button.textContent = label;
  return button;
}

function separator(): HTMLElement {
  const line = document.createElement('div');
  line.className = 'context-menu-separator';
  line.setAttribute('role', 'separator');
  return line;
}
