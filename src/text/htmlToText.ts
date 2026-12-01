/**
 * Turns the HTML mammoth produces into the line-oriented text the diff editor
 * compares. Kept free of Node and VS Code imports so the unit tests exercise the
 * real functions rather than copies of them.
 *
 * Two callers read this text: the diff editor, and the language model tool. The
 * rules below are shared, because both want structure without noise.
 *
 * Most of them exist to keep a diff readable. Word rewrites a DOCX wholesale on
 * every save, so a representation that shifts when the document did not turns
 * each revision into a full rewrite:
 *
 * - one line per block, so a changed paragraph is one changed line;
 * - one line per table row, so an edited cell does not move the rest;
 * - ordered items are all `1.`, which Markdown still renders as 1, 2, 3 and
 *   which keeps inserting an item from renumbering every item after it;
 * - images collapse to a digest of their bytes, because the base64 mammoth
 *   inlines is megabytes of churn no reader can compare;
 * - runs of whitespace collapse, because Word moves them around freely.
 *
 * The diff editor alone also asks for `forDiff`, which labels images with
 * their type and size and stacks table rows too wide to read on one line.
 *
 * What the document says is written as text, never as syntax: a paragraph
 * that begins with "#" is not a heading, "2*3*4" has no italics, and
 * "List<String>" is not an HTML tag. Escapes are added only where a character
 * could be read as Markdown, so ordinary prose, file_names and "2 < 3" stay as
 * they are.
 */

import { fingerprintText } from './fingerprint';
import { decodeEntities } from './xmlEntities';

export { decodeEntities } from './xmlEntities';

type Attributes = Record<string, string>;

interface ElementNode {
  readonly type: 'element';
  readonly name: string;
  readonly attributes: Attributes;
  readonly children: DocumentNode[];
}

interface TextNode {
  readonly type: 'text';
  readonly value: string;
}

export type DocumentNode = ElementNode | TextNode;

const VOID_ELEMENTS = new Set(['area', 'br', 'col', 'hr', 'img', 'input', 'link', 'meta', 'wbr']);

/** Elements that start their own line rather than flowing into the current one. */
const BLOCK_ELEMENTS = new Set([
  'blockquote', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6',
  'ol', 'p', 'section', 'table', 'ul',
]);

/**
 * Elements HTML closes implicitly when a sibling opens, so an unclosed tag does
 * not swallow everything after it. mammoth closes its own tags, but a parser
 * that mis-nests on one stray tag would mis-render the whole rest of a document.
 */
const CLOSED_BY_OPENING: Record<string, ReadonlySet<string>> = {
  li: new Set(['li', 'p']),
  p: new Set(['p']),
  td: new Set(['p', 'td', 'th']),
  th: new Set(['p', 'td', 'th']),
  tr: new Set(['p', 'td', 'th', 'tr']),
};

const HEADING_LEVELS: Record<string, number> = {
  h1: 1, h2: 2, h3: 3, h4: 4, h5: 5, h6: 6,
};

export interface TextOptions {
  /**
   * Write every ordered item as `1.`. Markdown still renders 1, 2, 3, and a
   * list renumbered by an insertion stays a one-line diff. Turn it off where the
   * numbers themselves are the information a reader needs.
   */
  readonly stableOrderedNumbers?: boolean;
  /**
   * Shape the text for the diff editor rather than for reading or export. An
   * image carries its type and size beside a short digest, so a reviewer can
   * tell what changed, and a table row too wide to read on one line puts each
   * cell on a line of its own. Every other caller leaves this off, and its text
   * is exactly what it was without the option.
   */
  readonly forDiff?: boolean;
}

interface RenderContext {
  readonly options: Required<TextOptions>;
  /** Prefix repeated on every line inside a blockquote. */
  readonly quote: string;
  /** Leading whitespace for content nested under a list item. */
  readonly indent: string;
  /** Inside a list, where a blank line between blocks would break the list up. */
  readonly tight: boolean;
  readonly tableBudget: { cellsRemaining: number };
}

const MAX_OUTPUT_CHARACTERS = 4 * 1024 * 1024;
const TEXT_TRUNCATION_NOTICE = '[text truncated: safety limit reached]';

class LineWriter {
  private readonly lines: string[] = [];
  private characters = 0;
  public truncated = false;

  public get remainingCharacters(): number {
    return MAX_OUTPUT_CHARACTERS - TEXT_TRUNCATION_NOTICE.length - 2 - this.characters;
  }

  public push(line: string): void {
    if (this.truncated) {return;}
    const trimmed = line.trimEnd();
    const remaining = this.remainingCharacters;
    if (trimmed.length + 1 > remaining) {
      this.lines.push(trimmed.slice(0, Math.max(0, remaining - 1)));
      this.truncated = true;
      return;
    }
    this.lines.push(trimmed);
    this.characters += trimmed.length + 1;
  }

  /** Separates two blocks, without opening the document or doubling up. */
  public blank(context: RenderContext): void {
    if (context.tight || this.lines.length === 0) {
      return;
    }
    if (this.lines[this.lines.length - 1] !== '') {
      this.push('');
    }
  }

  public toString(): string {
    while (this.lines.length > 0 && this.lines[this.lines.length - 1] === '') {
      this.lines.pop();
    }
    if (this.truncated) {return `${this.lines.join('\n')}\n${TEXT_TRUNCATION_NOTICE}\n`;}
    return this.lines.length === 0 ? '' : `${this.lines.join('\n')}\n`;
  }
}

export function htmlToText(html: string, options: TextOptions = {}): string {
  const writer = new LineWriter();
  renderBlocks(parseHtml(html), writer, {
    quote: '',
    indent: '',
    tight: false,
    options: {
      stableOrderedNumbers: options.stableOrderedNumbers ?? true,
      forDiff: options.forDiff ?? false,
    },
    tableBudget: { cellsRemaining: MAX_TABLE_CELLS },
  });
  return writer.toString();
}

/* --------------------------------------------------------------------------
 * Parsing
 * ----------------------------------------------------------------------- */

/**
 * The deepest element the parser keeps. Far deeper than anything mammoth
 * writes for a real document, and shallow enough that the renderers, a few
 * frames per level, stay well inside the stack.
 */
export const MAX_NESTING_DEPTH = 128;

/**
 * A tolerant parser for the small, well-formed subset of HTML mammoth emits.
 * An element it does not know is kept and recursed into rather than dropped.
 */
export function parseHtml(html: string): DocumentNode[] {
  const root: ElementNode = { type: 'element', name: '#root', attributes: {}, children: [] };
  const stack: ElementNode[] = [root];
  /**
   * Elements opened past {@link MAX_NESTING_DEPTH}, by name. They are left out
   * of the tree and what they hold goes to the deepest element kept, so the
   * text survives and the renderers, which recurse, cannot run out of stack.
   */
  const flattened: string[] = [];
  const flattenedCount = new Map<string, number>();
  let index = 0;

  while (index < html.length) {
    const next = html.indexOf('<', index);
    if (next === -1) {
      appendText(stack, html.slice(index));
      break;
    }
    if (next > index) {
      appendText(stack, html.slice(index, next));
    }

    if (html.startsWith('<!--', next)) {
      const end = html.indexOf('-->', next);
      index = end === -1 ? html.length : end + 3;
      continue;
    }
    if (html.startsWith('<!', next) || html.startsWith('<?', next)) {
      const end = html.indexOf('>', next);
      index = end === -1 ? html.length : end + 1;
      continue;
    }

    const tag = readTag(html, next);
    if (!tag) {
      // A bare "<" in the text, not the start of a tag.
      appendText(stack, '<');
      index = next + 1;
      continue;
    }
    index = tag.end;

    if (tag.closing) {
      if ((flattenedCount.get(tag.name) ?? 0) > 0) {
        // Each flattened name is popped once, so this stays linear overall.
        let popped: string | undefined;
        do {
          popped = flattened.pop();
          if (popped !== undefined) {flattenedCount.set(popped, (flattenedCount.get(popped) ?? 1) - 1);}
        } while (popped !== undefined && popped !== tag.name);
      } else {
        // Closing a kept element closes everything flattened inside it.
        flattened.length = 0;
        flattenedCount.clear();
        closeElement(stack, tag.name);
      }
      continue;
    }

    const container = !tag.selfClosing && !VOID_ELEMENTS.has(tag.name);
    if (flattened.length > 0 || (container && stack.length > MAX_NESTING_DEPTH)) {
      if (container) {
        flattened.push(tag.name);
        flattenedCount.set(tag.name, (flattenedCount.get(tag.name) ?? 0) + 1);
        continue;
      }
    } else {
      closeImplicitly(stack, tag.name);
    }
    const element: ElementNode = {
      type: 'element',
      name: tag.name,
      attributes: tag.attributes,
      children: [],
    };
    stack[stack.length - 1]?.children.push(element);
    if (container) {
      stack.push(element);
    }
  }

  return root.children;
}

interface ParsedTag {
  readonly name: string;
  readonly attributes: Attributes;
  readonly closing: boolean;
  readonly selfClosing: boolean;
  readonly end: number;
}

function readTag(html: string, start: number): ParsedTag | undefined {
  let index = start + 1;
  const closing = html[index] === '/';
  if (closing) {
    index += 1;
  }

  const nameStart = index;
  while (index < html.length && /[a-zA-Z0-9:_-]/.test(html[index] ?? '')) {
    index += 1;
  }
  if (index === nameStart) {
    return undefined;
  }
  const name = html.slice(nameStart, index).toLowerCase();
  const attributes: Attributes = {};

  while (index < html.length) {
    while (index < html.length && /\s/.test(html[index] ?? '')) {
      index += 1;
    }
    const character = html[index];
    if (character === undefined) {
      break;
    }
    if (character === '>') {
      return { name, attributes, closing, selfClosing: false, end: index + 1 };
    }
    if (character === '/' && html[index + 1] === '>') {
      return { name, attributes, closing, selfClosing: true, end: index + 2 };
    }

    const attributeStart = index;
    while (index < html.length && !/[\s=>/]/.test(html[index] ?? '')) {
      index += 1;
    }
    if (index === attributeStart) {
      // Nothing was consumed, so skip the character rather than stalling here.
      index += 1;
      continue;
    }
    const attributeName = html.slice(attributeStart, index).toLowerCase();

    while (index < html.length && /\s/.test(html[index] ?? '')) {
      index += 1;
    }
    if (html[index] !== '=') {
      attributes[attributeName] = '';
      continue;
    }
    index += 1;
    while (index < html.length && /\s/.test(html[index] ?? '')) {
      index += 1;
    }

    const quote = html[index];
    if (quote === '"' || quote === "'") {
      index += 1;
      const closingQuote = html.indexOf(quote, index);
      const valueEnd = closingQuote === -1 ? html.length : closingQuote;
      attributes[attributeName] = decodeEntities(html.slice(index, valueEnd));
      index = valueEnd + 1;
    } else {
      const valueStart = index;
      while (index < html.length && !/[\s>]/.test(html[index] ?? '')) {
        index += 1;
      }
      attributes[attributeName] = decodeEntities(html.slice(valueStart, index));
    }
  }

  return { name, attributes, closing, selfClosing: false, end: index };
}

function appendText(stack: ElementNode[], raw: string): void {
  if (raw === '') {
    return;
  }
  stack[stack.length - 1]?.children.push({ type: 'text', value: decodeEntities(raw) });
}

/** Closes whatever the element about to open ends by existing. */
function closeImplicitly(stack: ElementNode[], opening: string): void {
  const closes = CLOSED_BY_OPENING[opening];
  if (!closes) {
    return;
  }
  while (stack.length > 1 && closes.has(stack[stack.length - 1]?.name ?? '')) {
    stack.pop();
  }
}

/**
 * Closes the nearest open element with this name. A stray closing tag whose
 * element was never opened is ignored rather than unwinding the whole stack.
 */
function closeElement(stack: ElementNode[], name: string): void {
  for (let depth = stack.length - 1; depth > 0; depth -= 1) {
    if (stack[depth]?.name === name) {
      stack.length = depth;
      return;
    }
  }
}

/* --------------------------------------------------------------------------
 * Rendering
 * ----------------------------------------------------------------------- */

function renderBlocks(
  nodes: readonly DocumentNode[],
  writer: LineWriter,
  context: RenderContext,
): void {
  let inlineRun: DocumentNode[] = [];

  const flush = (): void => {
    if (inlineRun.length === 0) {
      return;
    }
    const pending = inlineRun;
    inlineRun = [];
    writeParagraph(renderInline(pending, inlineContext(context)), writer, context);
  };

  for (const node of nodes) {
    if (writer.truncated) {break;}
    if (!isBlock(node)) {
      inlineRun.push(node);
      continue;
    }
    flush();
    renderBlock(node, writer, context);
  }
  flush();
}

function renderBlock(node: ElementNode, writer: LineWriter, context: RenderContext): void {
  const level = HEADING_LEVELS[node.name];
  if (level !== undefined) {
    const heading = escapeClosingHashes(normalizeInline(
      renderInline(node.children, inlineContext(context)).replaceAll('\n', ' '),
    ));
    if (heading !== '') {
      writer.blank(context);
      writer.push(`${context.quote}${context.indent}${'#'.repeat(level)} ${heading}`);
      writer.blank(context);
    }
    return;
  }

  switch (node.name) {
    case 'p':
      writeParagraph(renderInline(node.children, inlineContext(context)), writer, context);
      return;
    case 'ul':
    case 'ol':
      renderList(node, writer, context);
      return;
    case 'table':
      renderTable(node, writer, context);
      return;
    case 'blockquote':
      writer.blank(context);
      renderBlocks(node.children, writer, { ...context, quote: `${context.quote}> ` });
      writer.blank(context);
      return;
    default:
      renderBlocks(node.children, writer, context);
  }
}

/** Writes one block of inline content, split where a <br> asked for it. */
function writeParagraph(inline: string, writer: LineWriter, context: RenderContext): void {
  const lines = inline.split('\n').map(normalizeInline).filter((line) => line !== '');
  if (lines.length === 0) {
    // Word documents are full of empty paragraphs whose count changes with every
    // edit. Dropping them keeps that out of the diff.
    return;
  }
  writer.blank(context);
  for (const line of lines) {
    if (writer.truncated) {break;}
    writer.push(`${context.quote}${context.indent}${escapeLineStart(line)}`);
  }
  writer.blank(context);
}

function renderList(node: ElementNode, writer: LineWriter, context: RenderContext): void {
  const items = node.children.filter(
    (child): child is ElementNode => child.type === 'element' && child.name === 'li',
  );
  if (items.length === 0) {
    return;
  }

  writer.blank(context);
  const ordered = node.name === 'ol';
  const stable = context.options.stableOrderedNumbers;
  let position = 0;
  for (const item of items) {
    if (writer.truncated) {break;}
    position += 1;
    const marker = ordered ? `${stable ? 1 : position}.` : '-';
    renderListItem(item, writer, { ...context, tight: true }, marker);
  }
  writer.blank({ ...context, tight: false });
}

function renderListItem(
  item: ElementNode,
  writer: LineWriter,
  context: RenderContext,
  marker: string,
): void {
  const inline: DocumentNode[] = [];
  const blocks: ElementNode[] = [];
  for (const child of item.children) {
    if (isBlock(child)) {
      blocks.push(child);
    } else {
      inline.push(child);
    }
  }

  const inlineOptions = inlineContext(context);
  let text = normalizeInline(renderInline(inline, inlineOptions).replaceAll('\n', ' '));
  if (text === '' && blocks[0]?.name === 'p') {
    // mammoth writes <li><p>text</p></li> when the item holds a styled paragraph.
    text = normalizeInline(renderInline(blocks.shift()?.children ?? [], inlineOptions).replaceAll('\n', ' '));
  }
  writer.push(`${context.quote}${context.indent}${marker} ${escapeLineStart(text)}`);

  if (blocks.length > 0) {
    renderBlocks(blocks, writer, { ...context, indent: `${context.indent}${' '.repeat(marker.length + 1)}` });
  }
}

const MAX_TABLE_ROWS = 10000;
const MAX_TABLE_COLUMNS = 1000;
const MAX_TABLE_CELLS = 100000;

const TABLE_TRUNCATION_NOTICE = '[table truncated: safety limit reached]';

function renderTable(node: ElementNode, writer: LineWriter, context: RenderContext): void {
  const collected = collectRows(node);
  const rows: Array<Array<ElementNode | undefined>> = [];
  let cellsRemaining = context.tableBudget.cellsRemaining;
  let truncated = collected.truncated;
  let columns = 1;
  const activeRowSpans: number[] = [];

  for (const row of collected.rows) {
    if (cellsRemaining <= 0) {
      truncated = true;
      break;
    }
    const planned = planRow(row, Math.min(MAX_TABLE_COLUMNS, cellsRemaining), activeRowSpans);
    rows.push(planned.cells);
    cellsRemaining -= planned.cells.length;
    columns = Math.max(columns, planned.cells.length);
    truncated ||= planned.truncated;
  }
  if (collected.rows.length === 0) {return;}

  const available = context.tableBudget.cellsRemaining;
  if (available < 3) {
    writeParagraph(TABLE_TRUNCATION_NOTICE, writer, context);
    return;
  }
  // Budget the actual rectangle, not just source cells: padding, separator and
  // a possible notice all occupy columns. Reserve it before rendering nested tables.
  const outputColumns = Math.min(columns, Math.floor(available / 3));
  truncated ||= outputColumns < columns;
  let rowLimit = Math.floor(available / outputColumns) - 1;
  truncated ||= rows.length > rowLimit;
  if (truncated) {rowLimit -= 1;}
  const outputRows = rows.slice(0, rowLimit);
  context.tableBudget.cellsRemaining -= (outputRows.length + 1 + (truncated ? 1 : 0)) * outputColumns;
  const prefix = context.quote + context.indent;

  writer.blank(context);
  for (let index = 0; index < outputRows.length; index += 1) {
    if (writer.truncated) {break;}
    const cells: string[] = [];
    const row = outputRows[index] ?? [];
    let characters = prefix.length + outputColumns * 3 + 1;
    for (const cell of row.slice(0, outputColumns)) {
      if (characters + 1 > writer.remainingCharacters) {break;}
      const text = cell ? renderCell(cell, context) : '';
      cells.push(text);
      characters += text.length;
    }
    const line = prefix + formatRow(cells, outputColumns);
    if (context.options.forDiff && outputColumns > 1 && line.length > DIFF_ROW_WIDTH) {
      writeStackedRow(cells, outputColumns, prefix, writer);
    } else {
      writer.push(line);
    }
    if (index === 0) {writer.push(prefix + formatRow([], outputColumns, '---'));}
  }
  if (truncated && !writer.truncated) {
    writer.push(prefix + formatRow([TABLE_TRUNCATION_NOTICE], outputColumns));
  }
  writer.blank({ ...context, tight: false });
}

function collectRows(node: ElementNode): { rows: ElementNode[]; truncated: boolean } {
  const rows: ElementNode[] = [];
  const pending: ElementNode[] = [];
  for (let index = node.children.length - 1; index >= 0; index -= 1) {
    const child = node.children[index];
    if (child?.type === 'element') {pending.push(child);}
  }

  while (pending.length > 0) {
    const current = pending.pop();
    if (!current) {continue;}
    if (current.name === 'tr') {
      if (rows.length >= MAX_TABLE_ROWS) {
        return { rows, truncated: true };
      }
      rows.push(current);
    } else if (current.name !== 'table') {
      // A nested table belongs to its own cell, not to this table's rows.
      for (let index = current.children.length - 1; index >= 0; index -= 1) {
        const child = current.children[index];
        if (child?.type === 'element') {pending.push(child);}
      }
    }
  }
  return { rows, truncated: false };
}

function planRow(
  row: ElementNode,
  maxCells: number,
  activeRowSpans: number[],
): { cells: Array<ElementNode | undefined>; truncated: boolean } {
  const cells: Array<ElementNode | undefined> = [];
  let truncated = false;

  const consumeOccupiedColumns = (): void => {
    while (cells.length < activeRowSpans.length && (activeRowSpans[cells.length] ?? 0) > 0) {
      if (cells.length >= maxCells) {
        truncated = true;
        break;
      }
      activeRowSpans[cells.length] = (activeRowSpans[cells.length] ?? 0) - 1;
      cells.push(undefined);
    }
  };

  for (const child of row.children) {
    if (child.type !== 'element' || (child.name !== 'td' && child.name !== 'th')) {continue;}
    consumeOccupiedColumns();
    if (cells.length >= maxCells) {
      truncated = true;
      break;
    }
    const parsedColSpan = Number.parseInt(child.attributes.colspan ?? '1', 10);
    const requestedColSpan = parsedColSpan > 0 ? parsedColSpan : 1;
    const colSpan = Math.min(requestedColSpan, MAX_TABLE_COLUMNS, maxCells - cells.length);
    truncated ||= colSpan < requestedColSpan;

    const parsedRowSpan = Number.parseInt(child.attributes.rowspan ?? '1', 10);
    const rowSpan = parsedRowSpan > 0 ? Math.min(parsedRowSpan, MAX_TABLE_ROWS) : 1;

    const startColumn = cells.length;
    cells.push(child);
    // A merged cell still occupies its columns, so the row stays aligned with
    // the rows above and below it.
    for (let extra = 1; extra < colSpan; extra += 1) {cells.push(undefined);}
    for (let offset = 0; offset < colSpan; offset += 1) {
      const column = startColumn + offset;
      const remaining = Math.max(0, (activeRowSpans[column] ?? 0) - 1);
      activeRowSpans[column] = Math.max(remaining, rowSpan - 1);
    }
  }

  let lastActiveColumn = -1;
  for (let column = cells.length; column < activeRowSpans.length; column += 1) {
    if ((activeRowSpans[column] ?? 0) > 0) {
      lastActiveColumn = column;
      activeRowSpans[column] = (activeRowSpans[column] ?? 0) - 1;
    }
  }
  if (lastActiveColumn >= cells.length) {
    const targetLength = Math.min(lastActiveColumn + 1, maxCells);
    if (targetLength <= lastActiveColumn) {truncated = true;}
    while (cells.length < targetLength) {cells.push(undefined);}
  }

  return { cells, truncated };
}
function renderCell(cell: ElementNode, context: RenderContext): string {
  const writer = new LineWriter();
  renderBlocks(cell.children, writer, { ...context, quote: '', indent: '', tight: true });
  const flattened = normalizeInline(writer.toString().replaceAll('\n', ' '));
  return flattened.replaceAll('|', String.raw`\|`);
}

/**
 * The widest table row the diff text keeps on one line. Past it, a reader has
 * to scroll sideways through one long line to find which cell changed.
 */
const DIFF_ROW_WIDTH = 120;

/**
 * Writes one table row as one line per cell: the first at the row's own
 * indentation, the rest indented under it, and the closing bar on the last.
 * Only the row that is too wide changes shape, so an edit to one cell still
 * moves no other row, and the edited cell is a line of its own.
 */
function writeStackedRow(
  cells: readonly string[],
  columns: number,
  prefix: string,
  writer: LineWriter,
): void {
  for (let index = 0; index < columns; index += 1) {
    if (writer.truncated) {break;}
    const lead = index === 0 ? `${prefix}| ` : `${prefix}  | `;
    const close = index === columns - 1 ? ' |' : '';
    writer.push(`${lead}${cells[index] ?? ''}${close}`);
  }
}

function formatRow(cells: readonly string[], columns: number, fill = ''): string {
  const padded: string[] = [];
  for (let index = 0; index < columns; index += 1) {
    padded.push(cells[index] ?? fill);
  }
  return `| ${padded.join(' | ')} |`;
}

interface InlineContext {
  /** Inside a link's own text, where any bracket would end it early. */
  readonly linkText: boolean;
  /** Writing the diff editor's text: see `TextOptions.forDiff`. */
  readonly forDiff: boolean;
}

const PLAIN_TEXT: InlineContext = { linkText: false, forDiff: false };
const DIFF_TEXT: InlineContext = { linkText: false, forDiff: true };

function inlineContext(context: RenderContext): InlineContext {
  return context.options.forDiff ? DIFF_TEXT : PLAIN_TEXT;
}

function renderInline(nodes: readonly DocumentNode[], context: InlineContext = PLAIN_TEXT): string {
  let output = '';
  for (const node of nodes) {
    if (node.type === 'text') {
      output += escapeInline(node.value.replaceAll(/\s+/g, ' '), context);
      continue;
    }
    switch (node.name) {
      case 'br':
        output += '\n';
        break;
      case 'b':
      case 'strong':
        output += emphasize(renderInline(node.children, context), '**');
        break;
      case 'em':
      case 'i':
        output += emphasize(renderInline(node.children, context), '*');
        break;
      case 'del':
      case 's':
      case 'strike':
        output += emphasize(renderInline(node.children, context), '~~');
        break;
      case 'code':
        output += renderCode(node);
        break;
      case 'a':
        // A link inside a link's text cannot be written; its text still can.
        output += context.linkText ? renderInline(node.children, context) : renderAnchor(node, context);
        break;
      case 'img':
        output += context.forDiff ? renderDiffImage(node) : renderImage(node);
        break;
      default:
        output += renderInline(node.children, context);
    }
  }
  return output;
}

function renderAnchor(node: ElementNode, context: InlineContext): string {
  const href = node.attributes.href ?? '';
  // Footnote and bookmark links point back into the document, at an identifier
  // mammoth generated. Showing it would be noise.
  // A target that would run script or a command when the Markdown is opened
  // somewhere that follows links is not written: its text still is.
  if (href === '' || href.startsWith('#') || hasUnsafeScheme(href, false)) {
    return renderInline(node.children, context);
  }
  const label = renderInline(node.children, { ...context, linkText: true }).replaceAll('\n', ' ');
  return `[${label}](${linkDestination(href)})`;
}

/**
 * Schemes a document's link or image may not carry into the Markdown: script,
 * local files, and the editor's own commands. `data:` is let through only for
 * an image, and only for a raster type that cannot hold script.
 */
const UNSAFE_SCHEMES = new Set([
  'javascript', 'vbscript', 'data', 'file', 'command', 'vscode', 'vscode-insiders',
]);
const SAFE_DATA_IMAGE = /^data:image\/(?:png|jpeg|gif|webp|bmp)[;,]/i;

function hasUnsafeScheme(target: string, image: boolean): boolean {
  // The target is judged as a reader would see it once every character
  // reference in it is decoded: Markdown decodes them in a link destination,
  // so a literal `&#106;avascript:` would otherwise pass as a relative path.
  // Browsers ignore control characters and whitespace in a scheme, so
  // `java&#10;script:` is still script: they are dropped before comparing.
  // eslint-disable-next-line no-control-regex
  const compact = decodeTargetReferences(target).replaceAll(/[\u0000- \u007f]+/g, '');
  const scheme = /^([a-z][a-z\d+.-]*):/i.exec(compact)?.[1]?.toLowerCase();
  if (scheme === undefined || !UNSAFE_SCHEMES.has(scheme)) {
    return false;
  }
  return !(image && scheme === 'data' && SAFE_DATA_IMAGE.test(compact));
}

/**
 * Named references that spell a character a scheme, or the separators a
 * reader drops from one, can be made of. Letters and digits have no names;
 * they can only be written as numeric references.
 */
const SCHEME_NAMED_REFERENCES: Readonly<Record<string, string>> = {
  amp: '&',
  colon: ':',
  newline: '\n',
  period: '.',
  plus: '+',
  tab: '\t',
};

/** How many times a target is decoded, so `&amp;#106;` is judged as `j` too. */
const TARGET_DECODE_PASSES = 4;

/**
 * Decodes the character references in a link or image target, more readily
 * than any reader does: numeric ones with or without their semicolon, and
 * names in any case. Decoding too much can only make a target look less safe.
 */
function decodeTargetReferences(target: string): string {
  let decoded = target;
  for (let pass = 0; pass < TARGET_DECODE_PASSES && decoded.includes('&'); pass += 1) {
    const next = decoded.replaceAll(
      /&(?:#([xX])([\da-fA-F]+)|#(\d+)|([A-Za-z][A-Za-z\d]*));?/g,
      (match, hex: string | undefined, hexDigits: string | undefined, decimal: string | undefined, name: string | undefined) => {
        if (name !== undefined) {
          const key = name.toLowerCase();
          return Object.hasOwn(SCHEME_NAMED_REFERENCES, key) ? SCHEME_NAMED_REFERENCES[key] ?? match : match;
        }
        const code = hex === undefined ? Number.parseInt(decimal ?? '', 10) : Number.parseInt(hexDigits ?? '', 16);
        // A reference past the last code point names no character; a reader
        // writes the replacement character instead, which is no scheme either.
        return Number.isSafeInteger(code) && code <= 0x10ffff ? String.fromCodePoint(code) : '�';
      },
    );
    if (next === decoded) {
      break;
    }
    decoded = next;
  }
  return decoded;
}

/**
 * A link target as Markdown accepts it. A line break or another control
 * character would end the link, and the line, early, so those are percent-
 * encoded. A space or a parenthesis would end the link early too, so such a
 * target is written in angle brackets, the form CommonMark keeps for exactly
 * that, with any backslash escaped so it cannot escape the closing bracket.
 * Markdown decodes character references in a target, so an `&` that could
 * begin one is written as `&amp;`: the target a reader follows is then the
 * one {@link hasUnsafeScheme} judged, never a second decoding of it.
 */
function linkDestination(href: string): string {
  // eslint-disable-next-line no-control-regex
  const encoded = href.replaceAll(/[\u0000-\u001f\u007f]/g, (character) =>
    `%${character.charCodeAt(0).toString(16).toUpperCase().padStart(2, '0')}`)
    .replaceAll(/&(?=#|[A-Za-z][A-Za-z\d]*;)/g, '&amp;');
  if (!/[\s<>()\\]/.test(encoded)) {
    return encoded;
  }
  return `<${encoded.replaceAll('\\', '\\\\').replaceAll('<', '%3C').replaceAll('>', '%3E')}>`;
}

/** Code is literal: no escapes inside, and a fence longer than any run of backticks in it. */
function renderCode(node: ElementNode): string {
  const text = textOf(node).replaceAll(/\s+/g, ' ');
  if (text.trim() === '') {
    return text;
  }
  const runs = [...text.matchAll(/`+/g)].map((run) => run[0].length);
  let maxRun = 0;
  for (const len of runs) {
    if (len > maxRun) {
      maxRun = len;
    }
  }
  const fence = '`'.repeat(maxRun + 1);
  const padding = text.startsWith('`') || text.endsWith('`') ? ' ' : '';
  return `${fence}${padding}${text}${padding}${fence}`;
}

function textOf(node: DocumentNode): string {
  return node.type === 'text' ? node.value : node.children.map(textOf).join('');
}

/**
 * Escapes what Markdown could read as syntax in a run of document text,
 * wherever it stands. Each rule escapes as little as it can:
 *
 * - `*`, a backtick and `~` always: each can open emphasis, code or a
 *   strikethrough anywhere, even inside a word;
 * - `_` only at the edge of a word, because inside one it never means
 *   emphasis, and file_names stay readable;
 * - `]` only where a link could follow, before `(` or `[`, and both brackets
 *   anywhere in a link's own text;
 * - `<` only where it could open a tag or an autolink, so "2 < 3" is left be;
 * - `&` only where it could start an entity;
 * - a backslash only before punctuation, the one place it escapes anything.
 */
function escapeInline(text: string, context: InlineContext): string {
  // Most text holds none of these, and is written as it is.
  if (!MAY_NEED_ESCAPE.test(text)) {
    return text;
  }
  const parts: string[] = [];
  let written = 0;
  for (let index = 0; index < text.length; index += 1) {
    if (needsEscape(text, index, context)) {
      parts.push(text.slice(written, index), BACKSLASH);
      written = index;
    }
  }
  parts.push(text.slice(written));
  return parts.join('');
}

/** Every character {@link needsEscape} can escape. */
const MAY_NEED_ESCAPE = /[*`~_[\]<&\\]/;

const BACKSLASH = String.fromCharCode(0x5c);
const ASCII_PUNCTUATION = /[!-/:-@[-`{-~]/;
const ENTITY = /^&(?:#\d{1,7}|#[xX][\da-fA-F]{1,6}|[A-Za-z][A-Za-z\d]{0,31});/;

function needsEscape(text: string, index: number, context: InlineContext): boolean {
  const character = text.charAt(index);
  const previous = text.charAt(index - 1);
  const next = text.charAt(index + 1);
  switch (character) {
    case '*':
    case '`':
    case '~':
      return true;
    case '_':
      return !(isWordCharacter(previous) && isWordCharacter(next));
    case '[':
      return context.linkText;
    case ']':
      return context.linkText || next === '(' || next === '[';
    case '<':
      return /[A-Za-z/!?]/.test(next);
    case '&':
      return ENTITY.test(text.slice(index, index + 40));
    case BACKSLASH:
      return ASCII_PUNCTUATION.test(next);
    default:
      return false;
  }
}

function isWordCharacter(character: string): boolean {
  return /[\p{L}\p{N}]/u.test(character);
}

/**
 * Escapes what would make a line a block of its own: a heading, a quote, a
 * list item, a rule, a setext underline or a reference definition.
 */
const BLOCK_STARTS = [
  /^#{1,6}(?:\s|$)/,
  /^>/,
  /^[-+](?:\s|$)/,
  /^(?:-[ \t]*){3,}$/,
  /^-+[ \t]*$/,
  /^=+[ \t]*$/,
  /^\[[^\]]*\]:/,
];

function escapeLineStart(line: string): string {
  if (BLOCK_STARTS.some((pattern) => pattern.test(line))) {
    return `${BACKSLASH}${line}`;
  }
  const ordered = /^(\d{1,9})([.)])(?:\s|$)/.exec(line);
  if (ordered?.[1]) {
    return `${ordered[1]}${BACKSLASH}${line.slice(ordered[1].length)}`;
  }
  return line;
}

/** A heading ending in " #" or made solely of "#" would lose it: CommonMark reads that as a closing sequence. */
function escapeClosingHashes(heading: string): string {
  return heading.replace(/(^|\s)(#+)$/, (_match, prefix: string, hashes: string) => `${prefix}${BACKSLASH}${hashes}`);
}

/** The longest source kept verbatim, above which it is reduced to a digest. */
const READABLE_SOURCE_LENGTH = 64;

function imageLabel(node: ElementNode): string {
  // One line: a line break in the alt text would end the image, and the line.
  const alt = node.attributes.alt?.replaceAll(/\s+/g, ' ').trim() ?? '';
  return alt === '' ? 'image' : alt.replaceAll(/[[\]\\]/g, (bracket) => `${BACKSLASH}${bracket}`);
}

function renderImage(node: ElementNode): string {
  const source = node.attributes.src ?? '';
  const label = imageLabel(node);
  if (source === '') {
    return `![${label}]`;
  }
  // A source short enough to read is a path or a digest already. Only the
  // base64 of an image inlined into the HTML needs reducing, and its digest is
  // safe to write whatever the source said.
  const isDocumentImageDigest = /^docx-image:[0-9a-f]{64}$/i.test(source);
  if (source.length > READABLE_SOURCE_LENGTH && !isDocumentImageDigest) {
    return `![${label}](image:${fingerprintText(source)})`;
  }
  // A source written as it is must not be one that runs script when followed.
  return hasUnsafeScheme(source, true) ? `![${label}]` : `![${label}](${linkDestination(source)})`;
}

/** Attributes the DOCX converter adds to an image for the diff text only. */
export const DIFF_IMAGE_TYPE_ATTRIBUTE = 'data-showdocx-type';
export const DIFF_IMAGE_SIZE_ATTRIBUTE = 'data-showdocx-size';

/**
 * Enough of the digest to tell two images apart while reading a diff. The
 * full 64 characters say nothing more to a person than these do.
 */
const DIFF_DIGEST_LENGTH = 12;

/**
 * An image in the diff text: a short digest with its type and size as the
 * Markdown title, as in `![Logo](docx-image:1a2b3c4d5e6f "image/png, 12.4 KB")`.
 * A replaced picture then reads as a different kind or size of picture rather
 * than as one opaque hash swapped for another. Anything but a document image
 * digest is written as it would be outside the diff.
 */
function renderDiffImage(node: ElementNode): string {
  const digest = /^docx-image:([0-9a-f]{64})$/i.exec(node.attributes.src ?? '')?.[1];
  if (digest === undefined) {
    return renderImage(node);
  }
  const contentType = node.attributes[DIFF_IMAGE_TYPE_ATTRIBUTE] ?? '';
  const sizeText = node.attributes[DIFF_IMAGE_SIZE_ATTRIBUTE] ?? '';
  const details = [
    // A content type is the package's own text: only a plain MIME type is
    // written, never one that could close the title early.
    /^[\w.+-]+\/[\w.+-]+$/.test(contentType) ? contentType.toLowerCase() : '',
    /^\d{1,15}$/.test(sizeText) ? formatByteSize(Number(sizeText)) : '',
  ].filter((detail) => detail !== '');
  const title = details.length > 0 ? ` "${details.join(', ')}"` : '';
  const shortDigest = digest.slice(0, DIFF_DIGEST_LENGTH).toLowerCase();
  return `![${imageLabel(node)}](docx-image:${shortDigest}${title})`;
}

function formatByteSize(bytes: number): string {
  if (bytes < 1024) {
    return `${bytes} B`;
  }
  const units = ['KB', 'MB', 'GB'];
  let value = bytes / 1024;
  let unit = 0;
  while (value >= 1024 && unit < units.length - 1) {
    value /= 1024;
    unit += 1;
  }
  return `${value.toFixed(1)} ${units[unit]}`;
}

function emphasize(text: string, marker: string): string {
  if (!text.includes('\n')) {
    return emphasizeSegment(text, marker);
  }
  return text
    .split('\n')
    .map((segment) => emphasizeSegment(segment, marker))
    .join('\n');
}

function emphasizeSegment(text: string, marker: string): string {
  const match = /^(\s*)([\s\S]*?)(\s*)$/.exec(text);
  const inner = match?.[2] ?? '';
  if (inner === '') {
    return text;
  }
  return `${match?.[1] ?? ''}${marker}${inner}${marker}${match?.[3] ?? ''}`;
}

function normalizeInline(text: string): string {
  return text.replaceAll(/[^\S\n]+/g, ' ').trim();
}

function isBlock(node: DocumentNode): node is ElementNode {
  return node.type === 'element'
    && (BLOCK_ELEMENTS.has(node.name) || HEADING_LEVELS[node.name] !== undefined);
}
