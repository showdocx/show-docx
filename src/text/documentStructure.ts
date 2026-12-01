import { DOMParser } from '@xmldom/xmldom';
import type {
  DocumentComment,
  DocumentRevision,
  DocumentStructure,
  HeadingStyle,
} from '../../shared/documentTypes';
import { decodeEntities } from './xmlEntities';
import { xmlToLines } from './searchText';
import { DocxPackage, isXmlPartName, loadDocxPackage } from '../docxLoader';
import type { ZipValidationOptions } from '../docxLoader';
import { readHiddenStyleInfo, removeHiddenRuns } from './hiddenText';
import type { HiddenStyleInfo } from './hiddenText';
import {
  propagateXmlnsToTopLevelElements,
  resolveAlternateContent,
  parseOnOff,
  scanCurrentXmlTags,
  W14_NAMESPACE,
  W15_NAMESPACE,
} from './xmlScanner';

export type {
  DocumentComment,
  DocumentRevision,
  DocumentStructure,
  HeadingStyle,
} from '../../shared/documentTypes';

/**
 * The structure a document declares about itself: which paragraphs are
 * headings, and what has been said about the text.
 *
 * Both were previously guessed from the rendered page — headings by matching
 * CSS class names against the English words "heading" and "title", annotations
 * by walking the DOM docx-preview built. Guessing from the render is wrong in
 * both directions and only works in Visual mode. This reads what the document
 * states, so it is right in either mode and in any language.
 */

/**
 * Reads a package's headings, comments and revisions. Given bytes, it opens
 * them itself and inflates only the markup; given a package, it shares that
 * package's validation and decoded parts with its other readers.
 */
export async function readDocumentStructure(
  data: Uint8Array | DocxPackage,
  zipOptions?: ZipValidationOptions,
): Promise<DocumentStructure> {
  const docx = data instanceof DocxPackage
    ? data
    : await loadDocxPackage(data, { ...zipOptions, entryFilter: isXmlPartName });
  const parts = await docx.parts();
  const [styles, body, commentsParts, extended] = await Promise.all([
    readPart(docx, parts.styles),
    readPart(docx, parts.mainDocument),
    Promise.all(parts.comments.map((name) => readPart(docx, name))),
    readPart(docx, parts.commentsExtended),
  ]);
  const hiddenStyles = readHiddenStyleInfo(styles);
  const visibleBody = removeHiddenRuns(resolveAlternateContent(body), hiddenStyles);

  return {
    headingStyles: readHeadingStyles(styles),
    comments: readCommentsFromVisibleBody(commentsParts, extended, hiddenStyles, visibleBody),
    commentOrder: readCommentOrderFromVisibleBody(visibleBody),
    revisions: readRevisionsFromVisibleBody(visibleBody),
  };
}

/* --------------------------------------------------------------------------
 * Headings
 * ----------------------------------------------------------------------- */

interface StyleRecord {
  readonly styleId: string;
  readonly name: string;
  readonly basedOn?: string;
  readonly outlineLevel?: number;
}

/** Word's own names for its heading styles, which it stores in English. */
const BUILT_IN_LEVELS: Record<string, number> = {
  title: 1,
  subtitle: 2,
};

/**
 * The paragraph styles that are headings, and how deep each one is.
 *
 * `w:outlineLvl` is the document's own answer and is preferred (0–8 are heading
 * levels 1–9; 9 explicitly overrides inheritance back to body text). Documents
 * written by anything other than Word often omit it, so the style's `w:name` is
 * the fallback — Word stores the canonical English name there and localizes
 * only what it shows, which is why this works for a document in any language.
 * A style that says neither, but is based on one that does, inherits it.
 */
export interface HeadingStyleStats {
  resolutionSteps: number;
}

export interface CommentAnchorStats {
  activeVisits: number;
  paragraphAttachChecks: number;
  normalizedParagraphs: number;
}

export interface RevisionStats {
  maxActiveDepth: number;
  activeVisits: number;
}

export function readHeadingStyles(stylesXml: string, stats?: HeadingStyleStats): HeadingStyle[] {
  const byId = new Map<string, StyleRecord>();
  const parents: Array<string | undefined> = [];
  let currentStyle: {
    styleId?: string;
    type?: string;
    name?: string;
    basedOn?: string;
    outlineLevel?: number;
  } | undefined;

  if (!stylesXml.includes('style')) {
    return [];
  }
  for (const tag of scanCurrentXmlTags(resolveAlternateContent(stylesXml))) {
    if (tag.closing) {
      if (tag.isWord && tag.localName === 'style') {
        if (currentStyle?.type === 'paragraph' && currentStyle.styleId) {
          byId.set(currentStyle.styleId, {
            styleId: currentStyle.styleId,
            name: currentStyle.name ?? currentStyle.styleId,
            ...(currentStyle.basedOn ? { basedOn: currentStyle.basedOn } : {}),
            ...(currentStyle.outlineLevel !== undefined ? { outlineLevel: currentStyle.outlineLevel } : {}),
          });
        }
        currentStyle = undefined;
      }
      parents.pop();
      continue;
    }

    const parent = parents[parents.length - 1];
    const owner = parents[parents.length - 2];

    if (tag.isWord && tag.localName === 'style') {
      if (!tag.selfClosing) {
        currentStyle = {
          styleId: tag.wordAttr('styleId'),
          // `w:type` is optional, and a style that omits it is a paragraph style.
          type: tag.wordAttr('type') ?? 'paragraph',
        };
      }
    } else if (currentStyle && tag.isWord) {
      if (tag.localName === 'name' && parent === 'style') {
        currentStyle.name = tag.wordAttr('val');
      } else if (tag.localName === 'basedOn' && parent === 'style') {
        currentStyle.basedOn = tag.wordAttr('val');
      } else if (tag.localName === 'outlineLvl' && parent === 'pPr' && owner === 'style') {
        const raw = tag.wordAttr('val')?.trim() ?? '';
        if (/^\d+$/.test(raw)) {
          const outline = Number.parseInt(raw, 10);
          if (Number.isSafeInteger(outline)) {currentStyle.outlineLevel = outline;}
        }
      }
    }

    if (!tag.selfClosing) {
      parents.push(tag.isWord ? tag.localName : undefined);
    }
  }

  const levels = new Map<string, number | undefined>();
  const resolve = (styleId: string): number | undefined => {
    if (levels.has(styleId)) {return levels.get(styleId);}
    const chain: string[] = [];
    const seen = new Set<string>();
    let currentId: string | undefined = styleId;
    let level: number | undefined;

    while (currentId !== undefined) {
      if (stats) {stats.resolutionSteps += 1;}
      if (levels.has(currentId)) {
        level = levels.get(currentId);
        break;
      }
      if (seen.has(currentId)) {break;}
      seen.add(currentId);
      const style = byId.get(currentId);
      if (!style) {break;}

      if (style.outlineLevel !== undefined) {
        level = style.outlineLevel >= 0 && style.outlineLevel <= 8
          ? style.outlineLevel + 1
          : undefined;
        levels.set(currentId, level);
        break;
      }
      const namedLevel = levelFromName(style.name) ?? levelFromName(style.styleId);
      if (namedLevel !== undefined) {
        level = namedLevel;
        levels.set(currentId, level);
        break;
      }
      chain.push(currentId);
      currentId = style.basedOn;
    }

    for (let index = chain.length - 1; index >= 0; index -= 1) {
      const id = chain[index];
      if (id !== undefined) {levels.set(id, level);}
    }
    return level;
  };

  const headings: HeadingStyle[] = [];
  for (const style of byId.values()) {
    const level = resolve(style.styleId);
    if (level !== undefined) {
      headings.push({ styleId: style.styleId, name: style.name, level });
    }
  }
  return headings.sort((left, right) => left.level - right.level
    || left.styleId.localeCompare(right.styleId));
}

export function levelFromName(name: string): number | undefined {
  const normalized = name.trim().toLowerCase();
  const built = BUILT_IN_LEVELS[normalized];
  if (built !== undefined) {
    return built;
  }
  const heading = /^heading\s*([1-9])$/.exec(normalized);
  return heading ? Number.parseInt(heading[1] ?? '', 10) : undefined;
}

/* --------------------------------------------------------------------------
 * Comments and revisions
 * ----------------------------------------------------------------------- */

function readCommentsExtended(extendedXml: string): {
  done: Set<string>;
  parentOf: Map<string, string>;
} {
  const done = new Set<string>();
  const parentOf = new Map<string, string>();
  if (!extendedXml.includes('commentEx')) {
    return { done, parentOf };
  }

  if (!/<!DOCTYPE|<!ENTITY/i.test(extendedXml)) {
    let malformed = false;
    try {
      const parser = new DOMParser({
        onError: () => {malformed = true;},
      });
      const document = parser.parseFromString(extendedXml, 'application/xml');
      if (!malformed && document.documentElement) {
        const elements = document.getElementsByTagName('*');
        for (let index = 0; index < elements.length; index += 1) {
          const element = elements.item(index);
          if (!element || element.localName !== 'commentEx' || element.namespaceURI !== W15_NAMESPACE) {
            continue;
          }
          const paraId = element.getAttributeNS(W15_NAMESPACE, 'paraId') || element.getAttribute('paraId');
          if (!paraId) {continue;}
          const doneAttr = element.getAttributeNS(W15_NAMESPACE, 'done') || element.getAttribute('done');
          if (doneAttr && parseOnOff(doneAttr)) {done.add(paraId);}
          const parent = element.getAttributeNS(W15_NAMESPACE, 'paraIdParent') || element.getAttribute('paraIdParent');
          if (parent) {parentOf.set(paraId, parent);}
        }
        return { done, parentOf };
      }
    } catch {
      // Fall back to fragment scanner for bare XML snippets without root/xmlns declarations.
    }
  }

  for (const tag of scanCurrentXmlTags(extendedXml)) {
    if (tag.closing || !tag.isW15 || tag.localName !== 'commentEx') {continue;}
    const paraId = tag.nsAttr('paraId', W15_NAMESPACE, 'w15');
    if (!paraId) {continue;}
    const doneAttr = tag.nsAttr('done', W15_NAMESPACE, 'w15');
    if (doneAttr && parseOnOff(doneAttr)) {done.add(paraId);}
    const parent = tag.nsAttr('paraIdParent', W15_NAMESPACE, 'w15');
    if (parent) {parentOf.set(paraId, parent);}
  }
  return { done, parentOf };
}

export function readComments(
  commentsXml: string,
  extendedXml: string,
  hiddenStyles?: HiddenStyleInfo,
  documentXml = '',
): DocumentComment[] {
  const visibleBody = documentXml === ''
    ? ''
    : removeHiddenRuns(resolveAlternateContent(documentXml), hiddenStyles);
  return readCommentsFromVisibleBody([commentsXml], extendedXml, hiddenStyles, visibleBody);
}

function readCommentsFromVisibleBody(
  commentsXmlParts: readonly string[],
  extendedXml: string,
  hiddenStyles: HiddenStyleInfo | undefined,
  visibleBody: string,
): DocumentComment[] {
  interface CommentBuilder {
    readonly start: number;
    readonly id: string | undefined;
    readonly author: string;
    readonly initials: string | undefined;
    readonly date: string | undefined;
    readonly inheritedXmlns: ReadonlyMap<string, string>;
    readonly paraIds: string[];
  }
  const MAX_COMMENTS = 10000;
  const MAX_TOTAL_COMMENT_TEXT = 1024 * 1024;
  let commentTextBudget = MAX_TOTAL_COMMENT_TEXT;
  const commentOfParagraph = new Map<string, string>();
  const paraIdsByComment = new Map<string, string[]>();
  const comments: DocumentComment[] = [];

  for (const rawCommentsXml of commentsXmlParts) {
    if (!rawCommentsXml.includes('comment')) {continue;}
    const resolvedCommentsXml = resolveAlternateContent(rawCommentsXml);
    const stack: CommentBuilder[] = [];
    let ignoredDepth = 0;

    for (const tag of scanCurrentXmlTags(resolvedCommentsXml)) {
      if (tag.isWord && tag.localName === 'comment') {
        if (tag.closing) {
          if (ignoredDepth > 0) {
            ignoredDepth -= 1;
            continue;
          }
          const builder = stack.pop();
          if (!builder || builder.id === undefined) {continue;}
          for (const paraId of builder.paraIds) {commentOfParagraph.set(paraId, builder.id);}
          paraIdsByComment.set(builder.id, builder.paraIds);
          let text = '';
          if (commentTextBudget > 0) {
            const rawBlock = resolvedCommentsXml.slice(builder.start, tag.end);
            const block = propagateXmlnsToTopLevelElements(rawBlock, builder.inheritedXmlns);
            text = xmlToLines(block, hiddenStyles).trim().slice(0, commentTextBudget);
            commentTextBudget -= text.length;
          }
          comments.push({
            id: builder.id,
            author: builder.author,
            initials: builder.initials,
            date: builder.date,
            text,
          });
        } else if (!tag.selfClosing) {
          // A comment never holds another. One written inside another stays
          // part of the outer one's text rather than being read again on its
          // own: each level of nesting used to repeat everything inside it.
          if (ignoredDepth > 0 || stack.length > 0 || comments.length >= MAX_COMMENTS) {
            ignoredDepth += 1;
          } else {
            stack.push({
              start: tag.start,
              id: tag.wordAttr('id'),
              author: tag.wordAttr('author') ?? 'Unknown',
              initials: tag.wordAttr('initials'),
              date: tag.wordAttr('date'),
              inheritedXmlns: tag.activeBindings(),
              paraIds: [],
            });
          }
        }
        continue;
      }
      if (!tag.closing && ignoredDepth === 0) {
        const paraId = tag.nsAttr('paraId', W14_NAMESPACE, 'w14');
        const current = stack[stack.length - 1];
        if (paraId && current) {current.paraIds.push(paraId);}
      }
    }
  }

  if (comments.length === 0) {
    return [];
  }
  const anchors = visibleBody === ''
    ? undefined
    : readCommentAnchorsFromVisibleBody(visibleBody);
  const { done, parentOf } = readCommentsExtended(extendedXml);

  return comments.map((comment) => {
    const paraIds = paraIdsByComment.get(comment.id) ?? [];
    const resolved = paraIds.some((paraId) => done.has(paraId));
    const parentParagraph = paraIds
      .map((paraId) => parentOf.get(paraId))
      .find((parent) => parent !== undefined);
    const replyTo = parentParagraph ? commentOfParagraph.get(parentParagraph) : undefined;
    const validReplyTo = replyTo !== undefined && replyTo !== comment.id ? replyTo : undefined;
    const anchorText = anchors?.get(comment.id)
      ?? (validReplyTo !== undefined ? anchors?.get(validReplyTo) : undefined);
    return {
      ...comment,
      ...(anchorText !== undefined ? { anchorText } : {}),
      ...(resolved ? { resolved } : {}),
      ...(validReplyTo !== undefined ? { replyTo: validReplyTo } : {}),
    };
  });
}

/**
 * The visible body text each comment is anchored on.
 *
 * For a comment that spans a range (`w:commentRangeStart` .. `w:commentRangeEnd`),
 * this is the visible text inside that range. For a point comment (or a range
 * that holds no visible text of its own), this falls back to the visible text
 * of the `<w:p>` paragraph containing the comment start or reference.
 */
export function readCommentAnchors(
  documentXml: string,
  hiddenStyles?: HiddenStyleInfo,
  stats?: CommentAnchorStats,
): Map<string, string> {
  const visibleBody = removeHiddenRuns(resolveAlternateContent(documentXml), hiddenStyles);
  return readCommentAnchorsFromVisibleBody(visibleBody, stats);
}

function readCommentAnchorsFromVisibleBody(
  visibleBody: string,
  stats?: CommentAnchorStats,
): Map<string, string> {
  interface ParagraphRecord {
    text: string;
  }

  interface CommentAnchorBuilder {
    rangeText: string;
    active: boolean;
    hasRange: boolean;
    rangeComplete: boolean;
    /** The break {@link appendText} last saw for this comment; see `breakCount`. */
    breaksSeen: number;
    readonly paragraphs: ParagraphRecord[];
  }

  if (!visibleBody.includes('commentRangeStart') && !visibleBody.includes('commentReference')) {
    return new Map();
  }
  const MAX_COMMENT_ANCHORS = 10000;
  const MAX_PARAGRAPH_TEXT = 64 * 1024;
  const MAX_TOTAL_ANCHOR_TEXT = 1024 * 1024;
  const builders = new Map<string, CommentAnchorBuilder>();
  const active: CommentAnchorBuilder[] = [];
  const paragraphs: ParagraphRecord[] = [];
  const textElements: string[] = [];
  let cursor = 0;
  let fallbackDepth = 0;
  let fieldDepth = 0;
  let delDepth = 0;
  let totalText = 0;
  /**
   * Counts the tabs, breaks and paragraph ends seen so far. A comment takes
   * the space they stand for when its next text arrives, so a break costs
   * nothing however many comments are open: going through every open comment
   * at each of a few million `<w:tab/>` elements would stall the reader.
   */
  let breakCount = 0;

  const getOrCreateBuilder = (id: string): CommentAnchorBuilder | undefined => {
    const existing = builders.get(id);
    if (existing) {
      return existing;
    }
    if (builders.size >= MAX_COMMENT_ANCHORS) {
      return undefined;
    }
    const created: CommentAnchorBuilder = {
      rangeText: '',
      active: false,
      hasRange: false,
      rangeComplete: false,
      breaksSeen: 0,
      paragraphs: [],
    };
    builders.set(id, created);
    return created;
  };

  const attachCurrentParagraph = (builder: CommentAnchorBuilder): void => {
    const currentParagraph = paragraphs[paragraphs.length - 1];
    // Only the last one is compared: searching the whole list made a comment
    // referenced from many paragraphs quadratic. A paragraph listed twice,
    // around a nested one, changes nothing, as the first with text is used.
    if (currentParagraph) {
      if (stats) {stats.paragraphAttachChecks += 1;}
      if (builder.paragraphs[builder.paragraphs.length - 1] !== currentParagraph) {
        builder.paragraphs.push(currentParagraph);
      }
    }
  };

  const appendText = (rawSlice: string): void => {
    if (
      rawSlice === ''
      || fallbackDepth > 0
      || fieldDepth > 0
      || delDepth > 0
    ) {
      return;
    }
    const textElement = textElements[textElements.length - 1];
    if (textElement !== 't') {
      return;
    }
    const value = decodeXmlTextSlice(rawSlice);
    if (value === '') {return;}

    const currentParagraph = paragraphs[paragraphs.length - 1];
    if (currentParagraph && currentParagraph.text.length < MAX_PARAGRAPH_TEXT) {
      currentParagraph.text += value.slice(0, MAX_PARAGRAPH_TEXT - currentParagraph.text.length);
    }

    for (const comment of active) {
      if (stats) {stats.activeVisits += 1;}
      if (totalText >= MAX_TOTAL_ANCHOR_TEXT) {
        break;
      }
      const separator = comment.breaksSeen !== breakCount
        && comment.rangeText !== ''
        && !comment.rangeText.endsWith(' ')
        ? ' '
        : '';
      comment.breaksSeen = breakCount;
      const addition = (separator + value).slice(0, MAX_TOTAL_ANCHOR_TEXT - totalText);
      comment.rangeText += addition;
      totalText += addition.length;
    }
  };

  const appendSpace = (includeParagraph: boolean): void => {
    if (fallbackDepth > 0 || fieldDepth > 0 || delDepth > 0) {
      return;
    }
    if (includeParagraph) {
      const currentParagraph = paragraphs[paragraphs.length - 1];
      if (
        currentParagraph
        && currentParagraph.text !== ''
        && !currentParagraph.text.endsWith(' ')
        && currentParagraph.text.length < MAX_PARAGRAPH_TEXT
      ) {
        currentParagraph.text += ' ';
      }
    }
    breakCount += 1;
  };

  for (const tag of scanCurrentXmlTags(visibleBody)) {
    appendText(visibleBody.slice(cursor, tag.start));
    cursor = tag.end;

    if (tag.isMc && tag.localName === 'Fallback') {
      fallbackDepth = Math.max(0, fallbackDepth + (tag.closing ? -1 : tag.selfClosing ? 0 : 1));
      continue;
    }
    if (!tag.isWord) {continue;}

    if (tag.localName === 'p') {
      if (tag.closing) {
        paragraphs.pop();
        appendSpace(false);
      } else if (!tag.selfClosing) {
        paragraphs.push({ text: '' });
      }
      continue;
    }

    if (!tag.closing && tag.localName === 'commentRangeStart') {
      const id = tag.wordAttr('id');
      if (id !== undefined) {
        const builder = getOrCreateBuilder(id);
        if (builder) {
          attachCurrentParagraph(builder);
          if (!builder.hasRange) {
            builder.hasRange = true;
            builder.active = true;
            active.push(builder);
          }
        }
      }
      continue;
    }

    if (!tag.closing && tag.localName === 'commentRangeEnd') {
      const id = tag.wordAttr('id');
      if (id !== undefined) {
        const builder = builders.get(id);
        if (builder?.active) {
          builder.active = false;
          builder.rangeComplete = true;
          const index = active.indexOf(builder);
          if (index >= 0) {
            active.splice(index, 1);
          }
        }
      }
      continue;
    }

    if (!tag.closing && tag.localName === 'commentReference') {
      const id = tag.wordAttr('id');
      if (id !== undefined) {
        const builder = getOrCreateBuilder(id);
        if (builder) {
          attachCurrentParagraph(builder);
        }
      }
      continue;
    }

    if (tag.localName === 'instrText' || tag.localName === 'delInstrText' || tag.localName === 'fldData') {
      fieldDepth = Math.max(0, fieldDepth + (tag.closing ? -1 : tag.selfClosing ? 0 : 1));
    } else if (tag.localName === 'del' || tag.localName === 'moveFrom') {
      delDepth = Math.max(0, delDepth + (tag.closing ? -1 : tag.selfClosing ? 0 : 1));
    } else if (tag.localName === 't' || tag.localName === 'delText') {
      if (tag.closing) {textElements.pop();}
      else if (!tag.selfClosing) {textElements.push(tag.localName);}
    } else if (!tag.closing && (tag.localName === 'tab' || tag.localName === 'br' || tag.localName === 'cr')) {
      appendSpace(true);
    }
  }

  appendText(visibleBody.slice(cursor));

  // Many comments can fall back on one paragraph, so its text is normalized
  // once, and fallbacks count against the same total as ranges: ten thousand
  // copies of one long paragraph would otherwise be hundreds of megabytes.
  const normalizedParagraphs = new Map<ParagraphRecord, string>();
  const normalizedText = (paragraph: ParagraphRecord): string => {
    let normalized = normalizedParagraphs.get(paragraph);
    if (normalized === undefined) {
      if (stats) {stats.normalizedParagraphs += 1;}
      normalized = paragraph.text.replaceAll(/\s+/g, ' ').trim();
      normalizedParagraphs.set(paragraph, normalized);
    }
    return normalized;
  };
  const anchors = new Map<string, string>();
  let anchorBudget = MAX_TOTAL_ANCHOR_TEXT;
  for (const [id, builder] of builders) {
    if (anchorBudget <= 0) {
      break;
    }
    let anchor = builder.rangeComplete
      ? builder.rangeText.replaceAll(/\s+/g, ' ').trim()
      : '';
    if (anchor === '') {
      for (const paragraph of builder.paragraphs) {
        anchor = normalizedText(paragraph);
        if (anchor !== '') {
          break;
        }
      }
    }
    if (anchor !== '') {
      const bounded = anchor.slice(0, anchorBudget);
      anchors.set(id, bounded);
      anchorBudget -= bounded.length;
    }
  }
  return anchors;
}

/**
 * Comment ids in the order the body anchors them, which is reading order. A
 * comment is anchored where its range starts, or at its reference when it has
 * no range — a comment on a point rather than on a stretch of text.
 */
export function readCommentOrder(documentXml: string): string[] {
  return readCommentOrderFromVisibleBody(resolveAlternateContent(documentXml));
}

function readCommentOrderFromVisibleBody(visibleBody: string): string[] {
  const order: string[] = [];
  if (!visibleBody.includes('commentRangeStart') && !visibleBody.includes('commentReference')) {
    return order;
  }
  const seen = new Set<string>();
  for (const tag of scanCurrentXmlTags(visibleBody)) {
    if (
      tag.closing
      || !tag.isWord
      || (tag.localName !== 'commentRangeStart' && tag.localName !== 'commentReference')
    ) {
      continue;
    }
    const id = tag.wordAttr('id');
    if (id !== undefined && !seen.has(id)) {
      seen.add(id);
      order.push(id);
    }
  }
  return order;
}

/**
 * Tracked insertions and deletions, with who made them.
 *
 * Read from the body rather than from the render, so they are listed in Text
 * mode too — where mammoth drops deletions entirely and the panel was empty.
 *
 * Each `w:ins` and `w:del` element is read on its own, in the order it opens.
 * Two shapes need care:
 *
 * - **Self-closing** `<w:ins/>` and `<w:del/>` mark a paragraph mark or a table
 *   row as inserted or deleted. They hold no text, and treating one as an
 *   opening tag swallowed everything up to the next revision's end — listing
 *   untouched text as deleted, under the wrong author.
 * - **Nested**: text one reviewer inserted and another deleted is a `w:del`
 *   inside a `w:ins`. Both are listed; the insertion shows what is left of it.
 */
export function readRevisions(
  documentXml: string,
  hiddenStyles?: HiddenStyleInfo,
  stats?: RevisionStats,
): DocumentRevision[] {
  const visibleBody = removeHiddenRuns(resolveAlternateContent(documentXml), hiddenStyles);
  return readRevisionsFromVisibleBody(visibleBody, stats);
}

/** Any `ins` or `del` start tag, whatever its prefix: cheaper than scanning a body that has none. */
const REVISION_ELEMENT = /<(?:[^\s<>/:]+:)?(?:ins|del)[\s/>]/;

function readRevisionsFromVisibleBody(
  visibleBody: string,
  stats?: RevisionStats,
): DocumentRevision[] {
  interface RevisionBuilder {
    readonly kind: 'ins' | 'del';
    readonly id: string | undefined;
    readonly author: string;
    readonly date: string | undefined;
    text: string;
    complete: boolean;
  }

  if (!REVISION_ELEMENT.test(visibleBody)) {
    return [];
  }
  const MAX_REVISION_ELEMENTS = 10000;
  const MAX_REVISION_DEPTH = 64;
  const MAX_TOTAL_REVISION_TEXT = 1024 * 1024;
  const builders: RevisionBuilder[] = [];
  const active: RevisionBuilder[] = [];
  const textElements: string[] = [];
  let cursor = 0;
  let fallbackDepth = 0;
  let fieldDepth = 0;
  let ignoredRevisionDepth = 0;
  let totalText = 0;

  const appendText = (rawSlice: string): void => {
    if (rawSlice === '' || totalText >= MAX_TOTAL_REVISION_TEXT || fallbackDepth > 0 || fieldDepth > 0) {return;}
    const textElement = textElements[textElements.length - 1];
    if (textElement !== 't' && textElement !== 'delText') {return;}
    const value = decodeXmlTextSlice(rawSlice);
    if (value === '') {return;}

    for (const revision of active) {
      if (stats) {stats.activeVisits += 1;}
      if (textElement === 'delText' && revision.kind !== 'del') {continue;}
      const addition = value.slice(0, MAX_TOTAL_REVISION_TEXT - totalText);
      revision.text += addition;
      totalText += addition.length;
      if (totalText >= MAX_TOTAL_REVISION_TEXT) {break;}
    }
  };

  const appendSpace = (): void => {
    if (totalText >= MAX_TOTAL_REVISION_TEXT || fallbackDepth > 0 || fieldDepth > 0) {return;}
    for (const revision of active) {
      if (revision.text !== '' && !revision.text.endsWith(' ')) {
        revision.text += ' ';
        totalText += 1;
      }
    }
  };

  for (const tag of scanCurrentXmlTags(visibleBody)) {
    appendText(visibleBody.slice(cursor, tag.start));
    cursor = tag.end;

    if (tag.isMc && tag.localName === 'Fallback') {
      fallbackDepth = Math.max(0, fallbackDepth + (tag.closing ? -1 : tag.selfClosing ? 0 : 1));
      continue;
    }
    if (!tag.isWord) {continue;}

    if (tag.localName === 'ins' || tag.localName === 'del') {
      if (tag.closing) {
        if (ignoredRevisionDepth > 0) {
          ignoredRevisionDepth -= 1;
        } else {
          for (let index = active.length - 1; index >= 0; index -= 1) {
            const revision = active[index];
            if (revision?.kind === tag.localName) {
              revision.complete = true;
              active.splice(index, 1);
              break;
            }
          }
        }
      } else if (!tag.selfClosing) {
        if (ignoredRevisionDepth > 0 || active.length >= MAX_REVISION_DEPTH || builders.length >= MAX_REVISION_ELEMENTS) {
          ignoredRevisionDepth += 1;
        } else {
          const revision: RevisionBuilder = {
            kind: tag.localName,
            id: tag.wordAttr('id'),
            author: tag.wordAttr('author') ?? 'Unknown',
            date: tag.wordAttr('date'),
            text: '',
            complete: false,
          };
          builders.push(revision);
          active.push(revision);
          if (stats && active.length > stats.maxActiveDepth) {
            stats.maxActiveDepth = active.length;
          }
        }
      }
      continue;
    }

    if (tag.localName === 'instrText' || tag.localName === 'delInstrText' || tag.localName === 'fldData') {
      fieldDepth = Math.max(0, fieldDepth + (tag.closing ? -1 : tag.selfClosing ? 0 : 1));
    } else if (tag.localName === 't' || tag.localName === 'delText') {
      if (tag.closing) {textElements.pop();}
      else if (!tag.selfClosing) {textElements.push(tag.localName);}
    } else if (!tag.closing && (tag.localName === 'tab' || tag.localName === 'br' || tag.localName === 'cr')) {
      appendSpace();
    } else if (tag.closing && tag.localName === 'p') {
      appendSpace();
    }
  }

  appendText(visibleBody.slice(cursor));
  return builders
    .filter((revision) => revision.complete)
    .map((revision) => ({
      revision,
      text: revision.text.replaceAll(/\s+/g, ' ').trim(),
    }))
    .filter(({ text }) => text !== '')
    .map(({ revision, text }) => ({
      type: revision.kind === 'ins' ? 'insertion' : 'deletion',
      ...(revision.id !== undefined ? { id: revision.id } : {}),
      author: revision.author,
      date: revision.date,
      text,
    }));
}

/* --------------------------------------------------------------------------
 * XML helpers
 * ----------------------------------------------------------------------- */

/** Decodes text between tags, preserving CDATA verbatim and skipping XML comments. */
function decodeXmlTextSlice(slice: string): string {
  if (!slice.includes('<')) {
    return decodeEntities(slice);
  }
  const parts: string[] = [];
  let cursor = 0;
  while (cursor < slice.length) {
    const start = slice.indexOf('<', cursor);
    if (start < 0) {
      parts.push(decodeEntities(slice.slice(cursor)));
      break;
    }
    if (start > cursor) {
      parts.push(decodeEntities(slice.slice(cursor, start)));
    }
    if (slice.startsWith('<![CDATA[', start)) {
      const end = slice.indexOf(']]>', start + 9);
      if (end < 0) {
        parts.push(slice.slice(start + 9));
        break;
      }
      parts.push(slice.slice(start + 9, end));
      cursor = end + 3;
      continue;
    }
    if (slice.startsWith('<!--', start)) {
      const end = slice.indexOf('-->', start + 4);
      cursor = end < 0 ? slice.length : end + 3;
      continue;
    }
    // Unexpected markup fragment inside skipped gap; drop it.
    const end = slice.indexOf('>', start + 1);
    if (end < 0) {break;}
    cursor = end + 1;
  }
  return parts.join('');
}

async function readPart(docx: DocxPackage, name: string | undefined): Promise<string> {
  return name === undefined ? '' : (await docx.readText(name)) ?? '';
}
