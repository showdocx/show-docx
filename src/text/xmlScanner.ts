import { decodeCharacterReference } from './xmlEntities';

export interface XmlTag {
  readonly start: number;
  readonly end: number;
  readonly name: string;
  readonly attributes: string;
  readonly closing: boolean;
  readonly selfClosing: boolean;
}

export interface ScopedXmlTag extends XmlTag {
  readonly prefix: string;
  readonly localName: string;
  /** Resolved namespace URI, or undefined when unbound with no bare-fragment fallback. */
  readonly namespaceURI: string | undefined;
  readonly isWord: boolean;
  readonly isMc: boolean;
  readonly isDrawing: boolean;
  readonly isMath: boolean;
  readonly isW15: boolean;
  /** Looks up a WordprocessingML attribute (or unprefixed attribute on a WordprocessingML element). */
  wordAttr(localName: string): string | undefined;
  /** Looks up an attribute in a specific namespace URI (or fallback prefix in bare fragments). */
  nsAttr(localName: string, namespaceURI: string, fallbackPrefix?: string): string | undefined;
  /** Snapshot of active xmlns bindings in scope at this tag. */
  activeBindings(): ReadonlyMap<string, string>;
}

export const WORD_MAIN_NAMESPACE = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const WORD_STRICT_NAMESPACE = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
export const MC_NAMESPACE = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
export const DRAWING_MAIN_NAMESPACE = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const DRAWING_STRICT_NAMESPACE = 'http://purl.oclc.org/ooxml/drawingml/main';
export const MATH_NAMESPACE = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
export const MATH_STRICT_NAMESPACE = 'http://purl.oclc.org/ooxml/officeDocument/math';
export const W14_NAMESPACE = 'http://schemas.microsoft.com/office/word/2010/wordml';
export const W15_NAMESPACE = 'http://schemas.microsoft.com/office/word/2012/wordml';

const WORD_NAMESPACES = new Set([WORD_MAIN_NAMESPACE, WORD_STRICT_NAMESPACE]);
const DRAWING_NAMESPACES = new Set([DRAWING_MAIN_NAMESPACE, DRAWING_STRICT_NAMESPACE]);
const MATH_NAMESPACES = new Set([MATH_NAMESPACE, MATH_STRICT_NAMESPACE]);
const MC_NAMESPACES = new Set([MC_NAMESPACE]);
const W14_NAMESPACES = new Set([W14_NAMESPACE]);
const W15_NAMESPACES = new Set([W15_NAMESPACE]);

type NamespaceUndo = ReadonlyArray<readonly [prefix: string, previousUri: string | undefined]>;

class NamespaceTracker {
  private readonly currentBindings = new Map<string, string>();
  private readonly boundUriCounts = new Map<string, number>();

  apply(attributes: string): NamespaceUndo | undefined {
    const localXmlns = readXmlnsAttributes(attributes);
    if (!localXmlns || localXmlns.size === 0) {return undefined;}
    const changes: Array<readonly [string, string | undefined]> = [];
    for (const [prefix, newUri] of localXmlns) {
      const prevUri = this.currentBindings.get(prefix);
      changes.push([prefix, prevUri]);
      this.decrementUri(prevUri);
      this.currentBindings.set(prefix, newUri);
      this.incrementUri(newUri);
    }
    return changes;
  }

  revert(undo: NamespaceUndo | undefined): void {
    if (!undo) {return;}
    for (let index = undo.length - 1; index >= 0; index -= 1) {
      const entry = undo[index];
      if (!entry) {continue;}
      const [prefix, prevUri] = entry;
      const currUri = this.currentBindings.get(prefix);
      this.decrementUri(currUri);
      if (prevUri === undefined) {
        this.currentBindings.delete(prefix);
      } else {
        this.currentBindings.set(prefix, prevUri);
        this.incrementUri(prevUri);
      }
    }
  }

  resolveElementNamespace(prefix: string): string | undefined {
    if (this.currentBindings.has(prefix)) {
      const uri = this.currentBindings.get(prefix);
      return uri === '' ? undefined : uri;
    }
    if (prefix === 'w' && !this.hasAnyBoundUri(WORD_NAMESPACES)) {return WORD_MAIN_NAMESPACE;}
    if (prefix === 'mc' && !this.hasAnyBoundUri(MC_NAMESPACES)) {return MC_NAMESPACE;}
    if (prefix === 'a' && !this.hasAnyBoundUri(DRAWING_NAMESPACES)) {return DRAWING_MAIN_NAMESPACE;}
    if (prefix === 'm' && !this.hasAnyBoundUri(MATH_NAMESPACES)) {return MATH_NAMESPACE;}
    if (prefix === 'w14' && !this.hasAnyBoundUri(W14_NAMESPACES)) {return W14_NAMESPACE;}
    if (prefix === 'w15' && !this.hasAnyBoundUri(W15_NAMESPACES)) {return W15_NAMESPACE;}
    return undefined;
  }

  lookupAttribute(
    attributes: string,
    localName: string,
    expectedNamespaces: ReadonlySet<string>,
    fallbackPrefix: string | undefined,
    allowUnprefixed: boolean,
  ): string | undefined {
    let unprefixedFallback: string | undefined;
    let cursor = 0;
    while (cursor < attributes.length) {
      while (/\s/.test(attributes[cursor] ?? '')) {cursor += 1;}
      const start = cursor;
      while (cursor < attributes.length && !/[\s=]/.test(attributes[cursor] ?? '')) {cursor += 1;}
      if (cursor === start) {
        cursor += 1;
        continue;
      }
      const attributeName = attributes.slice(start, cursor);
      while (/\s/.test(attributes[cursor] ?? '')) {cursor += 1;}
      if (attributes[cursor] !== '=') {continue;}
      cursor += 1;
      while (/\s/.test(attributes[cursor] ?? '')) {cursor += 1;}
      const quote = attributes[cursor];
      if (quote !== '"' && quote !== "'") {continue;}
      cursor += 1;
      const valueStart = cursor;
      while (cursor < attributes.length && attributes[cursor] !== quote) {cursor += 1;}
      const rawValue = attributes.slice(valueStart, cursor);
      cursor += 1;

      if (attributeName === 'xmlns' || attributeName.startsWith('xmlns:')) {continue;}
      const colon = attributeName.indexOf(':');
      const attrPrefix = colon < 0 ? '' : attributeName.slice(0, colon);
      const attrLocal = colon < 0 ? attributeName : attributeName.slice(colon + 1);
      if (attrLocal !== localName) {continue;}

      if (attrPrefix !== '') {
        if (this.currentBindings.has(attrPrefix)) {
          const uri = this.currentBindings.get(attrPrefix);
          if (uri !== undefined && expectedNamespaces.has(uri)) {
            return decodeXmlAttributeValue(rawValue);
          }
        } else if (
          fallbackPrefix !== undefined
          && attrPrefix === fallbackPrefix
          && !this.hasAnyBoundUri(expectedNamespaces)
        ) {
          return decodeXmlAttributeValue(rawValue);
        }
      } else if (allowUnprefixed && unprefixedFallback === undefined) {
        unprefixedFallback = decodeXmlAttributeValue(rawValue);
      }
    }
    return unprefixedFallback;
  }

  snapshot(): Map<string, string> {
    return new Map(this.currentBindings);
  }

  private hasAnyBoundUri(uris: ReadonlySet<string>): boolean {
    for (const uri of uris) {
      if ((this.boundUriCounts.get(uri) ?? 0) > 0) {return true;}
    }
    return false;
  }

  private incrementUri(uri: string | undefined): void {
    if (!uri) {return;}
    this.boundUriCounts.set(uri, (this.boundUriCounts.get(uri) ?? 0) + 1);
  }

  private decrementUri(uri: string | undefined): void {
    if (!uri) {return;}
    const next = (this.boundUriCounts.get(uri) ?? 0) - 1;
    if (next <= 0) {this.boundUriCounts.delete(uri);}
    else {this.boundUriCounts.set(uri, next);}
  }
}

const HISTORICAL_PROPERTY_CHANGES = /^(?:\w*PrChange|tblGridChange|numberingChange)$/;

/** Scans XML tags while tracking in-scope `xmlns` declarations (including default and custom prefixes). */
export function* scanScopedXmlTags(xml: string): Generator<ScopedXmlTag> {
  const tracker = new NamespaceTracker();
  const stack: Array<{ readonly name: string; readonly undo: NamespaceUndo | undefined }> = [];

  for (const tag of scanXmlTags(xml)) {
    const colon = tag.name.indexOf(':');
    const prefix = colon < 0 ? '' : tag.name.slice(0, colon);
    const localName = colon < 0 ? tag.name : tag.name.slice(colon + 1);

    if (tag.closing) {
      const namespaceURI = tracker.resolveElementNamespace(prefix);
      const isWord = namespaceURI !== undefined && WORD_NAMESPACES.has(namespaceURI);
      const isMc = namespaceURI === MC_NAMESPACE;
      const isDrawing = namespaceURI !== undefined && DRAWING_NAMESPACES.has(namespaceURI);
      const isMath = namespaceURI !== undefined && MATH_NAMESPACES.has(namespaceURI);
      const isW15 = namespaceURI === W15_NAMESPACE;
      yield {
        ...tag,
        prefix,
        localName,
        namespaceURI,
        isWord,
        isMc,
        isDrawing,
        isMath,
        isW15,
        wordAttr: () => undefined,
        nsAttr: () => undefined,
        activeBindings: () => tracker.snapshot(),
      };
      for (let index = stack.length - 1; index >= 0; index -= 1) {
        if (stack[index]?.name === tag.name) {
          while (stack.length > index) {
            const popped = stack.pop();
            tracker.revert(popped?.undo);
          }
          break;
        }
      }
      continue;
    }

    const undo = tracker.apply(tag.attributes);
    const namespaceURI = tracker.resolveElementNamespace(prefix);
    const isWord = namespaceURI !== undefined && WORD_NAMESPACES.has(namespaceURI);
    const isMc = namespaceURI === MC_NAMESPACE;
    const isDrawing = namespaceURI !== undefined && DRAWING_NAMESPACES.has(namespaceURI);
    const isMath = namespaceURI !== undefined && MATH_NAMESPACES.has(namespaceURI);
    const isW15 = namespaceURI === W15_NAMESPACE;

    yield {
      ...tag,
      prefix,
      localName,
      namespaceURI,
      isWord,
      isMc,
      isDrawing,
      isMath,
      isW15,
      wordAttr: (attrLocal: string) =>
        tracker.lookupAttribute(tag.attributes, attrLocal, WORD_NAMESPACES, 'w', isWord),
      nsAttr: (attrLocal: string, attrNamespace: string, fallbackPrefix?: string) =>
        tracker.lookupAttribute(
          tag.attributes,
          attrLocal,
          attrNamespace === W14_NAMESPACE
            ? W14_NAMESPACES
            : attrNamespace === W15_NAMESPACE
              ? W15_NAMESPACES
              : new Set([attrNamespace]),
          fallbackPrefix,
          namespaceURI === attrNamespace,
        ),
      activeBindings: () => tracker.snapshot(),
    };

    if (tag.selfClosing) {
      tracker.revert(undo);
    } else {
      stack.push({ name: tag.name, undo });
    }
  }
}

/** Property-change children describe the previous formatting, never the current one. */
export function* scanCurrentXmlTags(xml: string): Generator<ScopedXmlTag> {
  let historicalDepth = 0;
  for (const tag of scanScopedXmlTags(xml)) {
    if (historicalDepth > 0) {
      if (tag.closing) {historicalDepth -= 1;}
      else if (!tag.selfClosing) {historicalDepth += 1;}
    } else if (!tag.closing && tag.isWord && HISTORICAL_PROPERTY_CHANGES.test(tag.localName)) {
      if (!tag.selfClosing) {historicalDepth = 1;}
    } else {
      yield tag;
    }
  }
}

/** Scans tags without regex backtracking over the contents of large XML parts. */
export function* scanXmlTags(xml: string): Generator<XmlTag> {
  let cursor = 0;
  while (cursor < xml.length) {
    const start = xml.indexOf('<', cursor);
    if (start < 0) {return;}
    if (xml.startsWith('<!--', start)) {
      const end = xml.indexOf('-->', start + 4);
      cursor = end < 0 ? xml.length : end + 3;
      continue;
    }
    if (xml.startsWith('<![CDATA[', start)) {
      const end = xml.indexOf(']]>', start + 9);
      cursor = end < 0 ? xml.length : end + 3;
      continue;
    }
    if (xml.startsWith('<?', start) || xml.startsWith('<!', start)) {
      const end = findTagEnd(xml, start + 2);
      cursor = end < 0 ? xml.length : end + 1;
      continue;
    }

    const end = findTagEnd(xml, start + 1);
    if (end < 0) {return;}
    const raw = xml.slice(start, end + 1);
    let offset = 1;
    let closing = false;
    if (raw[offset] === '/') {
      closing = true;
      offset += 1;
    }
    while (/\s/.test(raw[offset] ?? '')) {offset += 1;}
    const nameStart = offset;
    while (offset < raw.length && !/[\s/>]/.test(raw[offset] ?? '')) {offset += 1;}
    const name = raw.slice(nameStart, offset);
    if (name !== '') {
      const bodyEnd = raw.length - 1;
      let attributesEnd = bodyEnd;
      while (attributesEnd > offset && /\s/.test(raw[attributesEnd - 1] ?? '')) {attributesEnd -= 1;}
      const selfClosing = !closing && raw[attributesEnd - 1] === '/';
      if (selfClosing) {attributesEnd -= 1;}
      yield {
        start,
        end: end + 1,
        name,
        attributes: raw.slice(offset, attributesEnd),
        closing,
        selfClosing,
      };
    }
    cursor = end + 1;
  }
}

/**
 * OOXML namespaces understood by Word and this extension when evaluating
 * `<mc:Choice Requires="...">` (ECMA-376 Part 3, §10.2.1).
 */
const SUPPORTED_MC_NAMESPACES = new Set<string>([
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://purl.oclc.org/ooxml/wordprocessingml/main',
  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  'http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
  'http://schemas.microsoft.com/office/word/2010/wordprocessingInk',
  'http://schemas.openxmlformats.org/drawingml/2006/main',
  'http://purl.oclc.org/ooxml/drawingml/main',
  'http://schemas.openxmlformats.org/drawingml/2006/picture',
  'http://purl.oclc.org/ooxml/drawingml/picture',
  'http://schemas.microsoft.com/office/drawing/2010/main',
  'http://schemas.microsoft.com/office/drawing/2014/main',
  'http://schemas.microsoft.com/office/drawing/2016/SVG/main',
  'http://schemas.microsoft.com/office/word/2010/wordml',
  'http://schemas.microsoft.com/office/word/2012/wordml',
  'http://schemas.microsoft.com/office/word/2015/wordml/symex',
  'http://schemas.microsoft.com/office/word/2016/wordml/cid',
  'http://schemas.microsoft.com/office/word/2018/wordml',
  'http://schemas.microsoft.com/office/word/2018/wordml/cex',
  'http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash',
  'http://schemas.microsoft.com/office/word/2023/wordml/word16du',
  'http://schemas.openxmlformats.org/officeDocument/2006/math',
  'http://purl.oclc.org/ooxml/officeDocument/math',
  'urn:schemas-microsoft-com:vml',
  'urn:schemas-microsoft-com:office:office',
  'urn:schemas-microsoft-com:office:word',
]);

/** Fallback prefix bindings used only for bare XML fragments with no xmlns declarations in scope. */
const WELL_KNOWN_PREFIX_URIS: Readonly<Record<string, string>> = {
  mc: MC_NAMESPACE,
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  wp14: 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
  wps: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
  wpg: 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
  wpc: 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas',
  wpi: 'http://schemas.microsoft.com/office/word/2010/wordprocessingInk',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  a14: 'http://schemas.microsoft.com/office/drawing/2010/main',
  a16: 'http://schemas.microsoft.com/office/drawing/2014/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  asvg: 'http://schemas.microsoft.com/office/drawing/2016/SVG/main',
  w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
  w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
  w16: 'http://schemas.microsoft.com/office/word/2018/wordml',
  w16se: 'http://schemas.microsoft.com/office/word/2015/wordml/symex',
  w16cid: 'http://schemas.microsoft.com/office/word/2016/wordml/cid',
  w16cex: 'http://schemas.microsoft.com/office/word/2018/wordml/cex',
  w16sdtdh: 'http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash',
  w16du: 'http://schemas.microsoft.com/office/word/2023/wordml/word16du',
  m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
  v: 'urn:schemas-microsoft-com:vml',
  o: 'urn:schemas-microsoft-com:office:office',
  w10: 'urn:schemas-microsoft-com:office:word',
};

function readXmlnsAttributes(attributes: string): Map<string, string> | undefined {
  if (!attributes.includes('xmlns')) {return undefined;}
  let result: Map<string, string> | undefined;
  let cursor = 0;
  while (cursor < attributes.length) {
    while (/\s/.test(attributes[cursor] ?? '')) {cursor += 1;}
    const start = cursor;
    while (cursor < attributes.length && !/[\s=]/.test(attributes[cursor] ?? '')) {cursor += 1;}
    if (cursor === start) {
      cursor += 1;
      continue;
    }
    const attributeName = attributes.slice(start, cursor);
    while (/\s/.test(attributes[cursor] ?? '')) {cursor += 1;}
    if (attributes[cursor] !== '=') {continue;}
    cursor += 1;
    while (/\s/.test(attributes[cursor] ?? '')) {cursor += 1;}
    const quote = attributes[cursor];
    if (quote !== '"' && quote !== "'") {continue;}
    cursor += 1;
    const valueStart = cursor;
    while (cursor < attributes.length && attributes[cursor] !== quote) {cursor += 1;}
    if (attributeName === 'xmlns' || attributeName.startsWith('xmlns:')) {
      const prefix = attributeName === 'xmlns' ? '' : attributeName.slice(6);
      if (!result) {result = new Map();}
      result.set(prefix, decodeXmlAttributeValue(attributes.slice(valueStart, cursor)));
    }
    cursor += 1;
  }
  return result;
}

function lookupNamespace(
  prefix: string,
  nsStack: ReadonlyArray<ReadonlyMap<string, string> | undefined>,
  localBindings?: ReadonlyMap<string, string>,
): string | undefined {
  if (localBindings?.has(prefix)) {return localBindings.get(prefix);}
  for (let index = nsStack.length - 1; index >= 0; index -= 1) {
    const scope = nsStack[index];
    if (scope?.has(prefix)) {return scope.get(prefix);}
  }
  return undefined;
}

function hasAnyMcBinding(
  nsStack: ReadonlyArray<ReadonlyMap<string, string> | undefined>,
  localBindings?: ReadonlyMap<string, string>,
): boolean {
  if (localBindings) {
    for (const uri of localBindings.values()) {
      if (uri === MC_NAMESPACE) {return true;}
    }
  }
  for (let index = nsStack.length - 1; index >= 0; index -= 1) {
    const scope = nsStack[index];
    if (!scope) {continue;}
    for (const uri of scope.values()) {
      if (uri === MC_NAMESPACE) {return true;}
    }
  }
  return false;
}

function isMcElement(
  tagName: string,
  expectedLocalName: string,
  nsStack: ReadonlyArray<ReadonlyMap<string, string> | undefined>,
  localBindings?: ReadonlyMap<string, string>,
): boolean {
  const colon = tagName.indexOf(':');
  const prefix = colon < 0 ? '' : tagName.slice(0, colon);
  const localName = colon < 0 ? tagName : tagName.slice(colon + 1);
  if (localName !== expectedLocalName) {return false;}
  const bound = lookupNamespace(prefix, nsStack, localBindings);
  if (bound !== undefined) {return bound === MC_NAMESPACE;}
  return prefix === 'mc' && !hasAnyMcBinding(nsStack, localBindings);
}

function isChoiceSupported(
  requiresAttr: string | undefined,
  nsStack: ReadonlyArray<ReadonlyMap<string, string> | undefined>,
  localBindings: ReadonlyMap<string, string> | undefined,
  hasDeclaredNamespaces: boolean,
): boolean {
  if (requiresAttr === undefined) {return false;}
  const prefixes = requiresAttr.trim().split(/\s+/).filter((prefix) => prefix !== '');
  if (prefixes.length === 0) {return false;}
  for (const prefix of prefixes) {
    const bound = lookupNamespace(prefix, nsStack, localBindings);
    const uri = bound ?? (hasDeclaredNamespaces ? undefined : WELL_KNOWN_PREFIX_URIS[prefix]);
    if (uri === undefined || !SUPPORTED_MC_NAMESPACES.has(uri)) {
      return false;
    }
  }
  return true;
}

function escapeXmlAttrValue(value: string): string {
  return value
    .replaceAll('&', '&amp;')
    .replaceAll('"', '&quot;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;');
}

export function propagateXmlnsToTopLevelElements(
  content: string,
  inherited: ReadonlyMap<string, string>,
): string {
  if (inherited.size === 0 || content === '') {return content;}
  const parts: string[] = [];
  let cursor = 0;
  let depth = 0;
  let changed = false;

  for (const tag of scanXmlTags(content)) {
    if (tag.closing) {
      depth = Math.max(0, depth - 1);
      continue;
    }
    if (depth === 0) {
      const existing = readXmlnsAttributes(tag.attributes);
      let injected = '';
      for (const [prefix, uri] of inherited) {
        if (existing?.has(prefix)) {continue;}
        const attrName = prefix === '' ? 'xmlns' : `xmlns:${prefix}`;
        injected += ` ${attrName}="${escapeXmlAttrValue(uri)}"`;
      }
      if (injected !== '') {
        let insertAt = tag.end - 1;
        if (tag.selfClosing) {
          while (insertAt > tag.start && content[insertAt - 1] !== '/') {insertAt -= 1;}
          insertAt -= 1;
        }
        parts.push(content.slice(cursor, insertAt), injected);
        cursor = insertAt;
        changed = true;
      }
    }
    if (!tag.selfClosing) {depth += 1;}
  }

  if (!changed) {return content;}
  parts.push(content.slice(cursor));
  return parts.join('');
}

/**
 * Resolves `<mc:AlternateContent>` blocks using Word's selection rule: the
 * first `<mc:Choice>` whose `Requires` prefixes all bind to understood OOXML
 * namespaces, otherwise `<mc:Fallback>`, otherwise empty.
 */
export function resolveAlternateContent(xml: string): string {
  if (!xml.includes('AlternateContent')) {return xml;}

  interface BranchFrame {
    readonly kind: 'choice' | 'fallback';
    readonly supported: boolean;
    readonly xmlnsAttrs: ReadonlyMap<string, string>;
    readonly parts: string[];
    cursor: number;
  }

  interface AlternateContentFrame {
    readonly depth: number;
    readonly xmlnsAttrs: ReadonlyMap<string, string>;
    readonly branches: BranchFrame[];
    activeBranch?: BranchFrame;
  }

  const output: string[] = [];
  let rootCursor = 0;
  let changed = false;

  const nsStack: Array<Map<string, string> | undefined> = [];
  let declaredNamespaceScopes = 0;
  let elementDepth = 0;
  const acStack: AlternateContentFrame[] = [];

  const resolveFrame = (frame: AlternateContentFrame): string => {
    const chosen = frame.branches.find((branch) => branch.kind === 'choice' && branch.supported)
      ?? frame.branches.find((branch) => branch.kind === 'fallback');
    if (!chosen) {return '';}
    const content = chosen.parts.join('');
    if (frame.xmlnsAttrs.size === 0 && chosen.xmlnsAttrs.size === 0) {
      return content;
    }
    const merged = new Map<string, string>(frame.xmlnsAttrs);
    for (const [prefix, uri] of chosen.xmlnsAttrs) {
      merged.set(prefix, uri);
    }
    return propagateXmlnsToTopLevelElements(content, merged);
  };

  for (const tag of scanXmlTags(xml)) {
    if (tag.closing) {
      if (elementDepth > 0) {
        elementDepth -= 1;
        const popped = nsStack.pop();
        if (popped && popped.size > 0) {declaredNamespaceScopes -= 1;}
      }
      const topAc = acStack[acStack.length - 1];
      if (topAc) {
        if (topAc.activeBranch && elementDepth === topAc.depth + 1) {
          topAc.activeBranch.parts.push(xml.slice(topAc.activeBranch.cursor, tag.start));
          topAc.activeBranch = undefined;
        } else if (elementDepth === topAc.depth) {
          acStack.pop();
          const resolved = resolveFrame(topAc);
          changed = true;
          const parentBranch = acStack[acStack.length - 1]?.activeBranch;
          if (acStack.length === 0) {
            output.push(resolved);
            rootCursor = tag.end;
          } else if (parentBranch) {
            parentBranch.parts.push(resolved);
            parentBranch.cursor = tag.end;
          }
        }
      }
      continue;
    }

    const localXmlns = readXmlnsAttributes(tag.attributes);
    const hasLocalXmlns = localXmlns !== undefined && localXmlns.size > 0;

    if (isMcElement(tag.name, 'AlternateContent', nsStack, localXmlns)) {
      if (acStack.length === 0) {
        output.push(xml.slice(rootCursor, tag.start));
        rootCursor = tag.start;
      } else {
        const parentBranch = acStack[acStack.length - 1]?.activeBranch;
        if (parentBranch) {
          parentBranch.parts.push(xml.slice(parentBranch.cursor, tag.start));
          parentBranch.cursor = tag.start;
        }
      }
      if (tag.selfClosing) {
        changed = true;
        if (acStack.length === 0) {
          rootCursor = tag.end;
        } else {
          const parentBranch = acStack[acStack.length - 1]?.activeBranch;
          if (parentBranch) {parentBranch.cursor = tag.end;}
        }
        continue;
      }
      acStack.push({
        depth: elementDepth,
        xmlnsAttrs: localXmlns ?? new Map(),
        branches: [],
      });
      nsStack.push(localXmlns);
      if (hasLocalXmlns) {declaredNamespaceScopes += 1;}
      elementDepth += 1;
      continue;
    }

    const topAc = acStack[acStack.length - 1];
    if (topAc && !topAc.activeBranch && elementDepth === topAc.depth + 1) {
      if (isMcElement(tag.name, 'Choice', nsStack, localXmlns)) {
        const supported = isChoiceSupported(
          xmlAttribute(tag.attributes, 'Requires'),
          nsStack,
          localXmlns,
          declaredNamespaceScopes > 0 || hasLocalXmlns,
        );
        const branch: BranchFrame = {
          kind: 'choice',
          supported,
          xmlnsAttrs: localXmlns ?? new Map(),
          parts: [],
          cursor: tag.end,
        };
        topAc.branches.push(branch);
        if (!tag.selfClosing) {topAc.activeBranch = branch;}
      } else if (isMcElement(tag.name, 'Fallback', nsStack, localXmlns)) {
        const branch: BranchFrame = {
          kind: 'fallback',
          supported: true,
          xmlnsAttrs: localXmlns ?? new Map(),
          parts: [],
          cursor: tag.end,
        };
        topAc.branches.push(branch);
        if (!tag.selfClosing) {topAc.activeBranch = branch;}
      }
    }

    if (!tag.selfClosing) {
      nsStack.push(localXmlns);
      if (hasLocalXmlns) {declaredNamespaceScopes += 1;}
      elementDepth += 1;
    }
  }

  if (!changed) {return xml;}
  output.push(xml.slice(rootCursor));
  return output.join('');
}

const WORD_SKIP_TEXT_ELEMENTS = new Set([
  'instrText',
  'delInstrText',
  'fldData',
  'del',
  'delText',
  'moveFrom',
]);

/**
 * Extracts visible OOXML text in a single element-stack pass.
 *
 * Only character data and CDATA inside WordprocessingML, DrawingML, and Office
 * Math `t` elements are collected, ignoring pretty-printed inter-tag whitespace.
 * Subtrees of hidden/non-visible OOXML elements are skipped, and tab/break tags
 * emit only on opening tags.
 */
export function xmlTextContent(xml: string): string {
  interface StackEntry {
    readonly name: string;
    readonly isText: boolean;
    readonly isSkip: boolean;
    readonly isParagraph: boolean;
    readonly undo: NamespaceUndo | undefined;
  }

  const output: string[] = [];
  const stack: StackEntry[] = [];
  const tracker = new NamespaceTracker();
  let textDepth = 0;
  let skipDepth = 0;
  let cursor = 0;

  while (cursor < xml.length) {
    const start = xml.indexOf('<', cursor);
    if (start < 0) {
      if (skipDepth === 0 && textDepth > 0) {output.push(xml.slice(cursor));}
      break;
    }
    if (skipDepth === 0 && textDepth > 0 && start > cursor) {
      output.push(xml.slice(cursor, start));
    }
    if (xml.startsWith('<!--', start)) {
      const end = xml.indexOf('-->', start + 4);
      cursor = end < 0 ? xml.length : end + 3;
      continue;
    }
    if (xml.startsWith('<![CDATA[', start)) {
      const end = xml.indexOf(']]>', start + 9);
      if (end < 0) {
        if (skipDepth === 0 && textDepth > 0) {output.push(xml.slice(start + 9));}
        break;
      }
      if (skipDepth === 0 && textDepth > 0) {output.push(xml.slice(start + 9, end));}
      cursor = end + 3;
      continue;
    }
    const end = findTagEnd(xml, start + 1);
    if (end < 0) {
      if (skipDepth === 0 && textDepth > 0) {output.push(xml.slice(start));}
      break;
    }
    if (!xml.startsWith('<?', start) && !xml.startsWith('<!', start)) {
      let nameStart = start + 1;
      let closing = false;
      if (xml[nameStart] === '/') {
        closing = true;
        nameStart += 1;
      }
      while (nameStart < end && /\s/.test(xml[nameStart] ?? '')) {nameStart += 1;}
      const nameEnd = findNameEnd(xml, nameStart, end);
      const name = xml.slice(nameStart, nameEnd);
      if (name !== '') {
        let attrEnd = end;
        while (attrEnd > nameEnd && /\s/.test(xml[attrEnd - 1] ?? '')) {attrEnd -= 1;}
        const selfClosing = !closing && xml[attrEnd - 1] === '/';

        if (closing) {
          let matchedIndex = -1;
          for (let index = stack.length - 1; index >= 0; index -= 1) {
            if (stack[index]?.name === name) {
              matchedIndex = index;
              break;
            }
          }
          if (matchedIndex >= 0) {
            const matched = stack[matchedIndex];
            if (skipDepth === 0 && matched?.isParagraph) {
              output.push('\n');
            }
            while (stack.length > matchedIndex) {
              const popped = stack.pop();
              if (popped !== undefined) {
                if (popped.isText) {textDepth -= 1;}
                if (popped.isSkip) {skipDepth -= 1;}
                tracker.revert(popped.undo);
              }
            }
          }
        } else {
          const rawAttrs = xml.slice(nameEnd, selfClosing ? attrEnd - 1 : attrEnd);
          const undo = tracker.apply(rawAttrs);
          const colon = name.indexOf(':');
          const prefix = colon < 0 ? '' : name.slice(0, colon);
          const localName = colon < 0 ? name : name.slice(colon + 1);
          const namespaceURI = tracker.resolveElementNamespace(prefix);
          const isWord = namespaceURI !== undefined && WORD_NAMESPACES.has(namespaceURI);
          const isDrawing = namespaceURI !== undefined && DRAWING_NAMESPACES.has(namespaceURI);
          const isMath = namespaceURI !== undefined && MATH_NAMESPACES.has(namespaceURI);
          const isMc = namespaceURI === MC_NAMESPACE;

          if (skipDepth === 0) {
            if (isWord && localName === 'tab') {output.push('\t');}
            else if ((isWord && (localName === 'br' || localName === 'cr')) || (isDrawing && localName === 'br')) {
              output.push('\n');
            }
          }
          if (selfClosing) {
            tracker.revert(undo);
          } else {
            const isText = localName === 't' && (isWord || isDrawing || isMath);
            const isSkip = (isMc && localName === 'Fallback')
              || (isWord && WORD_SKIP_TEXT_ELEMENTS.has(localName));
            const isParagraph = localName === 'p' && (isWord || isDrawing);
            stack.push({ name, isText, isSkip, isParagraph, undo });
            if (isText) {textDepth += 1;}
            if (isSkip) {skipDepth += 1;}
          }
        }
      }
    }
    cursor = end + 1;
  }
  return output.join('');
}

function findNameEnd(xml: string, from: number, end: number): number {
  let cursor = from;
  while (cursor < end && !/[\s/>]/.test(xml[cursor] ?? '')) {cursor += 1;}
  return cursor;
}

function findTagEnd(xml: string, from: number): number {
  let quote = '';
  for (let index = from; index < xml.length; index += 1) {
    const character = xml[index];
    if (quote !== '') {
      if (character === quote) {quote = '';}
    } else if (character === '"' || character === "'") {
      quote = character;
    } else if (character === '>') {
      return index;
    }
  }
  return -1;
}

/** Reads an XML attribute with literal whitespace normalization and one-pass entity decoding. */
export function xmlAttribute(attributes: string, name: string): string | undefined {
  let cursor = 0;
  while (cursor < attributes.length) {
    while (/\s/.test(attributes[cursor] ?? '')) {cursor += 1;}
    const start = cursor;
    while (cursor < attributes.length && !/[\s=]/.test(attributes[cursor] ?? '')) {cursor += 1;}
    if (cursor === start) {
      cursor += 1;
      continue;
    }
    const attributeName = attributes.slice(start, cursor);
    while (/\s/.test(attributes[cursor] ?? '')) {cursor += 1;}
    if (attributes[cursor] !== '=') {continue;}
    cursor += 1;
    while (/\s/.test(attributes[cursor] ?? '')) {cursor += 1;}
    const quote = attributes[cursor];
    if (quote !== '"' && quote !== "'") {continue;}
    cursor += 1;
    const valueStart = cursor;
    while (cursor < attributes.length && attributes[cursor] !== quote) {cursor += 1;}
    if (attributeName === name) {return decodeXmlAttributeValue(attributes.slice(valueStart, cursor));}
    cursor += 1;
  }
  return undefined;
}

const PREDEFINED_XML_ENTITIES: Readonly<Record<string, string>> = {
  amp: '&', lt: '<', gt: '>', quot: '"', apos: "'",
};

function decodeXmlAttributeValue(value: string): string {
  // XML normalizes CRLF as one line ending, then literal LF/CR/tab to spaces.
  // Do this before decoding: whitespace from character references stays distinct.
  const normalized = value.replace(/\r\n|[\t\n\r]/g, ' ');
  // One replacement pass is essential: &amp;#105; is the literal string &#105;,
  // not an alternate spelling of i. Never expand custom/DTD entities here.
  return normalized.replace(/&(amp|lt|gt|quot|apos|#(?:[0-9]+|x[0-9a-fA-F]+));/g, (entity: string, name: string) => {
    if (!name.startsWith('#')) {return PREDEFINED_XML_ENTITIES[name] ?? entity;}
    const hex = name.startsWith('#x');
    return decodeCharacterReference(name.slice(hex ? 2 : 1), hex) ?? entity;
  });
}

/** Removes complete elements and their contents in one forward pass. */
export function removeXmlElements(xml: string, names: ReadonlySet<string>): string {
  let maybePresent = false;
  for (const name of names) {
    if (xml.includes(name)) {
      maybePresent = true;
      break;
    }
  }
  if (!maybePresent) {
    return xml;
  }
  let output = '';
  let keptFrom = 0;
  let depth = 0;
  for (const tag of scanXmlTags(xml)) {
    if (!names.has(tag.name)) {continue;}
    if (tag.closing) {
      if (depth > 0) {
        depth -= 1;
        if (depth === 0) {keptFrom = tag.end;}
      }
    } else if (depth > 0) {
      if (!tag.selfClosing) {depth += 1;}
    } else if (tag.selfClosing) {
      output += xml.slice(keptFrom, tag.start);
      keptFrom = tag.end;
    } else {
      output += xml.slice(keptFrom, tag.start);
      keptFrom = tag.start;
      depth = 1;
    }
  }
  // Preserve malformed, unclosed content rather than losing all following text.
  return output + xml.slice(keptFrom);
}

/** Removes WordprocessingML elements by local name across default and custom prefixes. */
export function removeWordElements(xml: string, localNames: ReadonlySet<string>): string {
  let maybePresent = false;
  for (const name of localNames) {
    if (xml.includes(name)) {
      maybePresent = true;
      break;
    }
  }
  if (!maybePresent) {
    return xml;
  }
  let output = '';
  let keptFrom = 0;
  let depth = 0;
  for (const tag of scanScopedXmlTags(xml)) {
    if (!tag.isWord || !localNames.has(tag.localName)) {continue;}
    if (tag.closing) {
      if (depth > 0) {
        depth -= 1;
        if (depth === 0) {keptFrom = tag.end;}
      }
    } else if (depth > 0) {
      if (!tag.selfClosing) {depth += 1;}
    } else if (tag.selfClosing) {
      output += xml.slice(keptFrom, tag.start);
      keptFrom = tag.end;
    } else {
      output += xml.slice(keptFrom, tag.start);
      keptFrom = tag.start;
      depth = 1;
    }
  }
  return output + xml.slice(keptFrom);
}

/** An `ST_OnOff` value; absent means on, as for an element written bare. */
export function parseOnOff(value: string | undefined): boolean {
  const normalized = value?.toLowerCase();
  return normalized !== '0' && normalized !== 'false' && normalized !== 'off';
}

export {
  hasReferencedHiddenStyles,
  hasTouchedHiddenStyles,
  readHiddenStyleInfo,
  removeHiddenRuns,
} from './hiddenText';
export type { HiddenStyleInfo } from './hiddenText';
