/**
 * Shared HTML, CSS, VML inline-style, and hyperlink sanitization helpers.
 * Kept DOM-light so unit tests can exercise the exact production logic in Node.
 */

export const EXTERNAL_LINK_PATTERN = /^(?:https?|mailto):/i;

const SAFE_CSS_URL_TARGET =
  /^(?:#[a-z0-9_.:-]+|data:(?:image\/(?:png|jpeg|gif|webp|svg\+xml)|font\/(?:ttf|otf|woff2?));base64,[a-z0-9+/]+={0,2})$/i;

const SAFE_VML_LENGTH_PROPS = new Set([
  'width',
  'height',
  'min-width',
  'min-height',
  'max-width',
  'max-height',
  'left',
  'top',
  'right',
  'bottom',
  'margin-top',
  'margin-right',
  'margin-bottom',
  'margin-left',
]);

const SAFE_VML_POSITIONS = new Set(['static', 'relative', 'absolute']);
const SAFE_VML_DISPLAYS = new Set(['inline', 'inline-block', 'block', 'none']);
const SAFE_VML_VISIBILITIES = new Set(['visible', 'hidden']);
const SAFE_VML_FLOATS = new Set(['left', 'right', 'none']);
const SAFE_VML_CLEARS = new Set(['left', 'right', 'both', 'none']);
const SAFE_VML_VERTICAL_ALIGNS = new Set([
  'baseline',
  'sub',
  'super',
  'top',
  'text-top',
  'middle',
  'bottom',
  'text-bottom',
]);

const MAX_VML_DIMENSION_PX = 4096;

/**
 * Single strict DOMPurify policy shared by both Text-mode HTML and Visual-mode
 * printable exports so non-allowlisted URI schemes (`tel:`, `ftp:`, `sms:`,
 * `file:`, `vscode:`, `javascript:`) and active/form markup cannot survive.
 */
export const STRICT_PURIFY_POLICY = {
  FORBID_TAGS: [
    'form',
    'input',
    'button',
    'select',
    'textarea',
    'script',
    'style',
    'iframe',
    'frame',
    'object',
    'embed',
  ],
  FORBID_ATTR: ['action', 'formaction', 'method'],
  ALLOWED_URI_REGEXP: /^(?:#|https?:|mailto:|data:image\/(?:png|jpeg|gif|webp|svg\+xml);base64,)/i,
};

export interface PurifyConfig {
  USE_PROFILES: {
    html: boolean;
    svg?: boolean;
    svgFilters?: boolean;
    mathMl?: boolean;
  };
  FORBID_TAGS: string[];
  FORBID_ATTR: string[];
  ALLOWED_URI_REGEXP: RegExp;
}

export function createPurifyConfig(mode: 'text' | 'visual'): PurifyConfig {
  return {
    USE_PROFILES: mode === 'visual'
      ? { html: true, svg: true, svgFilters: true, mathMl: true }
      : { html: true },
    FORBID_TAGS: [...STRICT_PURIFY_POLICY.FORBID_TAGS],
    FORBID_ATTR: [...STRICT_PURIFY_POLICY.FORBID_ATTR],
    ALLOWED_URI_REGEXP: STRICT_PURIFY_POLICY.ALLOWED_URI_REGEXP,
  };
}

export function isExternalLink(href: string): boolean {
  return EXTERNAL_LINK_PATTERN.test(href);
}

export function linkTarget(anchor: Pick<Element, 'getAttribute'>): string {
  return (anchor.getAttribute('href') ?? anchor.getAttribute('xlink:href') ?? '').trim();
}

/**
 * Removes every `href` that is neither an in-document fragment nor an external
 * link, and gives external links without an existing tooltip a `title` preview
 * showing their target URL.
 */
export function neutralizeLinks(container: Pick<Element, 'querySelectorAll'>): void {
  for (const anchor of container.querySelectorAll('a[href], a[xlink\\:href]')) {
    const href = linkTarget(anchor);
    if (!href.startsWith('#') && !isExternalLink(href)) {
      anchor.removeAttribute('href');
      anchor.removeAttribute('xlink:href');
      continue;
    }
    if (isExternalLink(href) && !(anchor.getAttribute('title') ?? '').trim()) {
      anchor.setAttribute('title', href);
    }
  }
}

// Strips CSS comments outside quoted strings so comment-split keywords cannot
// bypass CSS filtering while preserving literal comment tokens inside strings.
export function stripCssCommentsOutsideStrings(css: string): string {
  let out = '';
  let i = 0;
  while (i < css.length) {
    const ch = css[i];
    if (ch === '"' || ch === "'") {
      const end = scanCssString(css, i);
      out += css.slice(i, end);
      i = end;
      continue;
    }
    if (ch === '/' && css[i + 1] === '*') {
      const close = css.indexOf('*/', i + 2);
      i = close === -1 ? css.length : close + 2;
      continue;
    }
    out += ch;
    i += 1;
  }
  return out;
}

// Keep exports self-contained: strip @import rules, image-set()/src()
// functions, and external url(...) targets even when obfuscated with CSS
// comments or backslash escapes.
export function withoutExternalCssUrls(css: string): string {
  const source = stripCssCommentsOutsideStrings(css);
  let out = '';
  let i = 0;

  while (i < source.length) {
    const ch = source[i]!;

    if (ch === '"' || ch === "'") {
      const end = scanCssString(source, i);
      out += source.slice(i, end);
      i = end;
      continue;
    }

    if (ch === '@') {
      const ident = readCssIdentifier(source, i + 1);
      if (ident && ident.decoded.toLowerCase() === 'import') {
        i = skipCssStatement(source, ident.end);
        continue;
      }
      out += ch;
      i += 1;
      continue;
    }

    if (isIdentStart(source, i)) {
      const ident = readCssIdentifier(source, i);
      if (ident) {
        let paren = ident.end;
        while (paren < source.length && isCssWhitespace(source[paren]!)) {
          paren += 1;
        }
        const lower = ident.decoded.toLowerCase();
        if (
          source[paren] === '('
          && (lower === 'url' || lower === 'src' || lower === 'image-set' || lower === '-webkit-image-set')
        ) {
          const close = scanBalancedParens(source, paren);
          const closed = close < source.length && source[close] === ')';
          if (lower === 'url' && closed) {
            const inner = source.slice(paren + 1, close);
            const safeTarget = extractSafeUrlTarget(inner);
            out += safeTarget === undefined
              ? 'none'
              : (safeTarget.startsWith('#') ? `url(${safeTarget})` : `url("${safeTarget}")`);
          } else {
            out += 'none';
          }
          i = closed ? close + 1 : source.length;
          continue;
        }
        out += source.slice(i, ident.end);
        i = ident.end;
        continue;
      }
    }

    out += ch;
    i += 1;
  }

  return out;
}

/**
 * Filters a VML `<v:shape style="...">` declaration list down to a safe
 * geometric allowlist, blocking UI-spoofing styles (`position: fixed`,
 * `z-index`, `inset`, viewport units, huge dimensions, external `url()`, and
 * `!important`).
 */
export function sanitizeVmlStyle(cssText: string): string {
  if (!cssText) {
    return '';
  }
  const stripped = stripCssCommentsOutsideStrings(cssText);
  const kept: string[] = [];

  for (const rawDecl of splitDeclarations(stripped)) {
    const colon = rawDecl.indexOf(':');
    if (colon <= 0) {
      continue;
    }
    const prop = decodeCssEscapes(rawDecl.slice(0, colon)).trim().toLowerCase();
    if (!prop || prop.startsWith('-')) {
      continue;
    }
    const rawValue = rawDecl.slice(colon + 1).replace(/\s*!\s*important\s*$/i, '').trim();
    if (!rawValue) {
      continue;
    }
    const value = decodeCssEscapes(rawValue).replaceAll(/\s+/g, ' ').trim();
    if (!value || /[(){};<>]/.test(value)) {
      continue;
    }
    const lower = value.toLowerCase();

    if (SAFE_VML_LENGTH_PROPS.has(prop)) {
      if (isSafeVmlLength(lower)) {
        kept.push(`${prop}: ${lower}`);
      }
    } else if (prop === 'margin') {
      const parts = lower.split(' ');
      if (parts.length >= 1 && parts.length <= 4 && parts.every(isSafeVmlLength)) {
        kept.push(`${prop}: ${parts.join(' ')}`);
      }
    } else if (prop === 'position' && SAFE_VML_POSITIONS.has(lower)) {
      kept.push(`${prop}: ${lower}`);
    } else if (prop === 'display' && SAFE_VML_DISPLAYS.has(lower)) {
      kept.push(`${prop}: ${lower}`);
    } else if (prop === 'visibility' && SAFE_VML_VISIBILITIES.has(lower)) {
      kept.push(`${prop}: ${lower}`);
    } else if (prop === 'float' && SAFE_VML_FLOATS.has(lower)) {
      kept.push(`${prop}: ${lower}`);
    } else if (prop === 'clear' && SAFE_VML_CLEARS.has(lower)) {
      kept.push(`${prop}: ${lower}`);
    } else if (prop === 'opacity') {
      const parsed = Number(lower);
      if (/^(?:\d+(?:\.\d+)?|\.\d+)$/.test(lower) && Number.isFinite(parsed) && parsed >= 0 && parsed <= 1) {
        kept.push(`${prop}: ${lower}`);
      }
    } else if (prop === 'vertical-align' && (SAFE_VML_VERTICAL_ALIGNS.has(lower) || isSafeVmlLength(lower))) {
      kept.push(`${prop}: ${lower}`);
    }
  }

  return kept.join('; ');
}

function isSafeVmlLength(value: string): boolean {
  if (value === 'auto' || value === '0') {
    return true;
  }
  const match = /^(-?(?:\d+(?:\.\d+)?|\.\d+))(px|pt|pc|in|cm|mm|em|rem|%)$/i.exec(value);
  if (!match) {
    return false;
  }
  const amount = Number(match[1]);
  const unit = match[2]!.toLowerCase();
  if (!Number.isFinite(amount)) {
    return false;
  }
  const pxScale: Record<string, number> = {
    px: 1,
    pt: 4 / 3,
    pc: 16,
    in: 96,
    cm: 96 / 2.54,
    mm: 96 / 25.4,
    em: 16,
    rem: 16,
    '%': 20,
  };
  return Math.abs(amount * (pxScale[unit] ?? 1)) <= MAX_VML_DIMENSION_PX;
}

function splitDeclarations(css: string): string[] {
  const parts: string[] = [];
  let start = 0;
  let i = 0;
  let parenDepth = 0;
  while (i < css.length) {
    const ch = css[i]!;
    if (ch === '"' || ch === "'") {
      i = scanCssString(css, i);
      continue;
    }
    if (ch === '\\') {
      i = decodeCssEscapeAt(css, i).next;
      continue;
    }
    if (ch === '(') {
      parenDepth += 1;
    } else if (ch === ')' && parenDepth > 0) {
      parenDepth -= 1;
    } else if (ch === ';' && parenDepth === 0) {
      parts.push(css.slice(start, i));
      start = i + 1;
    }
    i += 1;
  }
  if (start < css.length) {
    parts.push(css.slice(start));
  }
  return parts;
}

function extractSafeUrlTarget(rawInner: string): string | undefined {
  const trimmed = rawInner.trim();
  if (!trimmed) {
    return undefined;
  }
  let target: string;
  if (trimmed[0] === '"' || trimmed[0] === "'") {
    const end = scanCssString(trimmed, 0);
    if (end !== trimmed.length || trimmed.length < 2 || trimmed[end - 1] !== trimmed[0]) {
      return undefined;
    }
    target = decodeCssEscapes(trimmed.slice(1, end - 1)).trim();
  } else {
    // Reject unquoted URLs with unescaped spaces or quotes (extra url modifiers).
    for (let i = 0; i < trimmed.length; i += 1) {
      const ch = trimmed[i]!;
      if (ch === '\\') {
        i = decodeCssEscapeAt(trimmed, i).next - 1;
        continue;
      }
      if (isCssWhitespace(ch) || ch === '"' || ch === "'" || ch === '(') {
        return undefined;
      }
    }
    target = decodeCssEscapes(trimmed).trim();
  }
  return SAFE_CSS_URL_TARGET.test(target) ? target : undefined;
}

function scanCssString(source: string, start: number): number {
  const quote = source[start];
  let i = start + 1;
  while (i < source.length) {
    const ch = source[i]!;
    if (ch === '\\') {
      i = i + 1 < source.length ? i + 2 : source.length;
      continue;
    }
    if (ch === quote) {
      return i + 1;
    }
    i += 1;
  }
  return source.length;
}

function scanBalancedParens(source: string, openIndex: number): number {
  let depth = 0;
  let i = openIndex;
  while (i < source.length) {
    const ch = source[i]!;
    if (ch === '"' || ch === "'") {
      i = scanCssString(source, i);
      continue;
    }
    if (ch === '\\') {
      i = decodeCssEscapeAt(source, i).next;
      continue;
    }
    if (ch === '(') {
      depth += 1;
    } else if (ch === ')') {
      depth -= 1;
      if (depth === 0) {
        return i;
      }
    }
    i += 1;
  }
  return source.length;
}

function skipCssStatement(source: string, start: number): number {
  let i = start;
  let parenDepth = 0;
  while (i < source.length) {
    const ch = source[i]!;
    if (ch === '"' || ch === "'") {
      i = scanCssString(source, i);
      continue;
    }
    if (ch === '\\') {
      i = decodeCssEscapeAt(source, i).next;
      continue;
    }
    if (ch === '(') {
      parenDepth += 1;
    } else if (ch === ')' && parenDepth > 0) {
      parenDepth -= 1;
    } else if (ch === ';' && parenDepth === 0) {
      return i + 1;
    }
    i += 1;
  }
  return source.length;
}

function isCssWhitespace(ch: string): boolean {
  return ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r' || ch === '\f';
}

function isHexDigit(ch: string): boolean {
  const code = ch.charCodeAt(0);
  return (code >= 48 && code <= 57) || (code >= 65 && code <= 70) || (code >= 97 && code <= 102);
}

function isIdentChar(ch: string): boolean {
  const code = ch.charCodeAt(0);
  return (
    (code >= 48 && code <= 57)
    || (code >= 65 && code <= 90)
    || (code >= 97 && code <= 122)
    || ch === '_'
    || ch === '-'
    || code >= 0x80
  );
}

function isIdentStart(source: string, index: number): boolean {
  const ch = source[index];
  if (!ch) {
    return false;
  }
  if (ch === '\\') {
    const next = source[index + 1];
    return next !== undefined && next !== '\n' && next !== '\r' && next !== '\f';
  }
  const code = ch.charCodeAt(0);
  return (
    (code >= 65 && code <= 90)
    || (code >= 97 && code <= 122)
    || ch === '_'
    || ch === '-'
    || code >= 0x80
  );
}

function readCssIdentifier(source: string, start: number): { decoded: string; end: number } | undefined {
  if (!isIdentStart(source, start)) {
    return undefined;
  }
  let i = start;
  let decoded = '';
  while (i < source.length) {
    const ch = source[i]!;
    if (ch === '\\') {
      const next = source[i + 1];
      if (next === undefined || next === '\n' || next === '\r' || next === '\f') {
        break;
      }
      const esc = decodeCssEscapeAt(source, i);
      decoded += esc.char;
      i = esc.next;
      continue;
    }
    if (isIdentChar(ch)) {
      decoded += ch;
      i += 1;
      continue;
    }
    break;
  }
  return decoded ? { decoded, end: i } : undefined;
}

function decodeCssEscapes(value: string): string {
  let out = '';
  let i = 0;
  while (i < value.length) {
    if (value[i] === '\\') {
      const esc = decodeCssEscapeAt(value, i);
      out += esc.char;
      i = esc.next;
    } else {
      out += value[i];
      i += 1;
    }
  }
  return out;
}

function decodeCssEscapeAt(source: string, index: number): { char: string; next: number } {
  if (index + 1 >= source.length) {
    return { char: '\ufffd', next: source.length };
  }
  const next = source[index + 1]!;
  if (next === '\r' && source[index + 2] === '\n') {
    return { char: '', next: index + 3 };
  }
  if (next === '\n' || next === '\r' || next === '\f') {
    return { char: '', next: index + 2 };
  }
  if (isHexDigit(next)) {
    let end = index + 1;
    while (end < source.length && end < index + 7 && isHexDigit(source[end]!)) {
      end += 1;
    }
    const parsed = Number.parseInt(source.slice(index + 1, end), 16);
    if (source[end] === '\r' && source[end + 1] === '\n') {
      end += 2;
    } else if (end < source.length && isCssWhitespace(source[end]!)) {
      end += 1;
    }
    const valid = parsed > 0 && parsed <= 0x10ffff && !(parsed >= 0xd800 && parsed <= 0xdfff);
    return { char: String.fromCodePoint(valid ? parsed : 0xfffd), next: end };
  }
  return { char: next, next: index + 2 };
}
