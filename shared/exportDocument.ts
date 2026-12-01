import { stripDocumentExtension } from './documentExtensions';
import { VISUAL_CLASS } from './documentTypes';

/**
 * Standalone HTML export. Kept free of DOM, VS Code, and bundler dependencies
 * so the host, webview, and unit tests all share one implementation.
 */

const DOCUMENT_HEAD_START = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  `;

const DOCUMENT_TAIL = '\n</body>\n</html>';

function cspMetaTag(scriptSrc: string): string {
  return `<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; font-src data:; style-src 'unsafe-inline'; script-src ${scriptSrc}; form-action 'none'; base-uri 'none'; object-src 'none';">`;
}

const STRICT_DOCUMENT_HEAD_PREFIX = `${DOCUMENT_HEAD_START}${cspMetaTag("'none'")}`;

/**
 * Fixed script appended only when exporting printable HTML for browser
 * print-to-PDF. Allowed exclusively by its SHA-256 digest in `script-src`.
 */
export const AUTO_PRINT_SCRIPT =
  'window.addEventListener("load", function() { setTimeout(function() { window.print(); }, 400); });';

const SHA256_BASE64_PATTERN = /^[A-Za-z0-9+/]{43}=$/;

/**
 * Attaches the fixed auto-print script and updates the document's own CSP
 * `script-src` to allow only that script's SHA-256 hash.
 *
 * Operates strictly on the template's known head prefix and final closing tail
 * rather than searching for `</body>`, so markup or attribute values inside the
 * document body can never serve as an injection point or alter the CSP.
 */
export function addAutoPrintScript(html: string, scriptSha256: string): string {
  if (!SHA256_BASE64_PATTERN.test(scriptSha256)) {
    throw new RangeError('scriptSha256 must be a base64-encoded SHA-256 digest.');
  }
  if (
    html.length < STRICT_DOCUMENT_HEAD_PREFIX.length + DOCUMENT_TAIL.length
    || !html.startsWith(STRICT_DOCUMENT_HEAD_PREFIX)
    || !html.endsWith(DOCUMENT_TAIL)
  ) {
    return html;
  }
  const inner = html.slice(
    STRICT_DOCUMENT_HEAD_PREFIX.length,
    html.length - DOCUMENT_TAIL.length,
  );
  return `${DOCUMENT_HEAD_START}${cspMetaTag(`'sha256-${scriptSha256}'`)}${inner}\n<script>${AUTO_PRINT_SCRIPT}</script>${DOCUMENT_TAIL}`;
}

export function escapeHtml(value: string): string {
  return value
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#039;');
}

export function createExportDocument(fileName: string, body: string): string {
  const title = escapeHtml(stripDocumentExtension(fileName));
  return `${STRICT_DOCUMENT_HEAD_PREFIX}
  <title>${title}</title>
  <style>
    :root { color-scheme: light dark; }
    body { max-width: 850px; margin: 0 auto; padding: 48px 28px; font: 16px/1.7 system-ui, sans-serif; }
    img { max-width: 100%; height: auto; }
    table { width: 100%; border-collapse: collapse; }
    th, td { border: 1px solid #8888; padding: 0.5rem; text-align: left; }
    pre { overflow: auto; padding: 1rem; background: #8882; }
    blockquote { margin-left: 0; padding-left: 1rem; border-left: 4px solid #8888; }
  </style>
</head>
<body>
${body}${DOCUMENT_TAIL}`;
}

/**
 * Keeps generated CSS from closing the `<style>` element it is written into. A
 * document style name is free text and reaches the stylesheet as a selector, so
 * `</style>` in one would otherwise end the element and let the rest of the name
 * be parsed as markup. The backslash is inert to the HTML tokenizer and only
 * invalidates a selector that was already meaningless.
 */
export function escapeStyleText(css: string): string {
  return css.replaceAll(/<\/(style)/gi, '<\\/$1');
}

/**
 * Standalone HTML built from the rendered page layout rather than the semantic
 * text view: `styles` is the CSS docx-preview generated for the document and
 * `body` its page markup. Images are already inline data URIs, so the result
 * needs no external assets.
 */
export function createPrintDocument(
  fileName: string,
  styles: string,
  body: string,
): string {
  const title = escapeHtml(stripDocumentExtension(fileName));
  return `${STRICT_DOCUMENT_HEAD_PREFIX}
  <title>${title}</title>
  <style>
${escapeStyleText(styles)}
  </style>
  <style>
    /* Last, so these win over the wrapper styling docx-preview generated. */
    html, body { margin: 0; padding: 0; background: #fff; }
    .${VISUAL_CLASS}-wrapper { padding: 24px 0 0; background: #fff; }
    @page { size: auto; margin: 0; }
    @media print {
      .${VISUAL_CLASS}-wrapper { padding: 0 !important; background: #fff !important; }
      .${VISUAL_CLASS}-wrapper > section.${VISUAL_CLASS} {
        margin: 0 !important;
        box-shadow: none !important;
        break-after: page;
        page-break-after: always;
      }
      .${VISUAL_CLASS}-wrapper > section.${VISUAL_CLASS}:last-child {
        break-after: auto;
        page-break-after: auto;
      }
    }
  </style>
</head>
<body>
${body}${DOCUMENT_TAIL}`;
}
