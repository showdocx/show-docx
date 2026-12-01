import type * as Mammoth from 'mammoth';
import type JSZip from 'jszip';
import { fingerprintBytes } from './fingerprint';
import { DIFF_IMAGE_SIZE_ATTRIBUTE, DIFF_IMAGE_TYPE_ATTRIBUTE, htmlToText } from './htmlToText';
import type { TextOptions } from './htmlToText';
import { DocxPackage, loadDocxPackage } from '../docxLoader';
import type { ZipValidationOptions } from '../docxLoader';
import { getVisibleTextPartPaths } from './ooxmlParts';
import {
  hasReferencedHiddenStyles,
  hasTouchedHiddenStyles,
  readHiddenStyleInfo,
  removeHiddenRuns,
} from './hiddenText';
import {
  propagateXmlnsToTopLevelElements,
  removeWordElements,
  resolveAlternateContent,
  scanScopedXmlTags,
} from './xmlScanner';

/**
 * Converts a DOCX to readable text in the extension host, for the callers that
 * have no webview to render in: the diff editor, and the language model tool.
 */

/**
 * Keeps a document's own heading and title styles recognizable, so a diff shows
 * where in the document a change landed rather than a wall of paragraphs.
 */
const HIDDEN_PROPERTIES = new Set(['vanish', 'specVanish']);

const STYLE_MAP = [
  "p[style-name='Title'] => h1:fresh",
  "p[style-name='Subtitle'] => p:fresh",
  "p[style-name='Quote'] => blockquote:fresh",
  "p[style-name='Intense Quote'] => blockquote:fresh",
];

type MammothModule = typeof Mammoth;
type JSZipConstructor = typeof JSZip;

let mammothPromise: Promise<MammothModule> | undefined;
let jszipPromise: Promise<JSZipConstructor> | undefined;

function loadMammoth(): Promise<MammothModule> {
  if (!mammothPromise) {
    mammothPromise = import('mammoth').then((mod) => {
      const candidate = mod as MammothModule & { readonly default?: MammothModule };
      return candidate.default ?? candidate;
    });
    void mammothPromise.catch(() => {
      mammothPromise = undefined;
    });
  }
  return mammothPromise;
}

function loadJSZip(): Promise<JSZipConstructor> {
  if (!jszipPromise) {
    jszipPromise = import('jszip').then((mod) => {
      const candidate = mod as JSZipConstructor & { readonly default?: JSZipConstructor };
      return candidate.default ?? candidate;
    });
    void jszipPromise.catch(() => {
      jszipPromise = undefined;
    });
  }
  return jszipPromise;
}

export interface DocxTextResult {
  readonly text: string;
  /** Conversion warnings, for the log channel. Never part of the text itself. */
  readonly messages: string[];
}

async function preprocessDocxData(
  data: Uint8Array | DocxPackage,
  zipOptions?: ZipValidationOptions,
): Promise<Buffer> {
  const docx = data instanceof DocxPackage ? data : await loadDocxPackage(data, zipOptions);
  const prepared = await prepareVisibleDocxBytes(docx, true);
  return Buffer.from(prepared.buffer, prepared.byteOffset, prepared.byteLength);
}

/**
 * Surfaces DrawingML text boxes (`w:txbxContent` inside `w:drawing`) as sibling
 * `w:pict` blocks for mammoth. Mammoth reads `w:txbxContent` inside `w:pict`,
 * whereas its `wp:anchor`/`wp:inline` reader only extracts `a:blip` images and
 * drops text-box paragraphs after `mc:AlternateContent` resolves to `mc:Choice`.
 */
function promoteDrawingTextBoxes(xml: string, depth = 0): string {
  if (depth >= 16 || !xml.includes('drawing') || !xml.includes('txbxContent')) {
    return xml;
  }
  const output: string[] = [];
  let cursor = 0;
  let drawingDepth = 0;
  let pictDepth = 0;
  let txbxDepth = 0;
  let txbxStart: number | undefined;
  let drawingBindings: ReadonlyMap<string, string> | undefined;
  let drawingHadXmlns = false;
  let currentBoxes: string[] = [];
  let changed = false;

  for (const tag of scanScopedXmlTags(xml)) {
    if (!tag.isWord) {continue;}
    if (tag.closing) {
      if (tag.localName === 'txbxContent' && drawingDepth > 0 && pictDepth === 0 && txbxDepth > 0) {
        txbxDepth -= 1;
        if (txbxDepth === 0 && txbxStart !== undefined) {
          currentBoxes.push(xml.slice(txbxStart, tag.end));
          txbxStart = undefined;
        }
      } else if (tag.localName === 'pict' && pictDepth > 0) {
        pictDepth -= 1;
      } else if (tag.localName === 'drawing' && drawingDepth > 0) {
        drawingDepth -= 1;
        if (drawingDepth === 0 && currentBoxes.length > 0) {
          const pictName = tag.prefix !== '' ? `${tag.prefix}:pict` : 'pict';
          const promotedBody = currentBoxes.map((box) => promoteDrawingTextBoxes(box, depth + 1)).join('');
          const rawPict = `<${pictName}>${promotedBody}</${pictName}>`;
          const pictBlock = drawingHadXmlns && drawingBindings
            ? propagateXmlnsToTopLevelElements(rawPict, drawingBindings)
            : rawPict;
          output.push(xml.slice(cursor, tag.end), pictBlock);
          cursor = tag.end;
          currentBoxes = [];
          drawingBindings = undefined;
          drawingHadXmlns = false;
          changed = true;
        } else if (drawingDepth === 0) {
          drawingBindings = undefined;
          drawingHadXmlns = false;
        }
      }
      continue;
    }

    if (tag.selfClosing) {continue;}
    if (tag.localName === 'drawing') {
      if (drawingDepth === 0) {
        drawingHadXmlns = tag.attributes.includes('xmlns');
        drawingBindings = drawingHadXmlns ? tag.activeBindings() : undefined;
      }
      drawingDepth += 1;
    } else if (tag.localName === 'pict') {
      pictDepth += 1;
    } else if (tag.localName === 'txbxContent' && drawingDepth > 0 && pictDepth === 0) {
      if (txbxDepth === 0) {txbxStart = tag.start;}
      txbxDepth += 1;
    }
  }

  if (!changed) {return xml;}
  output.push(xml.slice(cursor));
  return output.join('');
}

interface LoadedZipObject extends JSZip.JSZipObject {
  readonly _data?: {
    readonly compression?: {
      readonly magic?: string;
    };
  };
}

/**
 * Keeps untouched archive entries in their original storage format when JSZip
 * regenerates a package. JSZip loads entries with `options.compression = null`,
 * so passing `compression: 'DEFLATE'` to `generateAsync` would otherwise
 * deflate every `STORE` entry (such as large media in `word/media/`) from
 * scratch instead of streaming its existing bytes. `_data.compression.magic`
 * is an unexported JSZip internal field; if it is absent, this function safely
 * leaves the entry options unchanged.
 */
function preserveEntryCompression(zip: JSZip): void {
  for (const entry of Object.values(zip.files) as LoadedZipObject[]) {
    if (entry.dir) {continue;}
    const magic = entry._data?.compression?.magic;
    if (magic === '\x00\x00') {
      entry.options.compression = 'STORE';
    } else if (magic === '\x08\x00') {
      entry.options.compression = 'DEFLATE';
    }
  }
}

/**
 * Resolves alternate content and removes hidden runs before any renderer sees
 * the package. The archive given is only read: a package that needs rewriting
 * comes back as new bytes, so other readers of the same archive still see the
 * document as it was stored.
 */
export async function makeVisibleDocxBytes(data: Uint8Array, source: JSZip | DocxPackage): Promise<Uint8Array> {
  return prepareVisibleDocxBytes(source instanceof DocxPackage ? source : DocxPackage.fromZip(source, data), false);
}

async function prepareVisibleDocxBytes(
  docx: DocxPackage,
  promoteTextBoxes: boolean,
): Promise<Uint8Array> {
  // The bytes go on to a renderer that reads every entry, pictures included.
  if (!docx.complete) {
    throw new Error('Preparing a DOCX for rendering needs a package validated in full.');
  }
  const parts = await docx.parts();
  const stylesXml = parts.styles ? (await docx.readText(parts.styles) ?? '') : '';
  const styles = readHiddenStyleInfo(stylesXml);
  const replacements = new Map<string, string>();
  const styleReferenceXmls: string[] = [];
  const textParts = getVisibleTextPartPaths(parts, {
    includeHeadersAndFooters: true,
    includeComments: true,
  });
  for (const name of textParts) {
    const originalXml = await docx.readText(name);
    if (originalXml === undefined) {continue;}
    const resolvedXml = resolveAlternateContent(originalXml);
    styleReferenceXmls.push(resolvedXml);
    let visibleXml = removeWordElements(removeHiddenRuns(resolvedXml, styles), HIDDEN_PROPERTIES);
    if (promoteTextBoxes) {
      visibleXml = promoteDrawingTextBoxes(visibleXml);
    }
    if (visibleXml !== originalXml) {
      replacements.set(name, visibleXml);
    }
  }
  // Numbering levels (w:lvl) can reference paragraph styles via w:pStyle without
  // any direct pStyle in the document body. Inspect numbering.xml for style
  // references only when styles.xml defines touched hidden styles, without modifying it.
  if (replacements.size === 0 && hasTouchedHiddenStyles(styles) && parts.numbering) {
    const numberingXml = await docx.readText(parts.numbering);
    if (numberingXml !== undefined) {
      styleReferenceXmls.push(numberingXml);
    }
  }
  // Visibility has been resolved above, including style toggles and direct
  // overrides. Renderers must not reinterpret the remaining visible runs using
  // their own incomplete implementations of Word's hidden-text inheritance.
  if (parts.styles && (replacements.size > 0 || hasReferencedHiddenStyles(styleReferenceXmls, styles))) {
    const visibleStyles = removeWordElements(stylesXml, HIDDEN_PROPERTIES);
    if (visibleStyles !== stylesXml) {
      replacements.set(parts.styles, visibleStyles);
    }
  }
  if (replacements.size === 0) {return docx.data;}
  // A private copy of the archive takes the rewritten parts. Loading only reads
  // the central directory; untouched entries keep their stored bytes as they are.
  const JSZip = await loadJSZip();
  const output = await JSZip.loadAsync(docx.data);
  for (const [name, xml] of replacements) {
    output.file(name, xml);
  }
  preserveEntryCompression(output);
  return output.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 1 } });
}

export async function convertDocxToText(
  data: Uint8Array | DocxPackage,
  options: TextOptions = {},
  zipOptions?: ZipValidationOptions,
): Promise<DocxTextResult> {
  const buffer = await preprocessDocxData(data, zipOptions);
  const mammoth = await loadMammoth();
  const result = await mammoth.convertToHtml(
    { buffer },
    {
      styleMap: STYLE_MAP,
      // An image reaches the HTML as a digest of its own bytes. Inlining the
      // base64 instead would put megabytes through the converter and into a
      // document nobody can read, for content a diff can only report as
      // changed or unchanged anyway.
      convertImage: mammoth.images.imgElement(async (image) => {
        const bytes = new Uint8Array(await image.readAsArrayBuffer());
        const attributes: { src: string } & Record<string, string> = {
          src: `docx-image:${fingerprintBytes(bytes)}`,
        };
        if (options.forDiff) {
          // What a reviewer can tell two pictures apart by. Only the diff
          // text shows these, so every other caller's text is unchanged.
          attributes[DIFF_IMAGE_TYPE_ATTRIBUTE] = image.contentType;
          attributes[DIFF_IMAGE_SIZE_ATTRIBUTE] = String(bytes.byteLength);
        }
        return attributes;
      }),
    },
  );

  return {
    text: htmlToText(result.value, options),
    messages: result.messages.map((message) => message.message),
  };
}

/**
 * The document as unformatted text: one paragraph per line, no markers at all.
 * For pasting somewhere that would show Markdown syntax rather than render it.
 */
export async function convertDocxToPlainText(
  data: Uint8Array | DocxPackage,
  zipOptions?: ZipValidationOptions,
): Promise<DocxTextResult> {
  const buffer = await preprocessDocxData(data, zipOptions);
  const mammoth = await loadMammoth();
  const result = await mammoth.extractRawText({
    buffer,
  });
  const text = result.value
    .replaceAll('\r\n', '\n')
    .split('\n')
    .map((line) => line.trimEnd())
    .join('\n')
    .replaceAll(/\n{3,}/g, '\n\n')
    .trim();

  return {
    text: text === '' ? '' : `${text}\n`,
    messages: result.messages.map((message) => message.message),
  };
}
