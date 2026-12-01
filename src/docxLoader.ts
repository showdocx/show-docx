import type * as vscode from 'vscode';
import JSZip from 'jszip';
import * as yauzl from 'yauzl';
import {
  DocxFileTooLargeError,
  DocxXmlTooLargeError,
  InvalidDocxError,
  isLikelyDocx,
} from './errors';
import { resolveDocxParts, resolveMainDocumentPath } from './text/ooxmlParts';
import type { DocxPartPaths } from './text/ooxmlParts';

export const DEFAULT_MAX_UNCOMPRESSED_SIZE = 100 * 1024 * 1024;
export const DEFAULT_MAX_ENTRIES = 10000;
export const DEFAULT_MAX_ENTRY_SIZE = 50 * 1024 * 1024;
/**
 * XML is decoded to strings and scanned several times in the extension host,
 * so it is budgeted separately from media, which is only ever copied. These
 * limits are fixed rather than scaled with the file-size setting: a larger
 * setting is for documents with more pictures, not for more markup.
 */
export const DEFAULT_MAX_XML_ENTRY_SIZE = 25 * 1024 * 1024;
export const DEFAULT_MAX_XML_TOTAL_SIZE = 50 * 1024 * 1024;

export interface ZipValidationOptions {
  readonly maxUncompressedSize?: number;
  readonly maxEntries?: number;
  readonly maxEntrySize?: number;
  /** Per-part limit for markup: every part read but media, whatever the media limits are. */
  readonly maxXmlEntrySize?: number;
  /** Combined limit for every markup part in the package. */
  readonly maxXmlTotalSize?: number;
}

export interface DocxPackageOptions extends ZipValidationOptions {
  /**
   * The entries a caller will read. Only these are inflated during
   * validation, and only these can be read from the package afterwards; the
   * rest are still bounded by their declared sizes. A reader of the markup
   * alone need not inflate every picture in the document to look at it.
   */
  readonly entryFilter?: (name: string) => boolean;
}

/**
 * Whether a package entry is named as markup. The XML limits apply to these
 * whatever they hold, and to every other part read too unless it holds media:
 * relationships, not names, say which part is the document, so its name alone
 * cannot exempt markup from the limits.
 */
export function isXmlPartName(name: string): boolean {
  const lower = name.toLowerCase();
  return lower.endsWith('.xml') || lower.endsWith('.rels');
}

/** How much of a part {@link isMediaContent} looks at. */
const MEDIA_SIGNATURE_BYTES = 44;

/**
 * Whether a part's first bytes are those of a binary format a package holds
 * as media or an embedded object, which no reader decodes as text. Anything
 * else is budgeted as markup, so a document part cannot pass for a picture
 * under another name.
 */
export function isMediaContent(head: Uint8Array): boolean {
  const startsWith = (offset: number, ...signature: number[]): boolean =>
    head.byteLength >= offset + signature.length
    && signature.every((byte, index) => head[offset + index] === byte);
  const startsWithText = (offset: number, text: string): boolean =>
    startsWith(offset, ...Array.from(text, (character) => character.charCodeAt(0)));
  return startsWith(0, 0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a) // PNG
    || startsWith(0, 0xff, 0xd8, 0xff) // JPEG
    || startsWithText(0, 'GIF87a') || startsWithText(0, 'GIF89a')
    || startsWithText(0, 'BM') // BMP
    || startsWith(0, 0x49, 0x49, 0x2a, 0x00) || startsWith(0, 0x4d, 0x4d, 0x00, 0x2a) // TIFF
    || startsWith(0, 0x49, 0x49, 0xbc) // JPEG XR (.wdp)
    || (startsWith(0, 0x01, 0x00, 0x00, 0x00) && startsWithText(40, ' EMF')) // EMF
    || startsWith(0, 0xd7, 0xcd, 0xc6, 0x9a) // placeable WMF
    || startsWith(0, 0x01, 0x00, 0x09, 0x00) || startsWith(0, 0x02, 0x00, 0x09, 0x00) // WMF
    || startsWith(0, 0x1f, 0x8b) // gzip (.emz, .wmz)
    || startsWith(0, 0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1) // OLE compound file
    || startsWith(0, 0x50, 0x4b, 0x03, 0x04) // embedded package
    || startsWithText(0, '%PDF-')
    || startsWithText(0, 'RIFF') // WebP, WAV, AVI
    || startsWithText(4, 'ftyp') // MP4, MOV
    || startsWith(0, 0x30, 0x26, 0xb2, 0x75, 0x8e, 0x66, 0xcf, 0x11) // ASF (WMV, WMA)
    || startsWithText(0, 'ID3') || startsWithText(0, 'OggS')
    || startsWith(0, 0x00, 0x01, 0x00, 0x00) || startsWithText(0, 'OTTO') // fonts
    || startsWithText(0, 'ttcf') || startsWithText(0, 'wOFF') || startsWithText(0, 'wOF2');
}

/**
 * Limits for a DOCX that already passed the viewer's compressed-size setting.
 * The expansion budget accommodates normal compressed XML and media while the
 * per-entry limit keeps one member from monopolizing memory.
 */
export function zipValidationOptionsFor(maxFileSize: number): Required<ZipValidationOptions> {
  const sourceLimit = Number.isFinite(maxFileSize) && maxFileSize > 0
    ? maxFileSize
    : DEFAULT_MAX_UNCOMPRESSED_SIZE;
  return {
    maxUncompressedSize: Math.max(DEFAULT_MAX_UNCOMPRESSED_SIZE, sourceLimit * 2),
    maxEntries: DEFAULT_MAX_ENTRIES,
    maxEntrySize: Math.max(DEFAULT_MAX_ENTRY_SIZE, sourceLimit),
    maxXmlEntrySize: DEFAULT_MAX_XML_ENTRY_SIZE,
    maxXmlTotalSize: DEFAULT_MAX_XML_TOTAL_SIZE,
  };
}

export interface DocxFileHost {
  stat(uri: vscode.Uri): PromiseLike<{ size: number }>;
  readFile(uri: vscode.Uri): PromiseLike<Uint8Array>;
}

export async function loadValidatedDocx(
  uri: vscode.Uri,
  maxSize: number,
  host: DocxFileHost,
): Promise<Uint8Array> {
  const stat = await host.stat(uri);
  assertWithinSizeLimit(stat.size, maxSize);

  const data = await host.readFile(uri);
  return validateDocxBytes(data, maxSize);
}

/** The checks that do not need a file on disk, for bytes from any source. */
export function validateDocxBytes(data: Uint8Array, maxSize: number): Uint8Array {
  assertWithinSizeLimit(data.byteLength, maxSize);
  if (!isLikelyDocx(data)) {
    throw new InvalidDocxError();
  }
  return data;
}

function assertWithinSizeLimit(size: number, maxSize: number): void {
  if (size > maxSize) {
    throw new DocxFileTooLargeError(size, maxSize);
  }
}

/**
 * What validation found the package's markup to take, so a part it took for
 * media is held to the XML limits too once a reader decodes it as text.
 */
export class TextBudget {
  private readonly charged = new Set<string>();

  public constructor(
    private readonly mediaSizes: ReadonlyMap<string, number>,
    private textSize: number,
    private readonly maxEntrySize: number,
    private readonly maxTotalSize: number,
  ) {}

  public chargeText(name: string): void {
    const size = this.mediaSizes.get(name);
    if (size === undefined || this.charged.has(name)) {return;}
    if (size > this.maxEntrySize) {throw new DocxXmlTooLargeError(name, this.maxEntrySize);}
    if (this.textSize + size > this.maxTotalSize) {throw new DocxXmlTooLargeError(undefined, this.maxTotalSize);}
    this.textSize += size;
    this.charged.add(name);
  }
}

/**
 * One validated, read-only view of a Word package, shared by every reader of
 * one loaded document so the archive is validated and opened once. Each part
 * is decoded at most once while cached, and nothing here modifies the archive:
 * a caller that rewrites parts builds a new package from `data` instead.
 */
export class DocxPackage {
  private readonly textCache = new Map<string, Promise<string | undefined>>();
  private partsValue: Promise<DocxPartPaths> | undefined;

  private constructor(
    private readonly zip: JSZip,
    /** The bytes the package was read from. */
    public readonly data: Uint8Array,
    private readonly readable: ((name: string) => boolean) | undefined,
    private readonly budget: TextBudget | undefined,
  ) {}

  /** Wraps an archive the caller validated (or built) itself. */
  public static fromZip(zip: JSZip, data: Uint8Array): DocxPackage {
    return new DocxPackage(zip, data, undefined, undefined);
  }

  /** For {@link loadDocxPackage}: an archive validated only where `readable` says. */
  public static fromValidatedZip(
    zip: JSZip,
    data: Uint8Array,
    readable: ((name: string) => boolean) | undefined,
    budget?: TextBudget,
  ): DocxPackage {
    return new DocxPackage(zip, data, readable, budget);
  }

  /** Whether every entry was validated, as anything handing `data` to another reader needs. */
  public get complete(): boolean {
    return this.readable === undefined;
  }

  /** The names of the files in the package, without directories. */
  public get fileNames(): string[] {
    return Object.keys(this.zip.files).filter((name) => this.zip.files[name]?.dir === false);
  }

  /** The package's parts as its relationships define them, resolved once. */
  public parts(): Promise<DocxPartPaths> {
    this.partsValue ??= resolveDocxParts(this.zip);
    return this.partsValue;
  }

  /** A part's text, or undefined when there is no such part. */
  public readText(name: string): Promise<string | undefined> {
    const cached = this.textCache.get(name);
    if (cached) {
      return cached;
    }
    let text: Promise<string | undefined>;
    try {
      const file = this.fileFor(name);
      // Media is budgeted as media, until a reader decodes it as text.
      if (file) {this.budget?.chargeText(file.name);}
      text = file ? file.async('text') : Promise.resolve(undefined);
    } catch (error: unknown) {
      return Promise.reject(error instanceof Error ? error : new Error(String(error)));
    }
    this.textCache.set(name, text);
    // A failed read is not remembered, so the next reader tries again.
    void text.catch(() => {
      if (this.textCache.get(name) === text) {
        this.textCache.delete(name);
      }
    });
    return text;
  }

  /** A part's bytes, read afresh: binary parts are copied out, not kept. */
  public async readBytes(name: string): Promise<Uint8Array | undefined> {
    const file = this.fileFor(name);
    return file ? file.async('uint8array') : undefined;
  }

  /** Lets go of decoded text that a long-lived holder no longer needs. */
  public clearCache(): void {
    this.textCache.clear();
  }

  private fileFor(name: string): JSZip.JSZipObject | undefined {
    const file = this.zip.file(name);
    if (!file || file.dir) {
      return undefined;
    }
    if (this.readable && !this.readable(file.name)) {
      throw new Error(`DOCX entry "${file.name}" was not validated for reading.`);
    }
    return file;
  }
}

/**
 * Validates a package's expansion and opens it once, for every reader of one
 * loaded document. With `entryFilter`, only the matching entries are inflated
 * during validation and only they can be read afterwards.
 */
export async function loadDocxPackage(
  data: Uint8Array,
  options: DocxPackageOptions = {},
): Promise<DocxPackage> {
  const { zip, budget } = await openValidatedZip(data, options, options.entryFilter);
  return DocxPackage.fromValidatedZip(zip, data, options.entryFilter, budget);
}

export async function loadAndValidateZip(
  data: Uint8Array,
  options: ZipValidationOptions = {},
): Promise<JSZip> {
  return (await openValidatedZip(data, options, undefined)).zip;
}

async function openValidatedZip(
  data: Uint8Array,
  options: ZipValidationOptions,
  entryFilter: ((name: string) => boolean) | undefined,
): Promise<{ readonly zip: JSZip; readonly budget: TextBudget }> {
  const maxUncompressedSize = options.maxUncompressedSize
    ?? Math.max(DEFAULT_MAX_UNCOMPRESSED_SIZE, data.byteLength * 4);
  const maxEntrySize = options.maxEntrySize
    ?? Math.max(DEFAULT_MAX_ENTRY_SIZE, data.byteLength);
  const budget = await validateZipExpansion(data, {
    maxUncompressedSize,
    maxEntries: options.maxEntries ?? DEFAULT_MAX_ENTRIES,
    maxEntrySize,
    maxXmlEntrySize: Math.min(options.maxXmlEntrySize ?? DEFAULT_MAX_XML_ENTRY_SIZE, maxEntrySize),
    maxXmlTotalSize: Math.min(options.maxXmlTotalSize ?? DEFAULT_MAX_XML_TOTAL_SIZE, maxUncompressedSize),
  }, entryFilter);
  const zip = await JSZip.loadAsync(data);
  const mainDocument = await resolveMainDocumentPath(zip);
  if (!mainDocument) {
    throw new Error('The ZIP archive is not a Word document: main document part is missing.');
  }
  return { zip, budget };
}

/**
 * Checks declared sizes before opening each entry, then counts decompressed
 * bytes while yauzl streams them. JSZip's async extraction materializes an
 * entire entry before a caller can enforce a limit, which defeats a ZIP-bomb
 * guard. Entry sizes are verified by yauzl as the stream reaches its end.
 * Entries outside `entryFilter` are bounded by their declared sizes only, and
 * the package never lets them be read.
 */
function validateZipExpansion(
  data: Uint8Array,
  limits: Required<ZipValidationOptions>,
  entryFilter: ((name: string) => boolean) | undefined,
): Promise<TextBudget> {
  const { maxUncompressedSize, maxEntries, maxEntrySize, maxXmlEntrySize, maxXmlTotalSize } = limits;
  return new Promise((resolve, reject) => {
    let archive: yauzl.ZipFile | undefined;
    let settled = false;
    let totalUncompressedSize = 0;
    let totalXmlSize = 0;
    const mediaSizes = new Map<string, number>();

    const fail = (error: Error): void => {
      if (settled) {return;}
      settled = true;
      archive?.close();
      reject(error);
    };
    const succeed = (): void => {
      if (settled) {return;}
      settled = true;
      resolve(new TextBudget(mediaSizes, totalXmlSize, maxXmlEntrySize, maxXmlTotalSize));
    };

    const buffer = Buffer.from(data.buffer, data.byteOffset, data.byteLength);
    void yauzl.fromBufferPromise(buffer, {
      lazyEntries: true,
      validateEntrySizes: true,
      strictFileNames: true,
    }).then((zip) => {
      archive = zip;
      if (zip.entryCount > maxEntries) {
        fail(new Error(`DOCX archive contains too many entries (${zip.entryCount}, max allowed: ${maxEntries}).`));
        return;
      }

      zip.on('error', fail);
      zip.on('end', succeed);
      zip.on('entry', (entry) => {
        if (settled) {return;}
        if (entry.uncompressedSize > maxEntrySize) {
          fail(new Error(`DOCX entry "${entry.fileName}" exceeds maximum allowed uncompressed size (${entry.uncompressedSize} bytes).`));
          return;
        }
        totalUncompressedSize += entry.uncompressedSize;
        if (totalUncompressedSize > maxUncompressedSize) {
          fail(new Error(`DOCX total uncompressed size exceeds maximum allowed limit (${totalUncompressedSize} bytes).`));
          return;
        }
        // A part's declared size counts toward the XML limits as soon as it is
        // known to be markup: from its name, or from its first bytes.
        const countAsXml = (): DocxXmlTooLargeError | undefined => {
          if (entry.uncompressedSize > maxXmlEntrySize) {return new DocxXmlTooLargeError(entry.fileName, maxXmlEntrySize);}
          totalXmlSize += entry.uncompressedSize;
          return totalXmlSize > maxXmlTotalSize ? new DocxXmlTooLargeError(undefined, maxXmlTotalSize) : undefined;
        };
        const namedXml = !entry.fileName.endsWith('/') && isXmlPartName(entry.fileName);
        if (namedXml) {
          const tooLarge = countAsXml();
          if (tooLarge) {
            fail(tooLarge);
            return;
          }
        }
        if (entry.fileName.endsWith('/') || (entryFilter && !entryFilter(entry.fileName))) {
          zip.readEntry();
          return;
        }

        void zip.openReadStreamPromise(entry).then(async (stream) => {
          let entryBytes = 0;
          let isXml = namedXml;
          // The first bytes of a part not named as markup, kept until they
          // say whether it holds media; undefined once that is known.
          let head: Buffer | undefined = namedXml ? undefined : Buffer.alloc(0);
          const classify = (): void => {
            if (!head) {return;}
            const media = isMediaContent(head);
            head = undefined;
            if (media) {
              mediaSizes.set(entry.fileName, entry.uncompressedSize);
              return;
            }
            isXml = true;
            const tooLarge = countAsXml();
            if (tooLarge) {throw tooLarge;}
          };
          const checkExpansion = (): void => {
            if (entryBytes > maxEntrySize || totalUncompressedSize - entry.uncompressedSize + entryBytes > maxUncompressedSize) {
              throw new Error(`DOCX entry "${entry.fileName}" exceeded its allowed uncompressed size while reading.`);
            }
            if (isXml && entryBytes > maxXmlEntrySize) {
              throw new DocxXmlTooLargeError(entry.fileName, maxXmlEntrySize);
            }
            if (isXml && totalXmlSize - entry.uncompressedSize + entryBytes > maxXmlTotalSize) {
              throw new DocxXmlTooLargeError(undefined, maxXmlTotalSize);
            }
          };
          try {
            for await (const chunk of stream) {
              const bytes = chunk as Buffer;
              entryBytes += bytes.byteLength;
              if (head) {
                head = Buffer.concat([head, bytes.subarray(0, MEDIA_SIGNATURE_BYTES - head.byteLength)]);
                if (head.byteLength >= MEDIA_SIGNATURE_BYTES) {classify();}
              }
              checkExpansion();
            }
            // A part shorter than a signature is judged by what it has.
            classify();
            checkExpansion();
          } catch (error: unknown) {
            stream.destroy();
            throw error;
          }
          if (!settled) {zip.readEntry();}
        }).catch((error: unknown) => {
          fail(error instanceof Error ? error : new Error(String(error)));
        });
      });
      zip.readEntry();
    }).catch((error: unknown) => {
      fail(error instanceof Error ? error : new Error(String(error)));
    });
  });
}
