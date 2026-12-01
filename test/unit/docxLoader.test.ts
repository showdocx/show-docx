import { strict as assert } from 'node:assert';
import { readFile } from 'node:fs/promises';
import * as path from 'node:path';
import type * as vscode from 'vscode';
import JSZip from 'jszip';
import { describe, it } from 'mocha';
import {
  DocxPackage,
  isMediaContent,
  isXmlPartName,
  loadAndValidateZip,
  loadDocxPackage,
  loadValidatedDocx,
  zipValidationOptionsFor,
  type DocxFileHost,
} from '../../src/docxLoader';
import { DocxFileTooLargeError, DocxXmlTooLargeError, InvalidDocxError } from '../../src/errors';
import { convertDocxToText, makeVisibleDocxBytes } from '../../src/text/docxText';
import { readDocumentProperties, readMedia } from '../../src/text/documentFacts';
import { readDocumentStructure } from '../../src/text/documentStructure';
import { extractSearchText } from '../../src/text/searchText';

const uri = { toString: () => 'file:///sample.docx' } as vscode.Uri;
const validDocx = Uint8Array.from([0x50, 0x4b, 0x03, 0x04, 0x01]);

describe('loadValidatedDocx', () => {
  it('loads a valid DOCX within the configured limit', async () => {
    const host = createHost(validDocx, validDocx.byteLength);

    const data = await loadValidatedDocx(uri, 100, host);

    assert.deepEqual([...data], [...validDocx]);
  });

  it('rejects a file whose stat size exceeds the limit without reading it', async () => {
    let read = false;
    const host: DocxFileHost = {
      stat: async () => ({ size: 101 }),
      readFile: async () => {
        read = true;
        return validDocx;
      },
    };

    await assert.rejects(
      loadValidatedDocx(uri, 100, host),
      DocxFileTooLargeError,
    );
    assert.equal(read, false);
  });

  it('rejects a file that grows beyond the limit between stat and read', async () => {
    const host = createHost(new Uint8Array(101).fill(0x50), 50);

    await assert.rejects(
      loadValidatedDocx(uri, 100, host),
      DocxFileTooLargeError,
    );
  });

  it('rejects empty and invalid files', async () => {
    for (const data of [new Uint8Array(), Uint8Array.from([1, 2, 3, 4])]) {
      await assert.rejects(
        loadValidatedDocx(uri, 100, createHost(data, data.byteLength)),
        InvalidDocxError,
      );
    }
  });
});

function createHost(data: Uint8Array, statSize: number): DocxFileHost {
  return {
    stat: async () => ({ size: statSize }),
    readFile: async () => data,
  };
}

describe('loadAndValidateZip main document resolution via _rels/.rels', () => {
  const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const OFFICE_DOC_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
  const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  it('accepts a package whose main document is redirected via _rels/.rels without word/document.xml', async () => {
    const zip = new JSZip();
    zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8"?>`
      + `<r:Relationships xmlns:r="${RELS_NS}">`
      + `<r:Relationship Id="rId1" Type="${OFFICE_DOC_TYPE}" Target="custom/body.xml"/>`
      + '</r:Relationships>');
    zip.file('custom/body.xml', `<w:document xmlns:w="${WORD_NS}"><w:body><w:p><w:r><w:t>ok</w:t></w:r></w:p></w:body></w:document>`);
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

    const loaded = await loadAndValidateZip(bytes);
    assert.ok(loaded.file('custom/body.xml'));
    assert.equal(loaded.file('word/document.xml'), null);
  });

  it('rejects a package whose _rels/.rels points only to an external or escaping target', async () => {
    const zip = new JSZip();
    zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8"?>`
      + `<Relationships xmlns="${RELS_NS}">`
      + `<Relationship Id="rId1" Type="${OFFICE_DOC_TYPE}" Target="https://example.invalid/doc.xml" TargetMode="External"/>`
      + `<Relationship Id="rId2" Type="${OFFICE_DOC_TYPE}" Target="../outside.xml"/>`
      + '</Relationships>');
    zip.file('other.xml', '<root/>');
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

    await assert.rejects(loadAndValidateZip(bytes), /not a Word document/);
  });
});

const FIXTURES = path.join(__dirname, '..', '..', '..', 'test', 'fixtures');
const W_NAMESPACE = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const MEGABYTE = 1024 * 1024;
const LOCAL_HEADER = Buffer.from([0x50, 0x4b, 0x03, 0x04]);
const CENTRAL_HEADER = Buffer.from([0x50, 0x4b, 0x01, 0x02]);

/**
 * Rewrites the uncompressed size an entry declares, in both its local and
 * central headers, leaving the compressed data as it is. A ZIP bomb lies
 * about its size this way so a check of the headers alone lets it through.
 */
function forgeDeclaredSize(data: Uint8Array, entryName: string, declared: number): Uint8Array {
  const buffer = Buffer.from(data);
  const name = Buffer.from(entryName);
  let patched = 0;
  for (let offset = buffer.indexOf(LOCAL_HEADER); offset >= 0; offset = buffer.indexOf(LOCAL_HEADER, offset + 4)) {
    const nameLength = buffer.readUInt16LE(offset + 26);
    if (buffer.subarray(offset + 30, offset + 30 + nameLength).equals(name)) {
      buffer.writeUInt32LE(declared, offset + 22);
      patched += 1;
    }
  }
  for (let offset = buffer.indexOf(CENTRAL_HEADER); offset >= 0; offset = buffer.indexOf(CENTRAL_HEADER, offset + 4)) {
    const nameLength = buffer.readUInt16LE(offset + 28);
    if (buffer.subarray(offset + 46, offset + 46 + nameLength).equals(name)) {
      buffer.writeUInt32LE(declared, offset + 24);
      patched += 1;
    }
  }
  assert.equal(patched, 2, `expected one local and one central header for ${entryName}`);
  return new Uint8Array(buffer);
}

async function emptyDocx(): Promise<JSZip> {
  return JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
}

/** A body of filler that compresses to almost nothing, as a ZIP bomb's would. */
function paddedDocument(bytes: number): string {
  const open = `<w:document ${W_NAMESPACE}><w:body><w:p><w:r><w:t>`;
  const close = '</w:t></w:r></w:p></w:body></w:document>';
  return open + 'x'.repeat(Math.max(0, bytes - open.length - close.length)) + close;
}

describe('XML expansion limits', () => {
  it('rejects a small package whose document.xml expands past the XML limit, though media that size is allowed', async function () {
    this.timeout(15_000);
    const zip = await emptyDocx();
    zip.file('word/document.xml', paddedDocument(26 * MEGABYTE));
    const data = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 9 } });
    assert.ok(data.byteLength < MEGABYTE, `expected a small package, got ${data.byteLength} bytes`);

    // Well within the media limits that a 500 MB file-size setting allows.
    await assert.rejects(
      loadAndValidateZip(data, zipValidationOptionsFor(500 * MEGABYTE)),
      (error: unknown) => error instanceof DocxXmlTooLargeError
        && error instanceof InvalidDocxError
        && error.partName === 'word/document.xml'
        && error.message.includes('word/document.xml')
        && error.message.includes('25 MB'),
    );
    // Every reader that opens bytes itself is held to the same limit.
    await assert.rejects(extractSearchText(data), DocxXmlTooLargeError);
    await assert.rejects(readDocumentStructure(data), DocxXmlTooLargeError);
    await assert.rejects(convertDocxToText(data), DocxXmlTooLargeError);
  });

  it('rejects XML parts that are each within the part limit but together exceed the total', async () => {
    const zip = await emptyDocx();
    zip.file('word/document.xml', paddedDocument(600 * 1024));
    zip.file('customXml/item1.xml', `<root>${'y'.repeat(600 * 1024)}</root>`);
    const data = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

    await assert.rejects(
      loadAndValidateZip(data, { maxXmlEntrySize: MEGABYTE, maxXmlTotalSize: MEGABYTE }),
      (error: unknown) => error instanceof DocxXmlTooLargeError && error.partName === undefined,
    );
    const loaded = await loadAndValidateZip(data, { maxXmlEntrySize: MEGABYTE, maxXmlTotalSize: 2 * MEGABYTE });
    assert.ok(loaded.file('customXml/item1.xml'));
  });

  it('counts relationship parts as markup and media as not', () => {
    assert.ok(isXmlPartName('_rels/.rels'));
    assert.ok(isXmlPartName('word/_rels/document.xml.rels'));
    assert.ok(isXmlPartName('[Content_Types].xml'));
    assert.ok(isXmlPartName('WORD/DOCUMENT.XML'));
    assert.ok(!isXmlPartName('word/media/image1.png'));
  });

  /** A package whose relationships name `mainName` as the document, holding `body`. */
  async function redirectedDocx(mainName: string, body: string | Uint8Array): Promise<Uint8Array> {
    const zip = await emptyDocx();
    zip.remove('word/document.xml');
    zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?>'
      + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"'
      + ` Target="${mainName}"/></Relationships>`);
    zip.file(mainName, body);
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  }

  const PNG_SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
  const xmlLimits = { maxXmlEntrySize: MEGABYTE, maxXmlTotalSize: 2 * MEGABYTE };

  it('holds markup to the XML limits whatever its part is named', async () => {
    for (const name of ['word/body.bin', 'word/media/body.png', 'word/document']) {
      const data = await redirectedDocx(name, paddedDocument(2 * MEGABYTE));
      await assert.rejects(
        loadAndValidateZip(data, xmlLimits),
        (error: unknown) => error instanceof DocxXmlTooLargeError && error.partName === name,
        name,
      );
      await assert.rejects(
        loadDocxPackage(data, { ...xmlLimits, entryFilter: () => true }),
        DocxXmlTooLargeError,
        name,
      );
      // Within the limit, the same part is read as the document it is.
      const small = await loadDocxPackage(await redirectedDocx(name, paddedDocument(1024)), xmlLimits);
      assert.ok((await small.readText(name))?.includes('w:document'), name);
    }
  });

  it('counts markup under another name toward the XML total, by its declared and its inflated size', async () => {
    const zip = await emptyDocx();
    zip.file('word/document.xml', paddedDocument(600 * 1024));
    zip.file('word/embeddings/part.bin', `<root>${'y'.repeat(600 * 1024)}</root>`);
    const honest = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    await assert.rejects(
      loadAndValidateZip(honest, { maxXmlEntrySize: MEGABYTE, maxXmlTotalSize: MEGABYTE }),
      (error: unknown) => error instanceof DocxXmlTooLargeError && error.partName === undefined,
    );
    assert.ok(await loadAndValidateZip(honest, { maxXmlEntrySize: MEGABYTE, maxXmlTotalSize: 2 * MEGABYTE }));

    const data = await redirectedDocx('word/body.bin', paddedDocument(3 * MEGABYTE));
    const forged = forgeDeclaredSize(data, 'word/body.bin', 64);
    await assert.rejects(
      loadAndValidateZip(forged, xmlLimits),
      (error: unknown) => error instanceof Error
        && (error instanceof DocxXmlTooLargeError || /too many bytes/.test(error.message)),
    );
  });

  it('leaves media to the media limits, and holds it to the XML limits once it is read as text', async () => {
    const picture = new Uint8Array(2 * MEGABYTE).fill(0x41);
    picture.set(PNG_SIGNATURE);
    const zip = await emptyDocx();
    zip.file('word/media/image1.png', picture);
    assert.ok(await loadAndValidateZip(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }), xmlLimits));

    // Markup that opens like a picture passes validation as one, but not a reader.
    const disguised = new Uint8Array([...PNG_SIGNATURE, ...new TextEncoder().encode(paddedDocument(2 * MEGABYTE))]);
    const docx = await loadDocxPackage(await redirectedDocx('word/media/body.png', disguised), xmlLimits);
    assert.ok(await docx.readBytes('word/media/body.png'));
    await assert.rejects(
      docx.readText('word/media/body.png'),
      (error: unknown) => error instanceof DocxXmlTooLargeError && error.partName === 'word/media/body.png',
    );
  });

  it('tells media from markup by its first bytes', () => {
    const bytes = (...values: number[]): Uint8Array => Uint8Array.from(values);
    const text = (value: string): Uint8Array => new TextEncoder().encode(value);
    assert.ok(isMediaContent(bytes(...PNG_SIGNATURE)));
    assert.ok(isMediaContent(bytes(0xff, 0xd8, 0xff, 0xe0)));
    assert.ok(isMediaContent(bytes(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1)));
    assert.ok(isMediaContent(text('PK\u0003\u0004')));
    const emf = new Uint8Array(44);
    emf.set([0x01, 0x00, 0x00, 0x00]);
    emf.set(text(' EMF'), 40);
    assert.ok(isMediaContent(emf));
    assert.ok(!isMediaContent(emf.subarray(0, 40)), 'an EMF header cut short');
    assert.ok(!isMediaContent(text('<?xml version="1.0"?><w:document/>')));
    assert.ok(!isMediaContent(text('﻿<w:document/>')));
    assert.ok(!isMediaContent(text('  junk <w:document/>')));
    assert.ok(!isMediaContent(new Uint8Array()));
    assert.ok(!isMediaContent(bytes(0x89, 0x50, 0x4e)), 'a PNG signature cut short');
  });
});

describe('DocxPackage', () => {
  /** A package whose picture cannot be inflated: its deflate stream starts with a reserved block type. */
  async function packageWithCorruptMedia(): Promise<Uint8Array> {
    const zip = await emptyDocx();
    zip.file('word/media/image1.png', Buffer.alloc(64 * 1024, 0x42), { compression: 'DEFLATE' });
    const buffer = Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
    const name = Buffer.from('word/media/image1.png');
    for (let offset = buffer.indexOf(LOCAL_HEADER); offset >= 0; offset = buffer.indexOf(LOCAL_HEADER, offset + 4)) {
      const nameLength = buffer.readUInt16LE(offset + 26);
      const extraLength = buffer.readUInt16LE(offset + 28);
      if (buffer.subarray(offset + 30, offset + 30 + nameLength).equals(name)) {
        buffer[offset + 30 + nameLength + extraLength] = 0xff;
        return new Uint8Array(buffer);
      }
    }
    throw new Error('media entry not found');
  }

  it('inflates only the entries a markup reader will read, and refuses to read the others', async () => {
    const data = await packageWithCorruptMedia();
    await assert.rejects(loadAndValidateZip(data));

    const docx = await loadDocxPackage(data, { entryFilter: isXmlPartName });
    assert.equal(docx.complete, false);
    assert.ok((await docx.readText('word/document.xml'))?.includes('document'));
    await assert.rejects(docx.readBytes('word/media/image1.png'), /not validated/);
    // A package that was not validated in full is never handed to a renderer.
    await assert.rejects(makeVisibleDocxBytes(data, docx), /validated in full/);
    await assert.rejects(convertDocxToText(docx), /validated in full/);

    // Searching, counting and reading annotations never inflate the pictures.
    assert.equal(typeof await extractSearchText(data), 'string');
    assert.ok(await readDocumentStructure(data));
    assert.ok(await readDocumentProperties(data));
    // Exporting the pictures does, so it validates them.
    await assert.rejects(readMedia(data));
  });

  it('decodes each part once for every reader of one loaded document', async () => {
    const zip = await emptyDocx();
    zip.file('word/document.xml', `<w:document ${W_NAMESPACE}><w:body><w:p><w:r><w:t>Counted words here</w:t></w:r></w:p></w:body></w:document>`);
    const data = await zip.generateAsync({ type: 'uint8array' });
    const source = await loadAndValidateZip(data);
    const docx = DocxPackage.fromZip(source, data);

    const reads = new Map<string, number>();
    for (const file of Object.values(source.files)) {
      const original = file.async.bind(file) as (type: string) => Promise<unknown>;
      Object.assign(file, {
        async: (type: string) => {
          reads.set(file.name, (reads.get(file.name) ?? 0) + 1);
          return original(type);
        },
      });
    }

    await makeVisibleDocxBytes(data, docx);
    const [, , text] = await Promise.all([
      readDocumentProperties(docx),
      readDocumentStructure(docx),
      extractSearchText(docx, { headersAndFooters: false }),
    ]);
    assert.equal(text, 'Counted words here');
    assert.equal(reads.get('word/document.xml'), 1);
    assert.ok((reads.get('word/styles.xml') ?? 0) <= 1);

    docx.clearCache();
    await extractSearchText(docx);
    assert.equal(reads.get('word/document.xml'), 2, 'a cleared cache decodes the part again');
  });

  it('leaves the shared archive as stored when hidden text is removed for rendering', async () => {
    const zip = await emptyDocx();
    zip.file('word/document.xml', `<w:document ${W_NAMESPACE}><w:body><w:p>`
      + '<w:r><w:rPr><w:vanish/></w:rPr><w:t>SECRET_HIDDEN</w:t></w:r>'
      + '<w:r><w:t>SHOWN</w:t></w:r>'
      + '</w:p></w:body></w:document>');
    const data = await zip.generateAsync({ type: 'uint8array' });
    const shared = await loadAndValidateZip(data);
    const original = await shared.file('word/document.xml')!.async('text');
    assert.ok(original.includes('SECRET_HIDDEN'));

    const prepared = await makeVisibleDocxBytes(data, shared);
    assert.notEqual(prepared, data);
    const visible = await (await JSZip.loadAsync(prepared)).file('word/document.xml')!.async('text');
    assert.ok(!visible.includes('SECRET_HIDDEN'));
    assert.equal(await shared.file('word/document.xml')!.async('text'), original);

    // The same holds for a shared package and its decoded text.
    const docx = DocxPackage.fromZip(shared, data);
    assert.equal((await convertDocxToText(docx)).text, 'SHOWN\n');
    assert.equal(await docx.readText('word/document.xml'), original);
    assert.equal(await shared.file('word/document.xml')!.async('text'), original);
  });
});

describe('ZIP bomb and entry name guards', () => {
  it('stops an entry that inflates past the limit although its headers declare a few bytes', async () => {
    const zip = await emptyDocx();
    zip.file('word/media/image1.png', Buffer.alloc(4 * MEGABYTE, 0x41), { compression: 'DEFLATE' });
    const honest = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const limits = { maxEntrySize: MEGABYTE, maxUncompressedSize: 2 * MEGABYTE };
    // The honest headers are refused before anything is inflated.
    await assert.rejects(loadAndValidateZip(honest, limits), /exceeds maximum allowed uncompressed size/);

    const forged = forgeDeclaredSize(honest, 'word/media/image1.png', 100);
    await assert.rejects(
      loadAndValidateZip(forged, limits),
      (error: unknown) => error instanceof Error
        && /too many bytes|exceeded its allowed uncompressed size/.test(error.message),
    );
    // Without a limit to break, the lie itself is still caught.
    await assert.rejects(loadAndValidateZip(forged), /too many bytes|exceeded/);
  });

  it('stops markup that inflates past the XML limit although it declares a few bytes', async () => {
    const zip = await emptyDocx();
    zip.file('word/document.xml', paddedDocument(3 * MEGABYTE));
    const honest = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const forged = forgeDeclaredSize(honest, 'word/document.xml', 64);

    await assert.rejects(
      loadDocxPackage(forged, { entryFilter: isXmlPartName, maxXmlEntrySize: MEGABYTE }),
      (error: unknown) => error instanceof Error
        && (error instanceof DocxXmlTooLargeError || /too many bytes/.test(error.message)),
    );
  });

  it('refuses a package with more entries than allowed before reading any of them', async () => {
    const zip = await emptyDocx();
    for (let index = 0; index < 5; index += 1) {
      zip.file(`customXml/item${index}.xml`, '<root/>');
    }
    const data = await zip.generateAsync({ type: 'uint8array' });
    const entries = (await JSZip.loadAsync(data)).filter(() => true).length;

    await assert.rejects(
      loadAndValidateZip(data, { maxEntries: entries - 1 }),
      (error: unknown) => error instanceof Error
        && error.message.includes(`too many entries (${entries}, max allowed: ${entries - 1})`),
    );
    assert.ok(await loadAndValidateZip(data, { maxEntries: entries }));
  });

  it('refuses entries that are each allowed but together expand past the total', async () => {
    const zip = await emptyDocx();
    zip.file('word/media/image1.png', Buffer.alloc(600 * 1024, 0x41));
    zip.file('word/media/image2.png', Buffer.alloc(600 * 1024, 0x42));
    const data = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

    await assert.rejects(
      loadAndValidateZip(data, { maxEntrySize: MEGABYTE, maxUncompressedSize: MEGABYTE }),
      /total uncompressed size exceeds/,
    );
    // Entries a reader skips still count against the total by what they declare.
    await assert.rejects(
      loadDocxPackage(data, { entryFilter: isXmlPartName, maxEntrySize: MEGABYTE, maxUncompressedSize: MEGABYTE }),
      /total uncompressed size exceeds/,
    );
    assert.ok(await loadAndValidateZip(data, { maxEntrySize: MEGABYTE, maxUncompressedSize: 2 * MEGABYTE }));
  });

  for (const [label, entryName] of [
    ['climbs out of the package', 'word/../../evil.xml'],
    ['is an absolute path', '/etc/evil.xml'],
    ['names a drive', 'C:/evil.xml'],
    ['uses backslashes', 'word\\evil.xml'],
  ] as const) {
    it(`refuses a package with an entry whose name ${label}`, async () => {
      const zip = await emptyDocx();
      zip.file(entryName, '<root/>', { createFolders: false });
      const data = await zip.generateAsync({ type: 'uint8array' });
      assert.ok(Buffer.from(data).includes(Buffer.from(entryName)), 'expected the name to be stored as written');

      await assert.rejects(loadAndValidateZip(data), /invalid|absolute path/i);
      await assert.rejects(loadDocxPackage(data, { entryFilter: isXmlPartName }), /invalid|absolute path/i);
    });
  }
});
