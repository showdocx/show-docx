import { strict as assert } from 'node:assert';
import { readFile } from 'node:fs/promises';
import * as path from 'node:path';
import { describe, it } from 'mocha';
import JSZip from 'jszip';
import { convertDocxToPlainText, convertDocxToText, makeVisibleDocxBytes } from '../../src/text/docxText';
import { extractSearchText } from '../../src/text/searchText';
import { loadAndValidateZip, zipValidationOptionsFor } from '../../src/docxLoader';
import { fingerprintBytes, fingerprintText } from '../../src/text/fingerprint';

const FIXTURES = path.join(__dirname, '..', '..', '..', 'test', 'fixtures');

/** Reads each entry's PKZIP central-directory compression method (0 = STORE, 8 = DEFLATE). */
function readZipCompressionMethods(data: Uint8Array): Map<string, number> {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  let eocdOffset = -1;
  for (let pos = data.byteLength - 22; pos >= Math.max(0, data.byteLength - 65_557); pos -= 1) {
    if (view.getUint32(pos, true) === 0x06054b50) {
      eocdOffset = pos;
      break;
    }
  }
  assert.ok(eocdOffset >= 0, 'expected ZIP end-of-central-directory record');
  const entryCount = view.getUint16(eocdOffset + 10, true);
  let cursor = view.getUint32(eocdOffset + 16, true);
  const decoder = new TextDecoder();
  const methods = new Map<string, number>();
  for (let index = 0; index < entryCount; index += 1) {
    assert.equal(view.getUint32(cursor, true), 0x02014b50, 'expected central directory header');
    const compressionMethod = view.getUint16(cursor + 10, true);
    const nameLen = view.getUint16(cursor + 28, true);
    const extraLen = view.getUint16(cursor + 30, true);
    const commentLen = view.getUint16(cursor + 32, true);
    const name = decoder.decode(data.subarray(cursor + 46, cursor + 46 + nameLen));
    methods.set(name, compressionMethod);
    cursor += 46 + nameLen + extraLen + commentLen;
  }
  return methods;
}

async function convert(fixture: string): Promise<string> {
  const data = await readFile(path.join(FIXTURES, fixture));
  const result = await convertDocxToText(new Uint8Array(data));
  return result.text;
}

describe('DOCX to diff text', () => {
  it('keeps the document structure a reader needs to locate a change', async () => {
    const text = await convert('with-headings.docx');

    assert.ok(text.includes('# Chapter 1: Getting Started'));
    assert.ok(text.includes('## 1.1 Installation'));
    assert.ok(text.includes('This is the introduction section.'));
  });

  it('does not escape ordinary punctuation the way a Markdown writer would', async () => {
    const text = await convert('simple.docx');

    assert.ok(text.includes('High-fidelity'), 'a hyphen must stay a hyphen');
    assert.ok(!text.includes(String.raw`\-`));
    assert.ok(!text.includes(String.raw`\.`));
  });

  it('keeps a table as rows rather than loose paragraphs', async () => {
    const text = await convert('with-tables.docx');

    assert.ok(text.includes('| **Feature** | **Visual mode** | **Text mode** |'));
    assert.ok(text.includes('| Page layout | Preserved | Simplified |'));
  });

  it('bounds Markdown expansion from a tiny compressed DOCX with a wide, sparse table', async function () {
    this.timeout(10_000);
    const zip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    const cell = (text: string, span = 1): string => '<w:tc><w:tcPr>'
      + `<w:gridSpan w:val="${span}"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
    zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl>'
      + `<w:tr>${cell('wide', 1000)}</w:tr>`
      + `<w:tr>${cell('narrow')}</w:tr>`.repeat(500)
      + '</w:tbl></w:body></w:document>');
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    assert.ok(bytes.length < 20000, `expected a small PoC package, got ${bytes.length} bytes`);
    const { text } = await convertDocxToText(bytes);
    const cells = text.split('\n').filter((line) => line.startsWith('|'))
      .reduce((total, line) => total + (line.match(/\|/g)?.length ?? 1) - 1, 0);
    assert.ok(cells <= 100000, `expanded to ${cells} Markdown cells`);
    assert.ok(text.length < 400000);
    assert.ok(text.includes('[table truncated: safety limit reached]'));
  });

  it('resolves visibility once instead of letting renderers re-hide visible overrides', async () => {
    const zip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    const namespace = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    zip.file('word/styles.xml', `<w:styles ${namespace}>`
      + '<w:style w:type="character" w:styleId="Hidden"><w:rPr><w:vanish/></w:rPr></w:style>'
      + '<w:style w:type="character" w:styleId="Visible"><w:basedOn w:val="Hidden"/><w:rPr><w:vanish/></w:rPr></w:style>'
      + '</w:styles>');
    zip.file('word/document.xml', `<w:document ${namespace}><w:body><w:p>`
      + '<w:r><w:rPr><w:rStyle w:val="Hidden"/></w:rPr><w:t>SECRET_HIDDEN</w:t></w:r>'
      + '<w:r><w:rPr><w:rStyle w:val="Hidden"/><w:vanish w:val="0"/></w:rPr><w:t>VISIBLE_OVERRIDE</w:t></w:r>'
      + '<w:r><w:rPr><w:rStyle w:val="Visible"/></w:rPr><w:t>VISIBLE_TOGGLE</w:t></w:r>'
      + '</w:p></w:body></w:document>');
    const data = await zip.generateAsync({ type: 'uint8array' });
    const prepared = await makeVisibleDocxBytes(data, await loadAndValidateZip(data));
    const visible = await loadAndValidateZip(prepared);
    const xml = await visible.file('word/document.xml')!.async('text');
    const styles = await visible.file('word/styles.xml')!.async('text');
    assert.ok(!xml.includes('SECRET_HIDDEN'));
    assert.ok(xml.includes('VISIBLE_OVERRIDE'));
    assert.ok(xml.includes('VISIBLE_TOGGLE'));
    assert.ok(!/<w:(?:vanish|specVanish)\b/.test(xml + styles));
    assert.equal(await makeVisibleDocxBytes(prepared, visible), prepared, 'already prepared bytes need no rewrite');
    const { text } = await convertDocxToPlainText(prepared);
    assert.ok(text.includes('VISIBLE_OVERRIDE') && text.includes('VISIBLE_TOGGLE'));
    assert.ok(!text.includes('SECRET_HIDDEN'));
  });

  it('skips repackaging for unused hidden styles and preserves STORE media when rewriting', async () => {
    const zip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    const namespace = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    zip.file('word/styles.xml', `<w:styles ${namespace}>`
      + '<w:style w:type="character" w:styleId="UnusedHidden"><w:rPr><w:vanish/></w:rPr></w:style>'
      + '<w:style w:type="character" w:styleId="VisibleToggle"><w:basedOn w:val="UnusedHidden"/><w:rPr><w:vanish/></w:rPr></w:style>'
      + '</w:styles>');
    zip.file('word/document.xml', `<w:document ${namespace}><w:body><w:p><w:r><w:t>PLAIN</w:t></w:r></w:p></w:body></w:document>`);
    zip.file('word/media/image1.png', new Uint8Array([1, 2, 3, 4]), { compression: 'STORE' });
    const unusedData = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    assert.equal(await makeVisibleDocxBytes(unusedData, await loadAndValidateZip(unusedData)), unusedData);

    zip.file('word/document.xml', `<w:document ${namespace}><w:body><w:p>`
      + '<w:r><w:rPr><w:rStyle w:val="VisibleToggle"/></w:rPr><w:t>VISIBLE_TOGGLE</w:t></w:r>'
      + '</w:p></w:body></w:document>');
    const toggleData = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const rewritten = await makeVisibleDocxBytes(toggleData, await loadAndValidateZip(toggleData));
    assert.notEqual(rewritten, toggleData);
    const rewrittenZip = await loadAndValidateZip(rewritten);
    const rewrittenStyles = await rewrittenZip.file('word/styles.xml')!.async('text');
    assert.ok(!/<w:(?:vanish|specVanish)\b/.test(rewrittenStyles));
    assert.equal(readZipCompressionMethods(rewritten).get('word/media/image1.png'), 0);
  });

  it('strips vanish from table conditional styles and default table styles', async () => {
    const namespace = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

    // (1a) Conditional table style formatting (tblStylePr > rPr > vanish), direct and via basedOn
    const conditionalZip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    conditionalZip.file('word/styles.xml', `<w:styles ${namespace}>`
      + '<w:style w:type="table" w:styleId="T"><w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>'
      + '<w:style w:type="table" w:styleId="TChild"><w:basedOn w:val="T"/></w:style>'
      + '</w:styles>');
    conditionalZip.file('word/document.xml', `<w:document ${namespace}><w:body>`
      + '<w:tbl><w:tblPr><w:tblStyle w:val="T"/></w:tblPr><w:tr><w:tc><w:p><w:r><w:t>ROW</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
      + '</w:body></w:document>');
    const conditionalData = await conditionalZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const conditionalPrepared = await makeVisibleDocxBytes(conditionalData, await loadAndValidateZip(conditionalData));
    const conditionalStyles = await (await loadAndValidateZip(conditionalPrepared)).file('word/styles.xml')!.async('text');
    assert.ok(!/<w:(?:vanish|specVanish)\b/.test(conditionalStyles));
    const conditionalDoc = await (await loadAndValidateZip(conditionalPrepared)).file('word/document.xml')!.async('text');
    assert.ok(!conditionalDoc.includes('ROW'), 'firstRow hidden text must be eliminated from document.xml');

    // Also verify when referenced through a child table style via basedOn
    conditionalZip.file('word/document.xml', `<w:document ${namespace}><w:body>`
      + '<w:tbl><w:tblPr><w:tblStyle w:val="TChild"/></w:tblPr><w:tr><w:tc><w:p><w:r><w:t>ROW</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
      + '</w:body></w:document>');
    const childData = await conditionalZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const childPrepared = await makeVisibleDocxBytes(childData, await loadAndValidateZip(childData));
    const childStyles = await (await loadAndValidateZip(childPrepared)).file('word/styles.xml')!.async('text');
    assert.ok(!/<w:(?:vanish|specVanish)\b/.test(childStyles));
    const childDoc = await (await loadAndValidateZip(childPrepared)).file('word/document.xml')!.async('text');
    assert.ok(!childDoc.includes('ROW'), 'firstRow hidden text via basedOn must be eliminated from document.xml');

    // Also verify conditional lastRow vanish
    conditionalZip.file('word/styles.xml', `<w:styles ${namespace}>`
      + '<w:style w:type="table" w:styleId="TLast"><w:tblStylePr w:type="lastRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>'
      + '</w:styles>');
    conditionalZip.file('word/document.xml', `<w:document ${namespace}><w:body>`
      + '<w:tbl><w:tblPr><w:tblStyle w:val="TLast"/><w:tblLook w:lastRow="1"/></w:tblPr>'
      + '<w:tr><w:tc><w:p><w:r><w:t>FIRST</w:t></w:r></w:p></w:tc></w:tr>'
      + '<w:tr><w:tc><w:p><w:r><w:t>LAST_SECRET</w:t></w:r></w:p></w:tc></w:tr>'
      + '</w:tbl>'
      + '</w:body></w:document>');
    const lastRowData = await conditionalZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const lastRowPrepared = await makeVisibleDocxBytes(lastRowData, await loadAndValidateZip(lastRowData));
    const lastRowStyles = await (await loadAndValidateZip(lastRowPrepared)).file('word/styles.xml')!.async('text');
    assert.ok(!/<w:(?:vanish|specVanish)\b/.test(lastRowStyles));
    const lastRowDoc = await (await loadAndValidateZip(lastRowPrepared)).file('word/document.xml')!.async('text');
    assert.ok(lastRowDoc.includes('FIRST'), 'first row must remain in document.xml');
    assert.ok(!lastRowDoc.includes('LAST_SECRET'), 'lastRow hidden text must be eliminated from document.xml');

    // (1b) Default table style (w:type="table" w:default="1") without explicit reference in document.xml
    const defaultTableZip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    defaultTableZip.file('word/styles.xml', `<w:styles ${namespace}>`
      + '<w:style w:type="table" w:default="1" w:styleId="TD"><w:rPr><w:vanish/></w:rPr></w:style>'
      + '</w:styles>');
    defaultTableZip.file('word/document.xml', `<w:document ${namespace}><w:body>`
      + '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>CELL</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
      + '</w:body></w:document>');
    const defaultTableData = await defaultTableZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const defaultTablePrepared = await makeVisibleDocxBytes(defaultTableData, await loadAndValidateZip(defaultTableData));
    const defaultTableStyles = await (await loadAndValidateZip(defaultTablePrepared)).file('word/styles.xml')!.async('text');
    assert.ok(!/<w:(?:vanish|specVanish)\b/.test(defaultTableStyles));
    const defaultTableDoc = await (await loadAndValidateZip(defaultTablePrepared)).file('word/document.xml')!.async('text');
    assert.ok(!defaultTableDoc.includes('CELL'));
  });

  it('removes text inside a table with an explicit hidden tblStyle', async () => {
    const namespace = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const zip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    zip.file('word/styles.xml', `<w:styles ${namespace}>`
      + '<w:style w:type="table" w:styleId="HiddenTableStyle"><w:rPr><w:vanish/></w:rPr></w:style>'
      + '</w:styles>');
    zip.file('word/document.xml', `<w:document ${namespace}><w:body>`
      + '<w:tbl><w:tblPr><w:tblStyle w:val="HiddenTableStyle"/></w:tblPr><w:tr><w:tc><w:p><w:r><w:t>HIDDEN_TABLE_CELL</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
      + '<w:p><w:r><w:t>VISIBLE_PARAGRAPH</w:t></w:r></w:p>'
      + '</w:body></w:document>');
    const data = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const prepared = await makeVisibleDocxBytes(data, await loadAndValidateZip(data));
    const preparedStyles = await (await loadAndValidateZip(prepared)).file('word/styles.xml')!.async('text');
    assert.ok(!/<w:(?:vanish|specVanish)\b/.test(preparedStyles));
    const preparedDoc = await (await loadAndValidateZip(prepared)).file('word/document.xml')!.async('text');
    assert.ok(!preparedDoc.includes('HIDDEN_TABLE_CELL'));
    assert.ok(preparedDoc.includes('VISIBLE_PARAGRAPH'));

    const result = await convertDocxToText(data);
    assert.ok(!result.text.includes('HIDDEN_TABLE_CELL'));
    assert.ok(result.text.includes('VISIBLE_PARAGRAPH'));
  });

  it('preserves STORE media when rewriting a document due to a direct hidden run', async () => {
    const zip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    const namespace = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    zip.file('word/styles.xml', `<w:styles ${namespace}/>`);
    zip.file('word/document.xml', `<w:document ${namespace}><w:body><w:p>`
      + '<w:r><w:rPr><w:vanish/></w:rPr><w:t>DIRECT_HIDDEN</w:t></w:r>'
      + '<w:r><w:t>VISIBLE_TEXT</w:t></w:r>'
      + '</w:p></w:body></w:document>');
    zip.file('word/media/image1.png', new Uint8Array([1, 2, 3, 4]), { compression: 'STORE' });
    const data = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const rewritten = await makeVisibleDocxBytes(data, await loadAndValidateZip(data));
    const rewrittenZip = await loadAndValidateZip(rewritten);
    const rewrittenDoc = await rewrittenZip.file('word/document.xml')!.async('text');
    assert.ok(!rewrittenDoc.includes('DIRECT_HIDDEN'));
    assert.ok(rewrittenDoc.includes('VISIBLE_TEXT'));
    assert.equal(readZipCompressionMethods(rewritten).get('word/media/image1.png'), 0);
  });

  it('strips vanish when a hidden style is referenced only from numbering.xml without modifying numbering.xml', async () => {
    const zip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    const namespace = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    zip.file('word/styles.xml', `<w:styles ${namespace}>`
      + '<w:style w:type="paragraph" w:styleId="H"><w:rPr><w:vanish/></w:rPr></w:style>'
      + '<w:style w:type="paragraph" w:styleId="NormalList"/>'
      + '</w:styles>');
    zip.file('word/document.xml', `<w:document ${namespace}><w:body><w:p><w:r><w:t>ITEM</w:t></w:r></w:p></w:body></w:document>`);

    const unrelatedNumberingXml = `<w:numbering ${namespace}>`
      + '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:pStyle w:val="NormalList"/></w:lvl></w:abstractNum>'
      + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
      + '</w:numbering>';
    zip.file('word/numbering.xml', unrelatedNumberingXml);
    const unrelatedData = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    assert.equal(await makeVisibleDocxBytes(unrelatedData, await loadAndValidateZip(unrelatedData)), unrelatedData);

    const numberingXml = `<w:numbering ${namespace}>`
      + '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:pStyle w:val="H"/></w:lvl></w:abstractNum>'
      + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
      + '</w:numbering>';
    zip.file('word/numbering.xml', numberingXml);
    const data = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const prepared = await makeVisibleDocxBytes(data, await loadAndValidateZip(data));
    assert.notEqual(prepared, data);
    const preparedZip = await loadAndValidateZip(prepared);
    const preparedStyles = await preparedZip.file('word/styles.xml')!.async('text');
    const preparedNumbering = await preparedZip.file('word/numbering.xml')!.async('text');
    assert.ok(!/<w:(?:vanish|specVanish)\b/.test(preparedStyles));
    assert.equal(preparedNumbering, numberingXml);
  });

  it('represents an embedded image by a digest, not its bytes', async () => {
    const text = await convert('with-images.docx');

    assert.match(text, /!\[[^\]]*]\(docx-image:[0-9a-f]{64}\)/);
    assert.ok(text.length < 2000, 'the image bytes must not reach the text');
  });

  it('labels an image with its own type and size in the diff text only', async () => {
    const data = new Uint8Array(await readFile(path.join(FIXTURES, 'with-images.docx')));
    const zip = await JSZip.loadAsync(data);
    const media = Object.values(zip.files).filter((entry) => !entry.dir && entry.name.startsWith('word/media/'));
    assert.ok(media.length > 0, 'expected the fixture to hold an image');
    const bytes = await media[0]!.async('uint8array');

    const diffText = (await convertDocxToText(data, { forDiff: true })).text;
    const digest = fingerprintBytes(bytes);
    const match = /!\[[^\]]*]\(docx-image:([0-9a-f]{12}) "image\/[\w.+-]+, ([^"]+)"\)/.exec(diffText);
    assert.ok(match, diffText);
    assert.equal(match[1], digest.slice(0, 12));
    assert.equal(match[2],bytes.byteLength < 1024 ? `${bytes.byteLength} B` : `${(bytes.byteLength / 1024).toFixed(1)} KB`);

    // Every other caller still gets the full digest and nothing else.
    const plain = await convert('with-images.docx');
    assert.ok(plain.includes(`(docx-image:${digest})`), plain);
    assert.ok(!plain.includes('"image/'), plain);
  });

  it('produces the same text every time, so an unchanged file has an empty diff', async () => {
    assert.equal(await convert('simple.docx'), await convert('simple.docx'));
  });

  it('ends with exactly one newline', async () => {
    const text = await convert('simple.docx');
    assert.ok(text.endsWith('\n'));
    assert.ok(!text.endsWith('\n\n'));
  });

  it('reads a document with no body text without failing', async () => {
    assert.equal(await convert('empty.docx'), '');
  });

  it('aligns AlternateContent Choice across Visual preprocessing, Markdown, plain text, and search without leaking Fallback', async () => {
    const zip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    const namespaces = [
      'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
      'xmlns:v="urn:schemas-microsoft-com:vml"',
    ].join(' ');
    zip.file('word/document.xml', `<w:document ${namespaces}><w:body>`
      + '<w:p><w:r><w:t>Contract clause one.</w:t></w:r></w:p>'
      + '<w:p><w:r><mc:AlternateContent>'
      + '<mc:Choice Requires="wps">'
      + '<w:drawing><wp:anchor><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
      + '<wps:wsp><wps:txbx><w:txbxContent>'
      + '<w:p><w:r><w:t>Choice textbox content</w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:t>HIDDEN_IN_CHOICE</w:t></w:r></w:p>'
      + '</w:txbxContent></wps:txbx></wps:wsp>'
      + '</a:graphicData></a:graphic></wp:anchor></w:drawing>'
      + '</mc:Choice>'
      + '<mc:Fallback>'
      + '<w:pict><v:shape><v:textbox><w:txbxContent>'
      + '<w:p><w:r><w:t>PROMPT_INJECTION_FALLBACK</w:t></w:r></w:p>'
      + '</w:txbxContent></v:textbox></v:shape></w:pict>'
      + '</mc:Fallback>'
      + '</mc:AlternateContent></w:r></w:p>'
      + '</w:body></w:document>');
    zip.file('word/header1.xml', `<w:hdr ${namespaces}><w:p><mc:AlternateContent>`
      + '<mc:Choice Requires="wps"><w:r><w:t>Header Choice</w:t></w:r></mc:Choice>'
      + '<mc:Fallback><w:r><w:t>HEADER_FALLBACK_LEAK</w:t></w:r></mc:Fallback>'
      + '</mc:AlternateContent></w:p></w:hdr>');
    const data = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

    const prepared = await makeVisibleDocxBytes(data, await loadAndValidateZip(data));
    const preparedZip = await loadAndValidateZip(prepared);
    const preparedDoc = await preparedZip.file('word/document.xml')!.async('text');
    const preparedHeader = await preparedZip.file('word/header1.xml')!.async('text');
    assert.ok(preparedDoc.includes('Choice textbox content'));
    assert.ok(!preparedDoc.includes('PROMPT_INJECTION_FALLBACK'));
    assert.ok(!preparedDoc.includes('HIDDEN_IN_CHOICE'));
    assert.ok(!preparedDoc.includes('mc:AlternateContent'));
    assert.ok(preparedHeader.includes('Header Choice'));
    assert.ok(!preparedHeader.includes('HEADER_FALLBACK_LEAK'));
    assert.equal(await makeVisibleDocxBytes(prepared, preparedZip), prepared, 'resolved package should not rewrite again');

    const markdown = (await convertDocxToText(data)).text;
    const plain = (await convertDocxToPlainText(data)).text;
    const search = await extractSearchText(data, { headersAndFooters: false });
    for (const [label, output] of [['markdown', markdown], ['plain', plain], ['search', search]] as const) {
      assert.ok(output.includes('Contract clause one.'), `${label} missing body paragraph`);
      assert.ok(output.includes('Choice textbox content'), `${label} missing Choice textbox`);
      assert.ok(!output.includes('PROMPT_INJECTION_FALLBACK'), `${label} leaked Fallback`);
      assert.ok(!output.includes('HIDDEN_IN_CHOICE'), `${label} leaked vanished run inside Choice`);
    }
    const searchWithHeaders = await extractSearchText(data, { headersAndFooters: true });
    assert.ok(searchWithHeaders.includes('Header Choice'));
    assert.ok(!searchWithHeaders.includes('HEADER_FALLBACK_LEAK'));
  });

  it('selects Fallback consistently across all engines when Choice Requires an unsupported namespace', async () => {
    const zip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    const namespaces = [
      'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
      'xmlns:future="http://example.com/unsupported-word-extension"',
    ].join(' ');
    zip.file('word/document.xml', `<w:document ${namespaces}><w:body><w:p><mc:AlternateContent>`
      + '<mc:Choice Requires="future"><w:r><w:t>UNSUPPORTED_CHOICE_ONLY</w:t></w:r></mc:Choice>'
      + '<mc:Fallback><w:r><w:t>LEGITIMATE_FALLBACK</w:t></w:r></mc:Fallback>'
      + '</mc:AlternateContent></w:p></w:body></w:document>');
    const data = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

    const markdown = (await convertDocxToText(data)).text;
    const plain = (await convertDocxToPlainText(data)).text;
    const search = await extractSearchText(data, { headersAndFooters: false });
    for (const [label, output] of [['markdown', markdown], ['plain', plain], ['search', search]] as const) {
      assert.ok(output.includes('LEGITIMATE_FALLBACK'), `${label} missing Fallback`);
      assert.ok(!output.includes('UNSUPPORTED_CHOICE_ONLY'), `${label} leaked unsupported Choice`);
    }
  });

  it('sanitizes hidden runs across custom XML prefixes, default xmlns, and .rels-redirected parts', async () => {
    const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const REL_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

    // 1. Custom XML prefix (x: and s:)
    const customZip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    customZip.file('word/styles.xml', `<s:styles xmlns:s="${WORD_NS}">`
      + '<s:style s:type="paragraph" s:styleId="HiddenCustom"><s:rPr><s:vanish/></s:rPr></s:style>'
      + '</s:styles>');
    customZip.file('word/document.xml', `<x:document xmlns:x="${WORD_NS}"><x:body>`
      + '<x:p><x:pPr><x:pStyle x:val="HiddenCustom"/></x:pPr>'
      + '<x:r><x:t>SECRET_CUSTOM_STYLE</x:t></x:r>'
      + '<x:r><x:rPr><x:vanish x:val="0"/></x:rPr><x:t>VISIBLE_CUSTOM_OVERRIDE</x:t></x:r>'
      + '</x:p>'
      + '<x:p><x:r><x:rPr><x:vanish/></x:rPr><x:t>SECRET_CUSTOM_DIRECT</x:t></x:r>'
      + '<x:r><x:t>VISIBLE_CUSTOM_PLAIN</x:t></x:r></x:p>'
      + '</x:body></x:document>');
    const customData = await customZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

    const customPrepared = await makeVisibleDocxBytes(customData, await loadAndValidateZip(customData));
    const customPreparedZip = await loadAndValidateZip(customPrepared);
    const customPreparedDoc = await customPreparedZip.file('word/document.xml')!.async('text');
    const customPreparedStyles = await customPreparedZip.file('word/styles.xml')!.async('text');
    assert.ok(!customPreparedDoc.includes('SECRET_CUSTOM'));
    assert.ok(!customPreparedDoc.includes('vanish'));
    assert.ok(!customPreparedStyles.includes('vanish'));

    for (const [label, output] of [
      ['markdown', (await convertDocxToText(customData)).text],
      ['plain', (await convertDocxToPlainText(customData)).text],
      ['search', await extractSearchText(customData, { headersAndFooters: false })],
    ] as const) {
      assert.ok(!output.includes('SECRET_CUSTOM'), `${label} leaked custom-prefix hidden text`);
      assert.ok(output.includes('VISIBLE_CUSTOM_OVERRIDE'), `${label} missing override`);
      assert.ok(output.includes('VISIBLE_CUSTOM_PLAIN'), `${label} missing plain`);
    }

    // 2. Default xmlns (no prefix)
    const defaultZip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    defaultZip.file('word/styles.xml', `<styles xmlns="${WORD_NS}">`
      + '<style type="character" styleId="DefaultHidden"><rPr><vanish/></rPr></style>'
      + '</styles>');
    defaultZip.file('word/document.xml', `<document xmlns="${WORD_NS}"><body><p>`
      + '<r><rPr><vanish/></rPr><t>SECRET_DEFAULT_NS</t></r>'
      + '<r><rPr><rStyle val="DefaultHidden"/></rPr><t>SECRET_DEFAULT_STYLE</t></r>'
      + '<r><t>VISIBLE_DEFAULT_NS</t></r>'
      + '</p></body></document>');
    const defaultData = await defaultZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const defaultPrepared = await makeVisibleDocxBytes(defaultData, await loadAndValidateZip(defaultData));
    const defaultPreparedZip = await loadAndValidateZip(defaultPrepared);
    const defaultPreparedDoc = await defaultPreparedZip.file('word/document.xml')!.async('text');
    const defaultPreparedStyles = await defaultPreparedZip.file('word/styles.xml')!.async('text');
    assert.ok(!defaultPreparedDoc.includes('SECRET_DEFAULT'));
    assert.ok(!defaultPreparedDoc.includes('vanish'));
    assert.ok(!defaultPreparedStyles.includes('vanish'));
    assert.equal(await extractSearchText(defaultData, { headersAndFooters: false }), 'VISIBLE_DEFAULT_NS');
    assert.ok(!(await convertDocxToText(defaultData)).text.includes('SECRET_DEFAULT'));
    assert.ok((await convertDocxToText(defaultData)).text.includes('VISIBLE_DEFAULT_NS'));
    assert.ok(!(await convertDocxToPlainText(defaultData)).text.includes('SECRET_DEFAULT'));
    assert.ok((await convertDocxToPlainText(defaultData)).text.includes('VISIBLE_DEFAULT_NS'));

    // 3. .rels-redirected main document, styles, header, footer, footnotes, comments (with decoy word/document.xml)
    const relsZip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    relsZip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8"?>`
      + `<r:Relationships xmlns:r="${RELS_NS}">`
      + `<r:Relationship Id="rId1" Type="${REL_BASE}/officeDocument" Target="custom/main.xml"/>`
      + '</r:Relationships>');
    relsZip.file('custom/_rels/main.xml.rels', `<?xml version="1.0" encoding="UTF-8"?>`
      + `<Relationships xmlns="${RELS_NS}">`
      + `<Relationship Id="rId1" Type="${REL_BASE}/styles" Target="../alt/styles_custom.xml"/>`
      + `<Relationship Id="rId2" Type="${REL_BASE}/header" Target="parts/hdr_custom.xml"/>`
      + `<Relationship Id="rId3" Type="${REL_BASE}/footer" Target="parts/ftr_custom.xml"/>`
      + `<Relationship Id="rId4" Type="${REL_BASE}/footnotes" Target="parts/fn_custom.xml"/>`
      + `<Relationship Id="rId5" Type="${REL_BASE}/comments" Target="parts/cm_custom.xml"/>`
      + '</Relationships>');
    relsZip.file('word/document.xml', `<w:document xmlns:w="${WORD_NS}"><w:body><w:p><w:r><w:t>DECOY_BODY</w:t></w:r></w:p></w:body></w:document>`);
    relsZip.file('alt/styles_custom.xml', `<w:styles xmlns:w="${WORD_NS}">`
      + '<w:style w:type="paragraph" w:styleId="RedirectHidden"><w:rPr><w:vanish/></w:rPr></w:style>'
      + '</w:styles>');
    relsZip.file('custom/main.xml', `<w:document xmlns:w="${WORD_NS}"><w:body>`
      + '<w:p><w:pPr><w:pStyle w:val="RedirectHidden"/></w:pPr><w:r><w:t>SECRET_MAIN_STYLE</w:t></w:r></w:p>'
      + '<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>SECRET_MAIN_DIRECT</w:t></w:r><w:r><w:t>VISIBLE_REDIRECT_MAIN</w:t></w:r></w:p>'
      + '</w:body></w:document>');
    relsZip.file('custom/parts/hdr_custom.xml', `<w:hdr xmlns:w="${WORD_NS}"><w:p>`
      + '<w:r><w:rPr><w:vanish/></w:rPr><w:t>SECRET_HDR</w:t></w:r><w:r><w:t>VISIBLE_REDIRECT_HDR</w:t></w:r>'
      + '</w:p></w:hdr>');
    relsZip.file('custom/parts/ftr_custom.xml', `<w:ftr xmlns:w="${WORD_NS}"><w:p>`
      + '<w:r><w:rPr><w:vanish/></w:rPr><w:t>SECRET_FTR</w:t></w:r><w:r><w:t>VISIBLE_REDIRECT_FTR</w:t></w:r>'
      + '</w:p></w:ftr>');
    relsZip.file('custom/parts/fn_custom.xml', `<w:footnotes xmlns:w="${WORD_NS}"><w:footnote w:id="1"><w:p>`
      + '<w:r><w:rPr><w:vanish/></w:rPr><w:t>SECRET_FN</w:t></w:r><w:r><w:t>VISIBLE_REDIRECT_FN</w:t></w:r>'
      + '</w:p></w:footnote></w:footnotes>');
    relsZip.file('custom/parts/cm_custom.xml', `<w:comments xmlns:w="${WORD_NS}"><w:comment w:id="1" w:author="A"><w:p>`
      + '<w:r><w:rPr><w:vanish/></w:rPr><w:t>SECRET_CM</w:t></w:r><w:r><w:t>VISIBLE_REDIRECT_CM</w:t></w:r>'
      + '</w:p></w:comment></w:comments>');
    const relsData = await relsZip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

    const relsPrepared = await makeVisibleDocxBytes(relsData, await loadAndValidateZip(relsData));
    const relsPreparedZip = await loadAndValidateZip(relsPrepared);
    for (const partPath of [
      'custom/main.xml',
      'custom/parts/hdr_custom.xml',
      'custom/parts/ftr_custom.xml',
      'custom/parts/fn_custom.xml',
      'custom/parts/cm_custom.xml',
    ]) {
      const xml = await relsPreparedZip.file(partPath)!.async('text');
      assert.ok(!xml.includes('SECRET_'), `${partPath} leaked hidden text`);
      assert.ok(xml.includes('VISIBLE_REDIRECT_'), `${partPath} lost visible text`);
    }
    const relsPreparedStyles = await relsPreparedZip.file('alt/styles_custom.xml')!.async('text');
    assert.ok(!relsPreparedStyles.includes('vanish'));

    const searchAll = await extractSearchText(relsData, { headersAndFooters: true });
    assert.ok(!searchAll.includes('SECRET_'));
    assert.ok(!searchAll.includes('DECOY_BODY'));
    assert.ok(searchAll.includes('VISIBLE_REDIRECT_MAIN'));
    assert.ok(searchAll.includes('VISIBLE_REDIRECT_HDR'));
    assert.ok(searchAll.includes('VISIBLE_REDIRECT_FTR'));
    assert.ok(searchAll.includes('VISIBLE_REDIRECT_FN'));

    const searchBodyOnly = await extractSearchText(relsData, { headersAndFooters: false });
    assert.ok(searchBodyOnly.includes('VISIBLE_REDIRECT_MAIN'));
    assert.ok(!searchBodyOnly.includes('VISIBLE_REDIRECT_HDR'));
    assert.ok(!searchBodyOnly.includes('VISIBLE_REDIRECT_FTR'));

    for (const [label, output] of [
      ['markdown', (await convertDocxToText(relsData)).text],
      ['plain', (await convertDocxToPlainText(relsData)).text],
    ] as const) {
      assert.ok(!output.includes('SECRET_'), `${label} leaked hidden text`);
      assert.ok(!output.includes('DECOY_BODY'), `${label} read decoy document`);
      assert.ok(output.includes('VISIBLE_REDIRECT_MAIN'), `${label} missing redirected body`);
    }
  });
});
describe('DOCX to plain text', () => {
  async function plain(fixture: string): Promise<string> {
    const data = await readFile(path.join(FIXTURES, fixture));
    const result = await convertDocxToPlainText(new Uint8Array(data));
    return result.text;
  }

  it('carries the words with none of the markup', async () => {
    const text = await plain('simple.docx');

    assert.ok(text.includes('ShowDocx Sample'));
    assert.ok(text.includes('High-fidelity'));
    assert.ok(!text.includes('#'), 'a heading marker would be read as text');
    assert.ok(!text.includes('**'), 'an emphasis marker would be read as text');
  });

  it('reads a table as its cell contents', async () => {
    const text = await plain('with-tables.docx');

    assert.ok(text.includes('Page layout'));
    assert.ok(!text.includes('|'), 'a pipe table would be read as text');
  });

  it('leaves no run of blank lines behind', async () => {
    const text = await plain('with-headings.docx');
    assert.ok(!text.includes('\n\n\n'));
    assert.ok(text.endsWith('\n'));
  });

  it('returns nothing for a document with no text', async () => {
    assert.equal(await plain('empty.docx'), '');
  });
});

describe('Fingerprints', () => {
  it('gives identical content an identical digest', () => {
    assert.equal(fingerprintText('same'), fingerprintText('same'));
    assert.equal(
      fingerprintBytes(new Uint8Array([1, 2, 3])),
      fingerprintBytes(new Uint8Array([1, 2, 3])),
    );
  });

  it('gives changed content a different digest', () => {
    assert.notEqual(fingerprintText('one'), fingerprintText('two'));
    assert.notEqual(
      fingerprintBytes(new Uint8Array([1, 2, 3])),
      fingerprintBytes(new Uint8Array([1, 2, 4])),
    );
  });

  it('is always 64 hex characters', () => {
    for (const value of ['', 'a', 'a much longer value to hash']) {
      assert.match(fingerprintText(value), /^[0-9a-f]{64}$/);
    }
  });
});

describe('loadAndValidateZip scaling and protection', () => {
  it('scales ZIP expansion limits with the configured DOCX size limit', () => {
    const megabyte = 1024 * 1024;
    assert.deepEqual(zipValidationOptionsFor(100 * megabyte), {
      maxUncompressedSize: 200 * megabyte,
      maxEntries: 10000,
      maxEntrySize: 100 * megabyte,
      maxXmlEntrySize: 25 * megabyte,
      maxXmlTotalSize: 50 * megabyte,
    });
    // A larger file-size setting admits more media, never more markup.
    assert.deepEqual(zipValidationOptionsFor(500 * megabyte), {
      maxUncompressedSize: 1000 * megabyte,
      maxEntries: 10000,
      maxEntrySize: 500 * megabyte,
      maxXmlEntrySize: 25 * megabyte,
      maxXmlTotalSize: 50 * megabyte,
    });
  });

  it('allows a legitimate package with media without hitting rigid uncompressed limits', async () => {
    const zip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    const media = Buffer.alloc(25 * 1024 * 1024, 0x42);
    zip.file('word/media/image1.png', media);
    const data = await zip.generateAsync({ type: 'uint8array', compression: 'STORE' });
    const loaded = await loadAndValidateZip(data);
    assert.ok(loaded.file('word/document.xml'));
  });

  it('rejects a zip bomb with small compressed size and huge uncompressed entry', async function () {
    // Inflating 100 MB takes about 2 s plainly, but 7-13 s under c8 on CI runners,
    // which pushed past a 15 s limit and failed the v1.3.0 release checks.
    this.timeout(60_000);
    const zip = new JSZip();
    zip.file('word/document.xml', 'x'.repeat(105 * 1024 * 1024));
    const data = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 9 } });
    await assert.rejects(
      async () => loadAndValidateZip(data, { maxUncompressedSize: 100 * 1024 * 1024 }),
      /exceeds maximum allowed/,
    );
  });
});
