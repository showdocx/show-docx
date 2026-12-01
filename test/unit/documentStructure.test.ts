import { strict as assert } from 'node:assert';
import { readFile } from 'node:fs/promises';
import * as path from 'node:path';
import JSZip from 'jszip';
import { describe, it } from 'mocha';
import {
  levelFromName,
  readCommentAnchors,
  readCommentOrder,
  readComments,
  readDocumentStructure,
  readHeadingStyles,
  readRevisions,
} from '../../src/text/documentStructure';
import type {
  CommentAnchorStats,
  HeadingStyleStats,
  RevisionStats,
} from '../../src/text/documentStructure';

const FIXTURES = path.join(__dirname, '..', '..', '..', 'test', 'fixtures');

function style(styleId: string, body: string): string {
  return `<w:style w:type="paragraph" w:styleId="${styleId}">${body}</w:style>`;
}

describe('Which paragraph styles are headings', () => {
  it('believes the outline level the document declares', () => {
    const xml = style('Kop1', '<w:name w:val="Overskrift 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr>')
      + style('Kop2', '<w:name w:val="Overskrift 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr>');

    const headings = readHeadingStyles(xml);

    // Neither style is named in English, and neither id is Word's own. The
    // document says what they are, which is the whole point.
    assert.deepEqual(headings.map((heading) => [heading.styleId, heading.level]), [
      ['Kop1', 1],
      ['Kop2', 2],
    ]);
  });

  it('falls back to the canonical style name when no level is declared', () => {
    // Word stores the English name and localizes only what it shows, and
    // documents written by other tools often omit the outline level entirely.
    const xml = style('Heading1', '<w:name w:val="heading 1"/>')
      + style('Title', '<w:name w:val="Title"/>')
      + style('Subtitle', '<w:name w:val="Alt Baslik"/>');

    assert.deepEqual(readHeadingStyles(xml).map((heading) => [heading.styleId, heading.level]), [
      ['Heading1', 1],
      ['Title', 1],
      ['Subtitle', 2],
    ]);
  });

  it('inherits a level from the style a heading is based on', () => {
    const xml = style('Heading2', '<w:name w:val="heading 2"/>')
      + style('SpecClause', '<w:name w:val="Spec Clause"/><w:basedOn w:val="Heading2"/>');

    const clause = readHeadingStyles(xml).find((heading) => heading.styleId === 'SpecClause');
    assert.equal(clause?.level, 2);
  });

  it('does not treat an ordinary style as a heading', () => {
    // The old outline matched class names against the words "heading" and
    // "title", so a caption or a table-of-contents style became an entry.
    const xml = style('Normal', '<w:name w:val="Normal"/>')
      + style('Caption', '<w:name w:val="caption"/>')
      + style('TOCHeading', '<w:name w:val="TOC Heading"/>');

    assert.deepEqual(readHeadingStyles(xml), []);
  });

  it('survives a style based on itself', () => {
    const xml = style('Loop', '<w:name w:val="Loop"/><w:basedOn w:val="Loop"/>');
    assert.deepEqual(readHeadingStyles(xml), []);
  });

  it('ignores character styles, which are not paragraphs', () => {
    assert.deepEqual(
      readHeadingStyles('<w:style w:type="character" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>'),
      [],
    );
  });

  it('treats w:outlineLvl="9" as body text and stops basedOn inheritance', () => {
    const xml = style('Heading1', '<w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr>')
      + style('BodyFromHeading', '<w:name w:val="Body From Heading"/><w:basedOn w:val="Heading1"/><w:pPr><w:outlineLvl w:val="9"/></w:pPr>')
      + style('ChildOfBody', '<w:name w:val="Child Of Body"/><w:basedOn w:val="BodyFromHeading"/>')
      + style('ExplicitBodyNamedHeading', '<w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="9"/></w:pPr>');

    const headings = readHeadingStyles(xml);
    assert.deepEqual(headings.map((heading) => [heading.styleId, heading.level]), [
      ['Heading1', 1],
    ]);
  });

  it('ignores historical pPrChange outline levels when resolving current heading styles', () => {
    const xml = style(
      'WasHeadingNowNormal',
      '<w:name w:val="Plain"/><w:pPr><w:pPrChange w:id="1" w:author="A"><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:pPrChange></w:pPr>',
    ) + style(
      'NowHeadingWasBody',
      '<w:name w:val="Section"/><w:pPr><w:outlineLvl w:val="1"/><w:pPrChange w:id="2" w:author="A"><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:pPrChange></w:pPr>',
    );

    assert.deepEqual(readHeadingStyles(xml).map((heading) => [heading.styleId, heading.level]), [
      ['NowHeadingWasBody', 2],
    ]);
  });

  it('reads heading styles with custom XML prefixes and default xmlns', () => {
    const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const custom = `<x:styles xmlns:x="${WORD_NS}">`
      + '<x:style x:type="paragraph" x:styleId="H1"><x:name x:val="Section"/><x:pPr><x:outlineLvl x:val="0"/></x:pPr></x:style>'
      + '<x:style x:type="paragraph" x:styleId="Body"><x:basedOn x:val="H1"/><x:pPr><x:outlineLvl x:val="9"/></x:pPr></x:style>'
      + '</x:styles>';
    assert.deepEqual(readHeadingStyles(custom).map((heading) => [heading.styleId, heading.level]), [['H1', 1]]);

    const defaultNs = `<styles xmlns="${WORD_NS}">`
      + '<style type="paragraph" styleId="H2"><name val="Sub"/><pPr><outlineLvl val="1"/></pPr></style>'
      + '</styles>';
    assert.deepEqual(readHeadingStyles(defaultNs).map((heading) => [heading.styleId, heading.level]), [['H2', 2]]);
  });

  it('reads levels out of a real document', async () => {
    const data = new Uint8Array(await readFile(path.join(FIXTURES, 'with-headings.docx')));

    const { headingStyles } = await readDocumentStructure(data);
    const byId = new Map(headingStyles.map((heading) => [heading.styleId, heading.level]));

    assert.equal(byId.get('Heading1'), 1);
    assert.equal(byId.get('Heading2'), 2);
    assert.equal(byId.get('Heading3'), 3);
    assert.equal(byId.get('Title'), 1);
  });
});

describe('Naming a heading level', () => {
  it('reads the built-in names', () => {
    assert.equal(levelFromName('heading 1'), 1);
    assert.equal(levelFromName('Heading 6'), 6);
    assert.equal(levelFromName('heading9'), 9);
    assert.equal(levelFromName('Title'), 1);
    assert.equal(levelFromName('Subtitle'), 2);
  });

  it('does not read a name that merely contains one', () => {
    assert.equal(levelFromName('TOC Heading'), undefined);
    assert.equal(levelFromName('Heading Note'), undefined);
    assert.equal(levelFromName('Untitled'), undefined);
  });
});

describe('Comments a document records', () => {
  const comments = '<w:comments>'
    + '<w:comment w:id="1" w:author="Alice" w:initials="AR" w:date="2026-01-01T00:00:00Z">'
    + '<w:p w14:paraId="AAAA"><w:r><w:t>Please clarify</w:t></w:r></w:p></w:comment>'
    + '<w:comment w:id="2" w:author="Bo" w:date="2026-01-02T00:00:00Z">'
    + '<w:p w14:paraId="BBBB"><w:r><w:t>Agreed</w:t></w:r></w:p></w:comment>'
    + '</w:comments>';

  it('reads the author, date and text of each one', () => {
    const [first] = readComments(comments, '');

    assert.equal(first?.id, '1');
    assert.equal(first?.author, 'Alice');
    assert.equal(first?.initials, 'AR');
    assert.equal(first?.text, 'Please clarify');
  });

  it('marks a comment the document records as done', () => {
    const extended = '<w15:commentEx w15:paraId="AAAA" w15:done="1"/>';

    const [first, second] = readComments(comments, extended);

    assert.equal(first?.resolved, true);
    assert.equal(second?.resolved, undefined);
  });

  it('records which comment a reply answers', () => {
    const extended = '<w15:commentEx w15:paraId="AAAA"/>'
      + '<w15:commentEx w15:paraId="BBBB" w15:paraIdParent="AAAA"/>';

    const [, second] = readComments(comments, extended);

    assert.equal(second?.replyTo, '1');
  });

  it('reads a document that records no comments', () => {
    assert.deepEqual(readComments('', ''), []);
  });

  it('names an author the document leaves out', () => {
    const [only] = readComments('<w:comment w:id="9"><w:p><w:r><w:t>x</w:t></w:r></w:p></w:comment>', '');
    assert.equal(only?.author, 'Unknown');
  });

  it('reads a comment written inside another once, as part of the outer one', () => {
    const depth = 64;
    const nested = Array.from({ length: depth }, (_, index) => `<w:comment w:id="${index}" w:author="A">`).join('')
      + '<w:p><w:r><w:t>once</w:t></w:r></w:p>'
      + '</w:comment>'.repeat(depth);

    const read = readComments(`<w:comments>${nested}</w:comments>`, '');

    // Each level used to be read again with everything inside it: 64 copies.
    assert.deepEqual(read.map((comment) => [comment.id, comment.text]), [['0', 'once']]);
  });

  it('keeps the text of all comments within one total', () => {
    const long = 'x'.repeat(5_000);
    let xml = '';
    for (let id = 0; id < 300; id += 1) {
      xml += `<w:comment w:id="${id}"><w:p><w:r><w:t>${long}</w:t></w:r></w:p></w:comment>`;
    }

    const read = readComments(`<w:comments>${xml}</w:comments>`, '');

    assert.equal(read.length, 300);
    const total = read.reduce((sum, comment) => sum + comment.text.length, 0);
    assert.equal(total, 1024 * 1024);
    assert.equal(read[0]?.text, long);
  });

  it('reads every on/off spelling of done', () => {
    const extended = (value: string): string => `<w15:commentEx w15:paraId="AAAA" w15:done="${value}"/>`;

    for (const value of ['1', 'true', 'on', 'TRUE']) {
      assert.equal(readComments(comments, extended(value))[0]?.resolved, true, value);
    }
    for (const value of ['0', 'false', 'off', '']) {
      assert.equal(readComments(comments, extended(value))[0]?.resolved, undefined, value);
    }
  });

  it('lists the anchors in reading order, not the order they are stored', () => {
    const body = '<w:commentRangeStart w:id="7"/><w:commentRangeStart w:id="3"/>'
      + '<w:commentRangeStart w:id="7"/>';
    assert.deepEqual(readCommentOrder(body), ['7', '3']);
  });

  it('places a comment on a point, which has a reference and no range', () => {
    const body = '<w:commentRangeStart w:id="1"/><w:r><w:commentReference w:id="4"/></w:r>'
      + '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>';
    assert.deepEqual(readCommentOrder(body), ['1', '4']);
  });

  it('decodes the entities an author name is stored with', () => {
    const [only] = readComments(
      '<w:comment w:id="2" w:author="Smith &amp; Jones &#x2014; Legal"><w:p><w:r><w:t>x</w:t></w:r></w:p></w:comment>',
      '',
    );
    assert.equal(only?.author, 'Smith & Jones — Legal');
  });

  it('extracts the visible range text a comment spans', () => {
    const body = '<w:p><w:r><w:t>Intro </w:t></w:r>'
      + '<w:commentRangeStart w:id="1"/>'
      + '<w:r><w:t>anchored</w:t><w:tab/><w:t>phrase &amp; clause</w:t></w:r>'
      + '<w:commentRangeEnd w:id="1"/>'
      + '<w:r><w:commentReference w:id="1"/></w:r>'
      + '<w:r><w:t> outro.</w:t></w:r></w:p>';

    const [first, second] = readComments(comments, '', undefined, body);

    assert.equal(first?.anchorText, 'anchored phrase & clause');
    assert.equal(second?.anchorText, undefined);
  });

  it('falls back to the containing paragraph for a point comment or an empty range', () => {
    const body = '<w:p><w:r><w:t>Point comment paragraph</w:t></w:r>'
      + '<w:r><w:commentReference w:id="1"/></w:r></w:p>'
      + '<w:p><w:r><w:t>Empty range</w:t></w:r>'
      + '<w:commentRangeStart w:id="2"/><w:commentRangeEnd w:id="2"/>'
      + '<w:r><w:t> paragraph</w:t></w:r></w:p>';

    const [first, second] = readComments(comments, '', undefined, body);

    assert.equal(first?.anchorText, 'Point comment paragraph');
    assert.equal(second?.anchorText, 'Empty range paragraph');
  });

  it('extracts independent anchor text for nested and overlapping comments', () => {
    const body = '<w:p>'
      + '<w:commentRangeStart w:id="1"/><w:r><w:t>outer </w:t></w:r>'
      + '<w:commentRangeStart w:id="2"/><w:r><w:t>shared </w:t></w:r>'
      + '<w:commentRangeEnd w:id="1"/><w:r><w:t>tail</w:t></w:r>'
      + '<w:commentRangeEnd w:id="2"/>'
      + '<w:commentRangeStart w:id="3"/><w:r><w:t> wrapper </w:t></w:r>'
      + '<w:commentRangeStart w:id="4"/><w:r><w:t>inner</w:t></w:r><w:commentRangeEnd w:id="4"/>'
      + '<w:commentRangeEnd w:id="3"/>'
      + '</w:p>';

    const anchors = readCommentAnchors(body);

    assert.equal(anchors.get('1'), 'outer shared');
    assert.equal(anchors.get('2'), 'shared tail');
    assert.equal(anchors.get('3'), 'wrapper inner');
    assert.equal(anchors.get('4'), 'inner');
  });

  it('ignores deleted, hidden, field and fallback runs inside a comment range', () => {
    const body = '<w:p>'
      + '<w:commentRangeStart w:id="1"/>'
      + '<w:r><w:t>Visible </w:t></w:r>'
      + '<w:del w:author="Bo"><w:r><w:delText>deleted </w:delText></w:r></w:del>'
      + '<w:r><w:rPr><w:vanish/></w:rPr><w:t>hidden </w:t></w:r>'
      + '<w:r><w:rPr><w:specVanish/></w:rPr><w:t>spec-hidden </w:t></w:r>'
      + '<w:r><w:instrText>MERGEFIELD Secret</w:instrText></w:r>'
      + '<mc:Fallback><w:r><w:t>fallback </w:t></w:r></mc:Fallback>'
      + '<w:r><w:t>kept</w:t></w:r>'
      + '<w:commentRangeEnd w:id="1"/>'
      + '</w:p>'
      + '<w:p>'
      + '<w:r><w:t>Paragraph fallback after deletion.</w:t></w:r>'
      + '<w:commentRangeStart w:id="2"/>'
      + '<w:del w:author="Bo"><w:r><w:delText>only deleted</w:delText></w:r></w:del>'
      + '<w:commentRangeEnd w:id="2"/>'
      + '</w:p>'
      + '<w:p>'
      + '<w:commentRangeStart w:id="3"/>'
      + '<w:del w:author="Bo"><w:r><w:delText>nothing visible anywhere</w:delText></w:r></w:del>'
      + '<w:commentRangeEnd w:id="3"/>'
      + '</w:p>';

    const anchors = readCommentAnchors(body);

    assert.equal(anchors.get('1'), 'Visible kept');
    assert.equal(anchors.get('2'), 'Paragraph fallback after deletion.');
    assert.equal(anchors.get('3'), undefined);
  });

  it('ignores historical rPrChange vanish flags in comment anchors and revisions', () => {
    const body = '<w:p>'
      + '<w:commentRangeStart w:id="1"/>'
      + '<w:r><w:rPr><w:rPrChange w:id="9" w:author="A"><w:rPr><w:vanish/></w:rPr></w:rPrChange></w:rPr><w:t>Still visible</w:t></w:r>'
      + '<w:r><w:rPr><w:vanish/><w:rPrChange w:id="10" w:author="A"><w:rPr><w:vanish w:val="0"/></w:rPr></w:rPrChange></w:rPr><w:t> SECRET</w:t></w:r>'
      + '<w:commentRangeEnd w:id="1"/>'
      + '<w:ins w:id="20" w:author="Alice">'
      + '<w:r><w:rPr><w:rPrChange w:id="11" w:author="A"><w:rPr><w:vanish/></w:rPr></w:rPrChange></w:rPr><w:t>Inserted visible</w:t></w:r>'
      + '<w:r><w:rPr><w:vanish/><w:rPrChange w:id="12" w:author="A"><w:rPr><w:vanish w:val="0"/></w:rPr></w:rPrChange></w:rPr><w:t> SECRET_INS</w:t></w:r>'
      + '</w:ins>'
      + '</w:p>';

    assert.equal(readCommentAnchors(body).get('1'), 'Still visible');
    const revisions = readRevisions(body);
    assert.equal(revisions.length, 1);
    assert.equal(revisions[0]?.text, 'Inserted visible');
  });

  it('reads comments, anchors, order, and revisions using custom prefixes, default xmlns, and .rels redirections', async () => {
    const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';
    const W15_NS = 'http://schemas.microsoft.com/office/word/2012/wordml';
    const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const REL_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

    const zip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
    zip.remove('word/document.xml');
    zip.remove('word/styles.xml');
    zip.remove('word/comments.xml');
    zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8"?>`
      + `<Relationships xmlns="${RELS_NS}">`
      + `<Relationship Id="rId1" Type="${REL_BASE}/officeDocument" Target="alt/body.xml"/>`
      + '</Relationships>');
    zip.file('alt/_rels/body.xml.rels', `<?xml version="1.0" encoding="UTF-8"?>`
      + `<Relationships xmlns="${RELS_NS}">`
      + `<Relationship Id="rId1" Type="${REL_BASE}/styles" Target="customStyles.xml"/>`
      + `<Relationship Id="rId2" Type="${REL_BASE}/comments" Target="customComments.xml"/>`
      + '<Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="customCommentsEx.xml"/>'
      + '</Relationships>');
    zip.file('alt/customStyles.xml', `<s:styles xmlns:s="${WORD_NS}">`
      + '<s:style s:type="paragraph" s:styleId="H1"><s:name s:val="Heading 1"/><s:pPr><s:outlineLvl s:val="0"/></s:pPr></s:style>'
      + '<s:style s:type="character" s:styleId="HiddenC"><s:rPr><s:vanish/></s:rPr></s:style>'
      + '</s:styles>');
    zip.file('alt/body.xml', `<x:document xmlns:x="${WORD_NS}"><x:body><x:p>`
      + '<x:commentRangeStart x:id="10"/>'
      + '<x:r><x:t>Anchor text</x:t></x:r>'
      + '<x:r><x:rPr><x:rStyle x:val="HiddenC"/></x:rPr><x:t> SECRET_ANCHOR</x:t></x:r>'
      + '<x:commentRangeEnd x:id="10"/>'
      + '<x:ins x:id="3" x:author="Bob"><x:r><x:t>Added phrase</x:t></x:r></x:ins>'
      + '</x:p></x:body></x:document>');
    zip.file('alt/customComments.xml', `<c:comments xmlns:c="${WORD_NS}" xmlns:q="${W14_NS}">`
      + '<c:comment c:id="10" c:author="Alice">'
      + '<c:p q:paraId="P1"><c:r><c:rPr><c:vanish/></c:rPr><c:t>SECRET_COMMENT</c:t></c:r><c:r><c:t>Visible note</c:t></c:r></c:p>'
      + '</c:comment>'
      + '<c:comment c:id="11" c:author="Bob">'
      + '<c:p q:paraId="P2"><c:r><c:t>Reply note</c:t></c:r></c:p>'
      + '</c:comment>'
      + '</c:comments>');
    zip.file('alt/customCommentsEx.xml', `<e:commentsEx xmlns:e="${W15_NS}">`
      + '<e:commentEx e:paraId="P1" e:done="1"/>'
      + '<e:commentEx e:paraId="P2" e:paraIdParent="P1"/>'
      + '</e:commentsEx>');

    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    const structure = await readDocumentStructure(bytes);
    assert.deepEqual(structure.headingStyles.map((h) => [h.styleId, h.level]), [['H1', 1]]);
    assert.deepEqual(structure.commentOrder, ['10']);
    assert.equal(structure.comments.length, 2);
    assert.equal(structure.comments[0]?.text, 'Visible note');
    assert.equal(structure.comments[0]?.anchorText, 'Anchor text');
    assert.equal(structure.comments[0]?.resolved, true);
    assert.equal(structure.comments[1]?.replyTo, '10');
    assert.equal(structure.comments[1]?.anchorText, 'Anchor text');
    assert.deepEqual(structure.revisions, [{
      type: 'insertion',
      id: '3',
      author: 'Bob',
      date: undefined,
      text: 'Added phrase',
    }]);

    // Default xmlns (no prefix) for comments, commentsExtended, anchors, order, and revisions
    const defaultBody = `<document xmlns="${WORD_NS}"><body><p>`
      + '<commentRangeStart id="5"/>'
      + '<r><t>Default anchor</t></r>'
      + '<r><rPr><vanish/></rPr><t> SECRET_DEF</t></r>'
      + '<commentRangeEnd id="5"/>'
      + '<del id="6" author="Cara"><r><delText>Removed default</delText></r></del>'
      + '</p></body></document>';
    const defaultComments = `<comments xmlns="${WORD_NS}" xmlns:w14="${W14_NS}">`
      + '<comment id="5" author="Dana"><p w14:paraId="D1"><r><t>Default note</t></r></p></comment>'
      + '</comments>';
    const defaultExtended = `<commentsEx xmlns="${W15_NS}"><commentEx paraId="D1" done="1"/></commentsEx>`;
    const parsedComments = readComments(defaultComments, defaultExtended, undefined, defaultBody);
    assert.equal(parsedComments.length, 1);
    assert.equal(parsedComments[0]?.text, 'Default note');
    assert.equal(parsedComments[0]?.anchorText, 'Default anchor');
    assert.equal(parsedComments[0]?.resolved, true);
    assert.deepEqual(readCommentOrder(defaultBody), ['5']);
    assert.deepEqual(readRevisions(defaultBody), [{
      type: 'deletion',
      id: '6',
      author: 'Cara',
      date: undefined,
      text: 'Removed default',
    }]);
  });
});

describe('Tracked changes a document records', () => {
  it('reads an insertion with who made it', () => {
    const body = '<w:ins w:author="Alice" w:date="2026-01-01T00:00:00Z">'
      + '<w:r><w:t>an inserted phrase</w:t></w:r></w:ins>';

    assert.deepEqual(readRevisions(body), [{
      type: 'insertion',
      author: 'Alice',
      date: '2026-01-01T00:00:00Z',
      text: 'an inserted phrase',
    }]);
  });

  it('recovers the text a deletion removed', () => {
    // Deleted text is stored in w:delText, which the search index drops on
    // purpose. The panel is the one place it has to be readable.
    const body = '<w:del w:author="Bo"><w:r><w:delText>a deleted phrase</w:delText></w:r></w:del>';

    const [deletion] = readRevisions(body);

    assert.equal(deletion?.type, 'deletion');
    assert.equal(deletion?.text, 'a deleted phrase');
  });

  it('skips a change that removed nothing readable', () => {
    assert.deepEqual(readRevisions('<w:ins w:author="A"><w:r/></w:ins>'), []);
  });

  it('records the id the rendered page carries', () => {
    const [insertion] = readRevisions('<w:ins w:id="12" w:author="A"><w:r><w:t>x</w:t></w:r></w:ins>');
    assert.equal(insertion?.id, '12');
  });

  it('reads nothing into a paragraph mark marked as deleted', () => {
    // Joining two paragraphs with tracking on deletes the mark between them.
    // Word writes that as a self-closing w:del, which holds no text; read as an
    // opening tag, it swallowed the untouched paragraph after it and the next
    // real deletion, under the wrong author.
    const body = '<w:p><w:pPr><w:rPr><w:del w:id="3" w:author="Ayse" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>'
      + '<w:r><w:t>Never deleted.</w:t></w:r></w:p>'
      + '<w:p><w:r><w:t>Plain paragraph.</w:t></w:r>'
      + '<w:del w:id="4" w:author="Mehmet"><w:r><w:delText>really deleted</w:delText></w:r></w:del></w:p>';

    assert.deepEqual(readRevisions(body), [{
      type: 'deletion',
      id: '4',
      author: 'Mehmet',
      date: undefined,
      text: 'really deleted',
    }]);
  });

  it('reads nothing into a paragraph mark or a table row marked as inserted', () => {
    const body = '<w:tr><w:trPr><w:ins w:id="1" w:author="A"/></w:trPr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr>'
      + '<w:p><w:pPr><w:rPr><w:ins w:id="2" w:author="A"/></w:rPr></w:pPr><w:r><w:t>Split here.</w:t></w:r></w:p>'
      + '<w:p><w:ins w:id="5" w:author="B"><w:r><w:t>added</w:t></w:r></w:ins></w:p>';

    assert.deepEqual(readRevisions(body).map((revision) => [revision.id, revision.author, revision.text]), [
      ['5', 'B', 'added'],
    ]);
  });

  it('lists text one reviewer inserted and another deleted as both', () => {
    const body = '<w:ins w:id="7" w:author="A"><w:r><w:t>kept </w:t></w:r>'
      + '<w:del w:id="8" w:author="B"><w:r><w:delText>struck</w:delText></w:r></w:del></w:ins>';

    assert.deepEqual(readRevisions(body).map((revision) => [revision.type, revision.author, revision.text]), [
      ['insertion', 'A', 'kept'],
      ['deletion', 'B', 'struck'],
    ]);
  });

  it('reads both kinds out of a real document', async () => {
    const data = new Uint8Array(await readFile(path.join(FIXTURES, 'with-comments.docx')));

    const { comments, revisions } = await readDocumentStructure(data);

    assert.equal(comments[0]?.author, 'Alice Reviewer');
    assert.equal(comments[0]?.anchorText, 'A sentence that carries a reviewer comment.');
    assert.deepEqual(revisions.map((revision) => revision.type), ['insertion', 'deletion']);
    assert.equal(revisions[1]?.text, 'a deleted phrase');
  });
});

/**
 * Documents built to make the readers do quadratic work or unbounded
 * allocation. Each test verifies deterministic visit/step/depth/size bounds
 * rather than wall-clock timings.
 */
describe('Reading structure from hostile documents in bounded work', () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const document = (body: string): string => `<w:document ${W}><w:body>${body}</w:body></w:document>`;

  function anchorStats(): CommentAnchorStats {
    return { activeVisits: 0, paragraphAttachChecks: 0, normalizedParagraphs: 0 };
  }

  function openRanges(count: number): string {
    let starts = '';
    for (let id = 0; id < count; id += 1) {
      starts += `<w:commentRangeStart w:id="${id}"/>`;
    }
    return starts;
  }

  it('does not visit every open comment at each of many tabs', () => {
    const rangeCount = 200;
    const makeBody = (tabs: number): string => `<w:p>${openRanges(rangeCount)}<w:r><w:t>first</w:t>${'<w:tab/>'.repeat(tabs)}<w:t>second</w:t></w:r>`
      + '<w:commentRangeEnd w:id="0"/></w:p>';

    const fewStats = anchorStats();
    const fewAnchors = readCommentAnchors(document(makeBody(500)), undefined, fewStats);
    const manyStats = anchorStats();
    const manyAnchors = readCommentAnchors(document(makeBody(5_000)), undefined, manyStats);

    // Tabs do not iterate active comments, so activeVisits stays identical
    // regardless of tab count (2 text slices * rangeCount).
    assert.equal(fewStats.activeVisits, rangeCount * 2);
    assert.equal(manyStats.activeVisits, fewStats.activeVisits);
    // The tabs still separate the words they stand between.
    assert.equal(fewAnchors.get('0'), 'first second');
    assert.equal(manyAnchors.get('0'), 'first second');
  });

  it('separates words at tabs, breaks and paragraph ends, and never before a range s first word', () => {
    const body = '<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>one</w:t><w:tab/><w:t>two</w:t><w:br/></w:r></w:p>'
      + '<w:p><w:r><w:tab/></w:r><w:commentRangeStart w:id="2"/><w:r><w:t>three</w:t></w:r>'
      + '<w:commentRangeEnd w:id="1"/><w:commentRangeEnd w:id="2"/></w:p>';

    const anchors = readCommentAnchors(document(body));

    assert.equal(anchors.get('1'), 'one two three');
    assert.equal(anchors.get('2'), 'three');
  });

  it('does not search every paragraph a comment was referenced from', () => {
    const emptyParagraphs = 20_000;
    const body = '<w:p><w:commentReference w:id="1"/></w:p>'.repeat(emptyParagraphs)
      + '<w:p><w:commentReference w:id="1"/><w:r><w:t>last</w:t></w:r></w:p>';

    const stats = anchorStats();
    const anchors = readCommentAnchors(document(body), undefined, stats);

    assert.equal(stats.paragraphAttachChecks, emptyParagraphs + 1);
    assert.equal(anchors.get('1'), 'last');
  });

  it('keeps one long paragraph that many comments fall back on within the anchor budget', () => {
    const commentCount = 1_000;
    let references = '';
    for (let id = 0; id < commentCount; id += 1) {
      references += `<w:commentReference w:id="${id}"/>`;
    }
    const body = `<w:p>${references}<w:r><w:t>${'word '.repeat(13_000)}</w:t></w:r></w:p>`;

    const stats = anchorStats();
    const anchors = readCommentAnchors(document(body), undefined, stats);

    const total = [...anchors.values()].reduce((sum, text) => sum + text.length, 0);
    assert.equal(stats.normalizedParagraphs, 1, 'shared paragraph should be normalized once');
    assert.ok(total <= 1024 * 1024, `anchor text totals ${total} characters`);
    assert.ok((anchors.get('0') ?? '').startsWith('word word'));
  });

  it('resolves a very long basedOn chain once per style', () => {
    const count = 5_000;
    let styles = style('S0', '<w:name w:val="heading 2"/>');
    for (let index = 1; index < count; index += 1) {
      styles += style(`S${index}`, `<w:name w:val="Custom ${index}"/><w:basedOn w:val="S${index - 1}"/>`);
    }

    const stats: HeadingStyleStats = { resolutionSteps: 0 };
    const headings = readHeadingStyles(`<w:styles ${W}>${styles}</w:styles>`, stats);

    assert.equal(headings.length, count);
    assert.ok(headings.every((heading) => heading.level === 2));
    // With memoization, each style walks at most to its already-resolved parent (<= 2 * count steps).
    assert.ok(
      stats.resolutionSteps <= count * 2,
      `expected linear resolution steps (<= ${count * 2}), got ${stats.resolutionSteps}`,
    );
  });

  it('bounds deeply nested and very many tracked changes', () => {
    const nestedDepth = 2_000;
    const nested = '<w:ins w:id="1" w:author="A">'.repeat(nestedDepth) + '<w:r><w:t>deep</w:t></w:r>'
      + '</w:ins>'.repeat(nestedDepth);
    const many = '<w:p><w:ins w:id="2" w:author="B"><w:r><w:t>x</w:t></w:r></w:ins></w:p>'.repeat(12_000);

    const stats: RevisionStats = { maxActiveDepth: 0, activeVisits: 0 };
    const revisions = readRevisions(document(nested + many), undefined, stats);

    assert.ok(stats.maxActiveDepth <= 64, `active depth reached ${stats.maxActiveDepth}`);
    assert.ok(revisions.length <= 10_000, `${revisions.length} revisions`);
    assert.ok(revisions.some((revision) => revision.text === 'deep'));
  });
});

describe('Structure the document states in its less common spellings', () => {
  const W_MAIN = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

  it('treats a style that leaves out w:type as a paragraph style', () => {
    const xml = '<w:style w:styleId="Untyped"><w:name w:val="heading 2"/></w:style>'
      + '<w:style w:type="character" w:styleId="Typed"><w:name w:val="heading 3"/></w:style>';

    assert.deepEqual(readHeadingStyles(xml).map((heading) => [heading.styleId, heading.level]), [
      ['Untyped', 2],
    ]);
  });

  it('keeps XML comments out of anchors and revisions, and CDATA in them', () => {
    const body = '<w:p><w:commentRangeStart w:id="1"/>'
      + '<w:ins w:id="5" w:author="A"><w:r><w:t>kept<!-- not text --><![CDATA[ <as> written]]></w:t></w:r></w:ins>'
      + '<w:commentRangeEnd w:id="1"/></w:p>';

    assert.equal(readCommentAnchors(body).get('1'), 'kept <as> written');
    assert.deepEqual(readRevisions(body).map((revision) => revision.text), ['kept <as> written']);
  });

  it('finds revisions and anchors under a default namespace, which no prefix announces', () => {
    const body = `<document xmlns="${W_MAIN}"><body><p><commentRangeStart id="1"/>`
      + '<ins id="2" author="A"><r><t>added</t></r></ins><del id="3" author="B"><r><delText>gone</delText></r></del>'
      + '<commentRangeEnd id="1"/></p></body></document>';

    assert.deepEqual(readRevisions(body).map((revision) => [revision.type, revision.text]), [
      ['insertion', 'added'],
      ['deletion', 'gone'],
    ]);
    assert.equal(readCommentAnchors(body).get('1'), 'added');
    assert.deepEqual(readCommentOrder(body), ['1']);
  });

  it('reads nothing from a body that records no comments or revisions', () => {
    const body = '<w:p><w:r><w:t>insideH model delivered instructions</w:t></w:r></w:p>';

    assert.deepEqual(readRevisions(body), []);
    assert.equal(readCommentAnchors(body).size, 0);
    assert.deepEqual(readCommentOrder(body), []);
  });
});
