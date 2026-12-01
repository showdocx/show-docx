import { strict as assert } from 'node:assert';
import { readFile } from 'node:fs/promises';
import * as path from 'node:path';
import JSZip from 'jszip';
import { describe, it } from 'mocha';
import { DOMParser } from '@xmldom/xmldom';
import {
  readHiddenStyleInfo,
  removeHiddenRuns,
  removeWordElements,
  resolveAlternateContent,
  scanCurrentXmlTags,
  xmlAttribute,
  xmlTextContent,
} from '../../src/text/xmlScanner';
import { convertDocxToPlainText, convertDocxToText, makeVisibleDocxBytes } from '../../src/text/docxText';
import { extractSearchText, xmlToLines } from '../../src/text/searchText';

const WORD_NAMESPACE = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const FIXTURES = path.join(__dirname, '..', '..', '..', 'test', 'fixtures');

function run(text: string, properties = ''): string {
  return `<w:r><w:rPr>${properties}</w:rPr><w:t>${text}</w:t></w:r>`;
}

function style(id: string, properties: string, attributes = '', basedOn = ''): string {
  return `<w:style w:styleId="${id}" ${attributes}>`
    + (basedOn ? `<w:basedOn w:val="${basedOn}"/>` : '')
    + `<w:rPr>${properties}</w:rPr></w:style>`;
}

function styles(...entries: string[]): string {
  return `<w:styles xmlns:w="${WORD_NAMESPACE}">${entries.join('')}</w:styles>`;
}

function visible(xml: string, styleXml = ''): string {
  return xmlToLines(xml, readHiddenStyleInfo(styleXml));
}

function paragraph(content: string, styleId?: string): string {
  return '<w:p>' + (styleId ? `<w:pPr><w:pStyle w:val="${styleId}"/></w:pPr>` : '') + content + '</w:p>';
}

async function docx(styleXml: string, body: string): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await readFile(path.join(FIXTURES, 'empty.docx')));
  zip.file('word/styles.xml', styleXml);
  zip.file('word/document.xml', `<w:document xmlns:w="${WORD_NAMESPACE}"><w:body>${body}</w:body></w:document>`);
  return zip.generateAsync({ type: 'uint8array' });
}

describe('XML attribute character references', () => {
  it('decodes the five predefined entities and decimal/hexadecimal references', () => {
    assert.equal(xmlAttribute(' w:val="&amp;&lt;&gt;&quot;&apos;&#65;&#x42;&#x1f600;"', 'w:val'), `&<>"'AB😀`);
    assert.equal(xmlAttribute(" w:val='&#x69;&#105;'", 'w:val'), 'ii');
    assert.equal(xmlAttribute(' w:other="ignored" w:val=""', 'w:val'), '');
    assert.equal(xmlAttribute(' w:other="ignored"', 'w:val'), undefined);
  });

  it('normalizes literal XML attribute whitespace, treating CRLF as one space', () => {
    for (const quote of ['"', "'"]) {
      for (const whitespace of ['\n', '\t', '\r', '\r\n']) {
        assert.equal(xmlAttribute(` w:val=${quote}Hidden${whitespace}Style${quote}`, 'w:val'), 'Hidden Style');
      }
      assert.equal(xmlAttribute(` w:val=${quote}\t x \t${quote}`, 'w:val'), '  x  ');
      assert.equal(xmlAttribute(` w:val=${quote}a\t\tb\n\rc\r\rd${quote}`, 'w:val'), 'a  b  c  d');
      assert.equal(xmlAttribute(` w:val=${quote}a\u00a0b\u0085c\u2028d${quote}`, 'w:val'), 'a\u00a0b\u0085c\u2028d');
    }
  });

  it('normalizes before decoding so numeric whitespace references retain their XML semantics', () => {
    assert.equal(xmlAttribute(' w:val="a\r\nb&#10;c&#xA;d&#9;e&#x9;f&#13;g&#xD;h&#13;&#10;i"', 'w:val'),
      'a b\nc\nd\te\tf\rg\rh\r\ni');
    assert.equal(xmlAttribute(' w:val="left\n&amp;#10;&#10;right"', 'w:val'), 'left &#10;\nright');
    assert.equal(xmlAttribute(' w:val="left&#38;#10;\tright"', 'w:val'), 'left&#10; right');
  });

  it('decodes exactly once, without expanding custom entities or HTML-only entities', () => {
    assert.equal(xmlAttribute(' w:val="&amp;lt; &amp;#105; &#38;lt; &#x26;#x69; &amp;amp;"', 'w:val'),
      '&lt; &#105; &lt; &#x69; &amp;');
    assert.equal(xmlAttribute(' w:val="&custom;&nbsp;&AMP;&#X69;&#xZZ;&#65"', 'w:val'),
      '&custom;&nbsp;&AMP;&#X69;&#xZZ;&#65');
  });

  it('does not throw or emit invalid XML characters for invalid numeric references', () => {
    const invalid = '&#0;&#xD800;&#x110000;&#999999999999999999999999999999999999999999999999999999999999999999;';
    assert.equal(xmlAttribute(` w:val="${invalid}"`, 'w:val'), invalid);
    assert.equal(xmlAttribute(' w:val="&#9;&#10;&#13;&#x10FFFF;"', 'w:val'), `\t\n\r${String.fromCodePoint(0x10ffff)}`);
  });
});

describe('Current hidden-run properties', () => {
  it('uses default paragraph styles without requiring an explicit pStyle', () => {
    const definitions = styles(style('Normal', '<w:vanish/>', 'w:type="paragraph" w:default="1"'));
    assert.equal(visible(`<w:p>${run('secret')}${run('shown', '<w:vanish w:val="0"/>')}</w:p>`, definitions), 'shown');
  });

  it('combines default paragraph/character style toggles rather than replacing paragraph values', () => {
    const definitions = styles(
      style('Normal', '<w:vanish/>', 'w:type="paragraph" w:default="true"'),
      style('DefaultCharacter', '<w:vanish w:val="false"/>', 'w:type="character" w:default="on"'),
      style('Unchanged', '<w:vanish w:val="off"/>', 'w:type="character"'),
      style('Toggle', '<w:vanish/>', 'w:type="character"'),
    );
    assert.equal(visible(paragraph(run('default secret') + run('still secret', '<w:rStyle w:val="Unchanged"/>')
      + run('toggle visible', '<w:rStyle w:val="Toggle"/>')
      + run(' direct visible', '<w:vanish w:val="0"/>')), definitions), 'toggle visible direct visible');
    const hiddenCharacter = styles(style('DefaultCharacter', '<w:vanish/>', 'w:type="character" w:default="1"'));
    assert.equal(visible(paragraph(run('secret')), hiddenCharacter), '');
  });

  it('reads a default style that leaves out w:type as the default paragraph style', () => {
    const definitions = styles(style('Normal', '<w:vanish/>', 'w:default="1"'));
    assert.equal(visible(`<w:p>${run('secret')}${run('shown', '<w:vanish w:val="0"/>')}</w:p>`, definitions), 'shown');
  });

  it('does not treat a style with default=0 as a default', () => {
    const definitions = styles(style('NotDefault', '<w:vanish/>', 'w:type="paragraph" w:default="0"'));
    assert.equal(visible(`<w:p>${run('shown')}</w:p>`, definitions), 'shown');
  });

  it('uses docDefaults as the base for style toggles and absolute direct overrides', () => {
    const definitions = styles(
      '<w:docDefaults><w:rPrDefault><w:rPr><w:vanish/></w:rPr></w:rPrDefault></w:docDefaults>',
      style('Base', '<w:vanish w:val="false"/>', 'w:type="character"'),
      style('Child', '', 'w:type="character"', 'Base'),
      style('Visible', '<w:vanish/>', 'w:type="character"', 'Child'),
    );
    assert.equal(visible(paragraph(run('secret default') + run('secret inherited', '<w:rStyle w:val="Child"/>')
      + run('shown', '<w:rStyle w:val="Visible"/>')
      + run(' direct visible', '<w:vanish w:val="0"/>')
      + run('direct hidden', '<w:rStyle w:val="Visible"/><w:vanish/>')), definitions), 'shown direct visible');
  });

  it('toggles vanish through each basedOn ancestor and preserves inherited true when a child says false', () => {
    for (const type of ['paragraph', 'character']) {
      const definitions = styles(
        style('Base', '<w:vanish/>', `w:type="${type}"`),
        style('ChildFalse', '<w:vanish w:val="false"/>', `w:type="${type}"`, 'Base'),
        style('ChildTrue', '<w:vanish/>', `w:type="${type}"`, 'Base'),
        style('Grandchild', '<w:vanish/>', `w:type="${type}"`, 'ChildTrue'),
        style('Inherited', '', `w:type="${type}"`, 'ChildFalse'),
      );
      const styled = (id: string, direct = ''): string => paragraph(
        run(id, (type === 'character' ? `<w:rStyle w:val="${id}"/>` : '') + direct),
        type === 'paragraph' ? id : undefined,
      );
      assert.equal(visible(styled('ChildFalse'), definitions), '', type);
      assert.equal(visible(styled('ChildTrue'), definitions), 'ChildTrue', type);
      assert.equal(visible(styled('Grandchild'), definitions), '', type);
      assert.equal(visible(styled('Inherited'), definitions), '', type);
      assert.equal(visible(styled('ChildFalse', '<w:vanish w:val="false"/>'), definitions), 'ChildFalse', type);
      assert.equal(visible(styled('ChildTrue', '<w:vanish/>'), definitions), '', type);
      assert.equal(readHiddenStyleInfo(definitions).byId.get('ChildFalse'), true);
      assert.equal(readHiddenStyleInfo(definitions).byId.get('ChildTrue'), false);
    }
  });

  it('combines resolved paragraph and character chains with correct toggle parity', () => {
    for (const paragraphToggle of [false, true]) {
      for (const characterToggle of [false, true]) {
        const definitions = styles(
          style('ParagraphBase', '<w:vanish/>', 'w:type="paragraph"'),
          style('Paragraph', `<w:vanish w:val="${paragraphToggle ? 0 : 1}"/>`, 'w:type="paragraph"', 'ParagraphBase'),
          style('CharacterBase', '<w:vanish/>', 'w:type="character"'),
          style('Character', `<w:vanish w:val="${characterToggle ? 0 : 1}"/>`, 'w:type="character"', 'CharacterBase'),
        );
        const xml = paragraph(run('text', '<w:rStyle w:val="Character"/>'), 'Paragraph');
        assert.equal(visible(xml, definitions), paragraphToggle !== characterToggle ? '' : 'text');
      }
    }
  });

  it('inherits specVanish as an absolute property, not as a vanish-style toggle', () => {
    const definitions = styles(
      style('Base', '<w:specVanish/>', 'w:type="character"'),
      style('StillHidden', '<w:specVanish/>', 'w:type="character"', 'Base'),
      style('Visible', '<w:specVanish w:val="0"/>', 'w:type="character"', 'Base'),
      style('Paragraph', '<w:specVanish/>', 'w:type="paragraph"'),
    );
    assert.equal(visible(paragraph(run('secret', '<w:rStyle w:val="StillHidden"/>')), definitions), '');
    assert.equal(visible(paragraph(run('shown', '<w:rStyle w:val="Visible"/>'), 'Paragraph'), definitions), 'shown');
    assert.equal(visible(paragraph(run('shown', '<w:rStyle w:val="StillHidden"/><w:specVanish w:val="0"/>')), definitions), 'shown');
    assert.equal(visible(paragraph(run('secret', '<w:rStyle w:val="Visible"/><w:specVanish/>')), definitions), '');
    assert.equal(visible(paragraph(run('secret', '<w:rStyle w:val="StillHidden"/><w:vanish w:val="0"/>')), definitions), '');
  });

  it('resolves encoded style definitions, paragraph/character references and basedOn IDs', () => {
    for (const type of ['paragraph', 'character']) {
      for (const [definitionId, referenceId] of [
        ['Hidden', 'H&#105;dden'],
        ['H&#x69;dden', 'Hidden'],
        ['H&#105;dden', 'H&#x69;dden'],
        ['A&amp;B&lt;C&gt;&quot;&apos;', 'A&#38;B&#60;C&#62;&#34;&#39;'],
      ] as const) {
        const definitions = styles(
          style(definitionId, '<w:vanish/>', `w:type="${type}"`),
          style('Child', '<w:vanish w:val="0"/>', `w:type="${type}"`, referenceId),
        );
        const styled = (id: string): string => paragraph(
          run('secret', type === 'character' ? `<w:rStyle w:val="${id}"/>` : ''),
          type === 'paragraph' ? id : undefined,
        );
        assert.equal(visible(styled(referenceId), definitions), '', `${type}: ${definitionId} -> ${referenceId}`);
        assert.equal(visible(styled('Ch&#105;ld'), definitions), '', `${type}: basedOn ${referenceId}`);
      }
    }
  });

  it('matches normalized literal whitespace in style definitions, references and basedOn IDs', () => {
    for (const type of ['paragraph', 'character']) {
      const styled = (id: string): string => paragraph(
        run('SECRET', type === 'character' ? `<w:rStyle w:val="${id}"/>` : ''),
        type === 'paragraph' ? id : undefined,
      );
      for (const whitespace of ['\n', '\t', '\r', '\r\n']) {
        const literalId = `Hidden${whitespace}Style`;
        for (const [definitionId, referenceId] of [
          [literalId, 'Hidden Style'],
          ['Hidden Style', literalId],
          [literalId, 'Hidden\tStyle'],
        ] as const) {
          const definitions = styles(
            style(definitionId, '<w:vanish/>', `w:type="${type}"`),
            style('Child', '<w:vanish w:val="0"/>', `w:type="${type}"`, referenceId),
          );
          assert.equal(visible(styled(referenceId), definitions), '');
          assert.equal(visible(styled('Child'), definitions), '');
        }
      }
    }
  });

  it('keeps character-reference whitespace distinct in style definitions, references and basedOn IDs', () => {
    for (const type of ['paragraph', 'character']) {
      const styled = (id: string): string => paragraph(
        run('text', type === 'character' ? `<w:rStyle w:val="${id}"/>` : ''),
        type === 'paragraph' ? id : undefined,
      );
      for (const entity of ['&#10;', '&#xA;', '&#9;', '&#x9;', '&#13;', '&#xD;', '&#13;&#10;']) {
        const numericId = `Hidden${entity}Style`;
        const numericDefinition = styles(
          style(numericId, '<w:vanish/>', `w:type="${type}"`),
          style('MatchedChild', '', `w:type="${type}"`, numericId),
          style('SpaceChild', '', `w:type="${type}"`, 'Hidden Style'),
        );
        assert.equal(visible(styled(numericId), numericDefinition), '');
        assert.equal(visible(styled('MatchedChild'), numericDefinition), '');
        assert.equal(visible(styled('Hidden Style'), numericDefinition), 'text');
        assert.equal(visible(styled('Hidden\nStyle'), numericDefinition), 'text');
        assert.equal(visible(styled('SpaceChild'), numericDefinition), 'text');
        const literalDefinition = styles(
          style('Hidden Style', '<w:vanish/>', `w:type="${type}"`),
          style('NumericChild', '', `w:type="${type}"`, numericId),
        );
        assert.equal(visible(styled(numericId), literalDefinition), 'text');
        assert.equal(visible(styled('NumericChild'), literalDefinition), 'text');
      }
    }
  });

  it('filters literal-whitespace style IDs in DOCX conversions without conflating numeric whitespace', async () => {
    const bytes = await docx(styles(
      style('Hidden\nParagraph', '<w:vanish/>', 'w:type="paragraph"'),
      style('Hidden\tCharacter', '<w:vanish/>', 'w:type="character"'),
      style('Child', '<w:vanish w:val="0"/>', 'w:type="character"', 'Hidden Character'),
      style('Hidden LiteralReference', '<w:vanish/>', 'w:type="character"'),
      style('Hidden BasedOn', '<w:vanish/>', 'w:type="character"'),
      style('Inherited', '', 'w:type="character"', 'Hidden\rBasedOn'),
      style('Numeric&#10;Style', '<w:vanish/>', 'w:type="character"'),
    ), paragraph(run('SECRET_paragraph'), 'Hidden Paragraph')
      + paragraph(run('SECRET_character', '<w:rStyle w:val="Child"/>'))
      + paragraph(run('SECRET_reference', '<w:rStyle w:val="Hidden\r\nLiteralReference"/>'))
      + paragraph(run('SECRET_basedOn', '<w:rStyle w:val="Inherited"/>'))
      + paragraph(run('shown', '<w:rStyle w:val="Numeric Style"/>')));
    assert.equal(await extractSearchText(bytes, { headersAndFooters: false }), 'shown');
    assert.equal((await convertDocxToText(bytes)).text, 'shown\n');
    assert.equal((await convertDocxToPlainText(bytes)).text, 'shown\n');
  });

  it('decodes on/off and default-style attribute encodings before applying their semantics', () => {
    const hiddenDefault = styles(style('Normal', '<w:vanish/>', 'w:type="paragr&#97;ph" w:default="&#x31;"'));
    assert.equal(visible(paragraph(run('secret')), hiddenDefault), '');
    const specialDefault = styles('<w:docDefaults><w:rPrDefault><w:rPr><w:specVanish/></w:rPr></w:rPrDefault></w:docDefaults>');
    const encodedCharacterDefault = styles(style('DefaultCharacter', '<w:vanish/>', 'w:type="charact&#x65;r" w:default="&#49;"'));
    assert.equal(visible(paragraph(run('secret')), encodedCharacterDefault), '');
    for (const value of ['&#48;', '&#x30;', 'f&#97;lse', 'o&#x66;f']) {
      assert.equal(visible(paragraph(run('shown', `<w:vanish w:val="${value}"/>`)), hiddenDefault), 'shown');
      const nonDefault = styles(style('NotDefault', '<w:vanish/>', `w:type="paragraph" w:default="${value}"`));
      assert.equal(visible(paragraph(run('shown')), nonDefault), 'shown');
      const falseChild = styles(
        style('Base', '<w:vanish/>', 'w:type="character"'),
        style('Child', `<w:vanish w:val="${value}"/>`, 'w:type="character"', 'Base'),
      );
      assert.equal(visible(paragraph(run('secret', '<w:rStyle w:val="Child"/>')), falseChild), '');
      assert.equal(visible(paragraph(run('shown', `<w:specVanish w:val="${value}"/>`)), specialDefault), 'shown');
    }
    for (const value of ['&#49;', '&#x31;', 'tr&#117;e', '&#x6f;n']) {
      assert.equal(visible(paragraph(run('secret', `<w:vanish w:val="${value}"/>`))), '');
      assert.equal(visible(paragraph(run('secret', `<w:specVanish w:val="${value}"/>`))), '');
      const trueChild = styles(
        style('Base', '<w:vanish/>', 'w:type="character"'),
        style('Child', `<w:vanish w:val="${value}"/>`, 'w:type="character"', 'Base'),
      );
      assert.equal(visible(paragraph(run('shown', '<w:rStyle w:val="Child"/>')), trueChild), 'shown');
    }
  });

  it('does not double-decode style IDs or turn an escaped literal reference into Hidden', () => {
    const definitions = styles(
      style('Hidden', '<w:vanish/>', 'w:type="character"'),
      style('H&amp;#105;dden', '', 'w:type="character"'),
      style('LiteralChild', '', 'w:type="character"', 'H&amp;#105;dden'),
    );
    assert.equal(visible(paragraph(run('shown', '<w:rStyle w:val="H&amp;#105;dden"/>')), definitions), 'shown');
    assert.equal(visible(paragraph(run('shown', '<w:rStyle w:val="LiteralChild"/>')), definitions), 'shown');
    assert.equal(visible(paragraph(run('secret', '<w:rStyle w:val="H&#105;dden"/>')), definitions), '');
    const literalHidden = styles(
      style('H&amp;#105;dden', '<w:vanish/>', 'w:type="character"'),
      style('LiteralChild', '', 'w:type="character"', 'H&amp;#105;dden'),
    );
    assert.equal(visible(paragraph(run('secret', '<w:rStyle w:val="LiteralChild"/>')), literalHidden), '');
    assert.equal(visible(paragraph(run('shown', '<w:rStyle w:val="Hidden"/>')), literalHidden), 'shown');
    assert.equal(visible(paragraph(run('secret', '<w:vanish w:val="&amp;#48;"/>'))), '');
  });

  it('keeps vanish and specVanish independent of tag order and override layer', () => {
    for (const properties of [
      '<w:vanish/><w:specVanish w:val="0"/>',
      '<w:specVanish w:val="0"/><w:vanish/>',
      '<w:specVanish/><w:vanish w:val="0"/>',
    ]) {
      assert.equal(visible(`<w:p>${run('secret', properties)}</w:p>`), '');
    }
    const definitions = styles(
      style('Normal', '<w:specVanish/><w:vanish/>', 'w:type="paragraph" w:default="1"'),
      style('VisibleVanish', '<w:vanish w:val="0"/>', 'w:type="character"'),
    );
    assert.equal(visible(`<w:p>${run('still secret', '<w:rStyle w:val="VisibleVanish"/>')}`
      + `${run('shown', '<w:vanish w:val="0"/><w:specVanish w:val="0"/>')}</w:p>`, definitions), 'shown');
  });

  it('ignores historical rPrChange values, including historical visible overrides', () => {
    const historicalVisible = '<w:rPrChange><w:rPr><w:vanish w:val="0"/></w:rPr></w:rPrChange>';
    const historicalHidden = '<w:rPrChange><w:rPr><w:vanish/></w:rPr></w:rPrChange>';
    assert.equal(visible(`<w:p>${run('secret', `<w:vanish/>${historicalVisible}`)}`
      + `${run('shown', historicalHidden)}</w:p>`), 'shown');
    const definitions = styles(style('Normal', `<w:vanish/>${historicalVisible}`, 'w:type="paragraph" w:default="1"'));
    assert.equal(visible(`<w:p>${run('secret')}</w:p>`, definitions), '');
    const oldDefault = styles('<w:docDefaults><w:rPrDefault><w:rPr>'
      + `<w:vanish w:val="0"/>${historicalHidden}</w:rPr></w:rPrDefault></w:docDefaults>`);
    assert.equal(visible(`<w:p>${run('shown')}</w:p>`, oldDefault), 'shown');
  });

  it('ignores old paragraph styles and paragraph-mark run properties', () => {
    const definitions = styles(
      style('Hidden', '<w:vanish/>', 'w:type="paragraph"'),
      style('Visible', '<w:vanish w:val="0"/>', 'w:type="paragraph"'),
    );
    const xml = '<w:p><w:pPr><w:pStyle w:val="Hidden"/><w:pPrChange><w:pPr>'
      + '<w:pStyle w:val="Visible"/></w:pPr></w:pPrChange></w:pPr>' + run('secret') + '</w:p>'
      + '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>' + run('shown') + '</w:p>';
    assert.equal(visible(xml, definitions), 'shown');
    const oldStyle = styles(style('Normal', '<w:vanish/>', 'w:type="paragraph" w:default="1"')
      .replace('<w:rPr>', '<w:pPr><w:pPrChange><w:pPr><w:rPr><w:vanish w:val="0"/></w:rPr></w:pPr></w:pPrChange></w:pPr><w:rPr>'));
    assert.equal(visible(`<w:p>${run('secret')}</w:p>`, oldStyle), '');
  });

  it('removes the union of nested hidden run ranges without dropping adjacent visible runs', () => {
    const inner = run('inner secret', '<w:vanish/>');
    const outer = `<w:r><w:rPr><w:vanish/></w:rPr><w:t>outer secret</w:t>`
      + `<w:drawing><w:txbxContent><w:p>${inner}${run('inner visible', '<w:vanish w:val="0"/>')}</w:p></w:txbxContent></w:drawing>`
      + '<w:t>outer tail</w:t></w:r>';
    const xml = `<w:document xmlns:w="${WORD_NAMESPACE}"><w:body><w:p>${run('before')}${outer}${run('after')}</w:p></w:body></w:document>`;
    const filtered = removeHiddenRuns(xml);
    assert.equal(xmlToLines(filtered), 'beforeafter');
    assert.equal(filtered, xml.replace(outer, ''));
    let malformed = false;
    new DOMParser({ onError: () => {malformed = true;} })
      .parseFromString(filtered, 'application/xml');
    assert.equal(malformed, false);
  });

  it('removes only the inner range when its outer run is visible', () => {
    const inner = run('secret', '<w:vanish/>');
    const xml = `<w:p><w:r><w:t>before</w:t><w:drawing>${inner}</w:drawing><w:t>after</w:t></w:r></w:p>`;
    assert.equal(removeHiddenRuns(xml), xml.replace(inner, ''));
  });

  it('handles deeply nested overlapping ranges and long style chains iteratively', () => {
    const depth = 10000;
    const xml = '<w:p>' + '<w:r><w:rPr><w:vanish/></w:rPr>'.repeat(depth)
      + '<w:t>secret</w:t>' + '</w:r>'.repeat(depth) + run('shown') + '</w:p>';
    assert.equal(removeHiddenRuns(xml), `<w:p>${run('shown')}</w:p>`);
    const definitions = styles(...Array.from({ length: depth }, (_, index) =>
      style(`s${index}`, index === depth - 1 ? '<w:vanish/>' : '', 'w:type="character"', index < depth - 1 ? `s${index + 1}` : '')));
    assert.equal(visible(`<w:p>${run('secret', '<w:rStyle w:val="s0"/>')}</w:p>`, definitions), '');
    assert.equal(readHiddenStyleInfo(styles(style('a', '', '', 'b'), style('b', '', '', 'a'))).byId.size, 0);
  });

  it('resolves long toggle chains iteratively and handles invalid cycles consistently', () => {
    const depth = 10000;
    const definitions = styles(...Array.from({ length: depth }, (_, index) =>
      style(`s${index}`, '<w:vanish/>', 'w:type="character"', index < depth - 1 ? `s${index + 1}` : '')));
    const resolved = readHiddenStyleInfo(definitions);
    assert.equal(resolved.byId.get('s0'), false);
    assert.equal(resolved.byId.get('s1'), true);
    assert.equal(xmlToLines(paragraph(run('shown', '<w:rStyle w:val="s0"/>')
      + run('secret', '<w:rStyle w:val="s1"/>')), resolved), 'shown');
    const cycle = [style('a', '<w:vanish/>', 'w:type="character"', 'b'), style('b', '', 'w:type="character"', 'a')];
    for (const entries of [cycle, [...cycle].reverse()]) {
      assert.equal(visible(paragraph(run('secret a', '<w:rStyle w:val="a"/>')
        + run('secret b', '<w:rStyle w:val="b"/>')), styles(...entries)), '');
    }
  });

  it('filters hidden defaults before search, Markdown, raw text and media-renderer preprocessing', async () => {
    const bytes = await docx(
      styles(style('Normal', '<w:vanish/>', 'w:type="paragraph" w:default="1"')),
      paragraph(run('secret') + run('shown', '<w:vanish w:val="0"/>')),
    );
    assert.equal(await extractSearchText(bytes, { headersAndFooters: false }), 'shown');
    assert.equal((await convertDocxToText(bytes)).text, 'shown\n');
    assert.equal((await convertDocxToPlainText(bytes)).text, 'shown\n');
    const filtered = await JSZip.loadAsync(await makeVisibleDocxBytes(bytes, await JSZip.loadAsync(bytes)));
    assert.ok(!(await filtered.file('word/document.xml')?.async('text'))?.includes('secret'));
  });

  it('filters encoded references and false child toggles in a real DOCX without losing visible toggles', async () => {
    const definitions = styles(
      style('H&#105;dden', '<w:vanish w:val="tr&#117;e"/>', 'w:type="paragraph"'),
      style('StillHidden', '<w:vanish w:val="f&#97;lse"/>', 'w:type="paragraph"', 'H&#x69;dden'),
      style('Visible', '<w:vanish/>', 'w:type="paragraph"', 'H&#105;dden'),
      style('C&#104;arHidden', '<w:vanish/>', 'w:type="character"'),
      style('CharStillHidden', '<w:vanish w:val="&#48;"/>', 'w:type="character"', 'CharH&#105;dden'),
      style('CharVisible', '<w:vanish/>', 'w:type="character"', 'CharHidden'),
    );
    const body = paragraph(run('SECRET_encoded_paragraph'), 'H&#105;dden')
      + paragraph(run('SECRET_false_paragraph'), 'St&#105;llHidden')
      + paragraph(run('paragraph toggle visible'), 'Visible')
      + paragraph(run('SECRET_encoded_character', '<w:rStyle w:val="CharH&#105;dden"/>'))
      + paragraph(run('SECRET_false_character', '<w:rStyle w:val="CharStillHidden"/>'))
      + paragraph(run('character toggle visible', '<w:rStyle w:val="CharVisible"/>'))
      + paragraph(run('combined toggles visible', '<w:rStyle w:val="CharH&#x69;dden"/>'), 'H&#105;dden')
      + paragraph(run('direct visible', '<w:vanish w:val="&#x30;"/>'), 'StillHidden')
      + paragraph(run('SECRET_direct_override', '<w:vanish w:val="&#x31;"/>'), 'Visible')
      + paragraph(run('literal reference visible', '<w:rStyle w:val="C&amp;#104;arHidden"/>'));
    const bytes = await docx(definitions, body);
    const expected = [
      'paragraph toggle visible', 'character toggle visible', 'combined toggles visible',
      'direct visible', 'literal reference visible',
    ];
    for (const text of [
      await extractSearchText(bytes, { headersAndFooters: false }),
      (await convertDocxToText(bytes)).text,
      (await convertDocxToPlainText(bytes)).text,
    ]) {
      assert.ok(!text.includes('SECRET'), text);
      assert.deepEqual(text.trim().split(/\n+/), expected);
    }
    const filtered = await JSZip.loadAsync(await makeVisibleDocxBytes(bytes, await JSZip.loadAsync(bytes)));
    const filteredXml = await filtered.file('word/document.xml')?.async('text');
    assert.ok(!filteredXml?.includes('SECRET'));
    for (const text of expected) {assert.ok(filteredXml?.includes(text), text);}
  });

  it('removes text inside a table with a hidden tblStyle', () => {
    const definitions = styles(
      style('HiddenTable', '<w:vanish/>', 'w:type="table"'),
    );
    const tableXml = '<w:tbl>'
      + '<w:tblPr><w:tblStyle w:val="HiddenTable"/></w:tblPr>'
      + '<w:tr><w:tc>' + paragraph(run('table secret')) + '</w:tc></w:tr>'
      + '</w:tbl>'
      + paragraph(run('visible outside'));
    const styleInfo = readHiddenStyleInfo(definitions);
    const cleaned = removeHiddenRuns(tableXml, styleInfo);
    assert.ok(!cleaned.includes('table secret'), 'table secret should be removed');
    assert.ok(cleaned.includes('visible outside'), 'visible outside should remain');
    assert.equal(visible(tableXml, definitions), 'visible outside');
  });

  it('allows direct run vanish=0 to override a hidden tblStyle', () => {
    const definitions = styles(
      style('HiddenTable', '<w:vanish/>', 'w:type="table"'),
    );
    const tableXml = '<w:tbl>'
      + '<w:tblPr><w:tblStyle w:val="HiddenTable"/></w:tblPr>'
      + '<w:tr><w:tc>' + paragraph(run('table secret') + run('table revealed', '<w:vanish w:val="0"/>')) + '</w:tc></w:tr>'
      + '</w:tbl>';
    const styleInfo = readHiddenStyleInfo(definitions);
    const cleaned = removeHiddenRuns(tableXml, styleInfo);
    assert.ok(!cleaned.includes('table secret'));
    assert.ok(cleaned.includes('table revealed'));
    assert.equal(visible(tableXml, definitions), 'table revealed');
  });

  it('removes text inside the first row when tblStyle has conditional firstRow vanish', () => {
    const definitions = styles(
      '<w:style w:type="table" w:styleId="T"><w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>',
    );
    const tableXml = '<w:tbl>'
      + '<w:tblPr><w:tblStyle w:val="T"/></w:tblPr>'
      + '<w:tr><w:tc>' + paragraph(run('hidden header')) + '</w:tc></w:tr>'
      + '<w:tr><w:tc>' + paragraph(run('visible data row')) + '</w:tc></w:tr>'
      + '</w:tbl>';
    const styleInfo = readHiddenStyleInfo(definitions);
    const cleaned = removeHiddenRuns(tableXml, styleInfo);
    assert.ok(!cleaned.includes('hidden header'), 'firstRow must be removed');
    assert.ok(cleaned.includes('visible data row'), 'subsequent rows must remain');
    assert.equal(visible(tableXml, definitions), 'visible data row');
  });

  it('respects tblLook w:firstRow=0 to keep first row visible', () => {
    const definitions = styles(
      '<w:style w:type="table" w:styleId="T"><w:tblStylePr w:type="firstRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>',
    );
    const tableXml = '<w:tbl>'
      + '<w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstRow="0"/></w:tblPr>'
      + '<w:tr><w:tc>' + paragraph(run('kept header')) + '</w:tc></w:tr>'
      + '</w:tbl>';
    const styleInfo = readHiddenStyleInfo(definitions);
    const cleaned = removeHiddenRuns(tableXml, styleInfo);
    assert.ok(cleaned.includes('kept header'), 'tblLook firstRow=0 should keep header visible');
  });
  it('removes text inside the last row when tblStyle has conditional lastRow vanish', () => {
    const definitions = styles(
      '<w:style w:type="table" w:styleId="T"><w:tblStylePr w:type="lastRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>',
    );
    const tableXml = '<w:tbl>'
      + '<w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:lastRow="1"/></w:tblPr>'
      + '<w:tr><w:tc>' + paragraph(run('visible header')) + '</w:tc></w:tr>'
      + '<w:tr><w:tc>' + paragraph(run('visible data')) + '</w:tc></w:tr>'
      + '<w:tr><w:tc>' + paragraph(run('hidden footer')) + '</w:tc></w:tr>'
      + '</w:tbl>';
    const styleInfo = readHiddenStyleInfo(definitions);
    const cleaned = removeHiddenRuns(tableXml, styleInfo);
    assert.ok(cleaned.includes('visible header'), 'first row must remain');
    assert.ok(cleaned.includes('visible data'), 'middle row must remain');
    assert.ok(!cleaned.includes('hidden footer'), 'lastRow must be removed');
  });

  it('removes text in last row when explicit cnfStyle designates lastRow', () => {
    const definitions = styles(
      '<w:style w:type="table" w:styleId="T"><w:tblStylePr w:type="lastRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>',
    );
    const tableXml = '<w:tbl>'
      + '<w:tblPr><w:tblStyle w:val="T"/></w:tblPr>'
      + '<w:tr><w:trPr><w:cnfStyle w:val="100000000000"/></w:trPr><w:tc>' + paragraph(run('header')) + '</w:tc></w:tr>'
      + '<w:tr><w:trPr><w:cnfStyle w:val="010000000000"/></w:trPr><w:tc>' + paragraph(run('secret summary')) + '</w:tc></w:tr>'
      + '</w:tbl>';
    const styleInfo = readHiddenStyleInfo(definitions);
    const cleaned = removeHiddenRuns(tableXml, styleInfo);
    assert.ok(cleaned.includes('header'));
    assert.ok(!cleaned.includes('secret summary'));
  });

  it('removes text in column when tblStyle has conditional firstCol vanish', () => {
    const definitions = styles(
      '<w:style w:type="table" w:styleId="T"><w:tblStylePr w:type="firstCol"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>',
    );
    const tableXml = '<w:tbl>'
      + '<w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstColumn="1"/></w:tblPr>'
      + '<w:tr>'
      + '<w:tc>' + paragraph(run('hidden col 0')) + '</w:tc>'
      + '<w:tc>' + paragraph(run('visible col 1')) + '</w:tc>'
      + '</w:tr>'
      + '</w:tbl>';
    const styleInfo = readHiddenStyleInfo(definitions);
    const cleaned = removeHiddenRuns(tableXml, styleInfo);
    assert.ok(!cleaned.includes('hidden col 0'));
    assert.ok(cleaned.includes('visible col 1'));
  });

  it('uses the logical table grid when a row starts after gridBefore columns', () => {
    const definitions = styles(
      '<w:style w:type="table" w:styleId="T"><w:tblStylePr w:type="firstCol"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>',
    );
    const tableXml = '<w:tbl>'
      + '<w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstColumn="1"/></w:tblPr>'
      + '<w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>'
      + '<w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>'
      + '<w:tc>' + paragraph(run('visible second grid column')) + '</w:tc>'
      + '</w:tr></w:tbl>';
    const cleaned = removeHiddenRuns(tableXml, readHiddenStyleInfo(definitions));
    assert.ok(cleaned.includes('visible second grid column'), 'gridBefore must prevent first-column formatting');
  });

  it('removes text in banded rows when tblStyle has conditional band1H vanish', () => {
    const definitions = styles(
      '<w:style w:type="table" w:styleId="T"><w:tblStylePr w:type="band1H"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>',
    );
    const tableXml = '<w:tbl>'
      + '<w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstRow="1" w:noHBand="0"/></w:tblPr>'
      + '<w:tr><w:tc>' + paragraph(run('header row')) + '</w:tc></w:tr>'
      + '<w:tr><w:tc>' + paragraph(run('odd banded row')) + '</w:tc></w:tr>'
      + '<w:tr><w:tc>' + paragraph(run('even row')) + '</w:tc></w:tr>'
      + '</w:tbl>';
    const styleInfo = readHiddenStyleInfo(definitions);
    const cleaned = removeHiddenRuns(tableXml, styleInfo);
    assert.ok(cleaned.includes('header row'), 'header row must remain');
    assert.ok(!cleaned.includes('odd banded row'), 'band1H row must be removed');
    assert.ok(cleaned.includes('even row'), 'even row must remain');
  });

  it('removes text inside a table with a hidden tblStyle using specVanish', () => {
    const definitions = styles(
      style('SpecHiddenTable', '<w:specVanish/>', 'w:type="table"'),
    );
    const tableXml = '<w:tbl>'
      + '<w:tblPr><w:tblStyle w:val="SpecHiddenTable"/></w:tblPr>'
      + '<w:tr><w:tc>' + paragraph(run('spec secret')) + '</w:tc></w:tr>'
      + '</w:tbl>';
    const styleInfo = readHiddenStyleInfo(definitions);
    const cleaned = removeHiddenRuns(tableXml, styleInfo);
    assert.ok(!cleaned.includes('spec secret'));
    assert.equal(visible(tableXml, definitions), '');
  });
});


describe('mc:AlternateContent resolution', () => {
  const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const WPS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
  const WPG_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
  const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';

  it('selects the first Choice whose Requires prefixes are all understood and drops Fallback', () => {
    const xml = `<w:document xmlns:w="${WORD_NAMESPACE}" xmlns:mc="${MC_NS}" xmlns:wps="${WPS_NS}" xmlns:wpg="${WPG_NS}" xmlns:future="http://example.com/future">`
      + '<w:body><w:p><mc:AlternateContent>'
      + '<mc:Choice Requires="future"><w:r><w:t>UNSUPPORTED</w:t></w:r></mc:Choice>'
      + '<mc:Choice Requires="wps future"><w:r><w:t>PARTIAL_UNSUPPORTED</w:t></w:r></mc:Choice>'
      + '<mc:Choice Requires="wps wpg"><w:r><w:t>CHOSEN</w:t></w:r></mc:Choice>'
      + '<mc:Choice Requires="wps"><w:r><w:t>SECOND_SUPPORTED</w:t></w:r></mc:Choice>'
      + '<mc:Fallback><w:r><w:t>FALLBACK_INJECTION</w:t></w:r></mc:Fallback>'
      + '</mc:AlternateContent></w:p></w:body></w:document>';
    const resolved = resolveAlternateContent(xml);
    assert.ok(resolved.includes('CHOSEN'));
    assert.ok(!resolved.includes('UNSUPPORTED'));
    assert.ok(!resolved.includes('SECOND_SUPPORTED'));
    assert.ok(!resolved.includes('FALLBACK_INJECTION'));
    assert.ok(!resolved.includes('mc:AlternateContent'));
  });

  it('falls back when Requires is unsupported, empty, missing, unbound, or rebound to an unknown URI', () => {
    const cases = [
      `<w:document xmlns:w="${WORD_NAMESPACE}" xmlns:mc="${MC_NS}" xmlns:custom="http://example.com/custom">`
        + '<w:body><mc:AlternateContent><mc:Choice Requires="custom"><w:p><w:r><w:t>NO</w:t></w:r></w:p></mc:Choice>'
        + '<mc:Fallback><w:p><w:r><w:t>YES</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent></w:body></w:document>',
      `<w:document xmlns:w="${WORD_NAMESPACE}" xmlns:mc="${MC_NS}">`
        + '<w:body><mc:AlternateContent><mc:Choice Requires="wps"><w:p><w:r><w:t>NO</w:t></w:r></w:p></mc:Choice>'
        + '<mc:Fallback><w:p><w:r><w:t>YES</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent></w:body></w:document>',
      `<w:document xmlns:w="${WORD_NAMESPACE}" xmlns:mc="${MC_NS}" xmlns:wps="http://example.com/spoofed">`
        + '<w:body><mc:AlternateContent><mc:Choice Requires="wps"><w:p><w:r><w:t>NO</w:t></w:r></w:p></mc:Choice>'
        + '<mc:Fallback><w:p><w:r><w:t>YES</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent></w:body></w:document>',
      `<w:document xmlns:w="${WORD_NAMESPACE}" xmlns:mc="${MC_NS}">`
        + '<w:body><mc:AlternateContent><mc:Choice Requires=""><w:p><w:r><w:t>NO</w:t></w:r></w:p></mc:Choice>'
        + '<mc:Fallback><w:p><w:r><w:t>YES</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent></w:body></w:document>',
      `<w:document xmlns:w="${WORD_NAMESPACE}" xmlns:mc="${MC_NS}">`
        + '<w:body><mc:AlternateContent><mc:Choice><w:p><w:r><w:t>NO</w:t></w:r></w:p></mc:Choice>'
        + '<mc:Fallback><w:p><w:r><w:t>YES</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent></w:body></w:document>',
    ];
    for (const xml of cases) {
      const resolved = resolveAlternateContent(xml);
      assert.ok(resolved.includes('YES'), resolved);
      assert.ok(!resolved.includes('NO'), resolved);
    }
  });

  it('recognizes non-default MC and Choice prefixes and propagates local xmlns declarations', () => {
    const xml = `<w:document xmlns:w="${WORD_NAMESPACE}" xmlns:x="${MC_NS}">`
      + `<w:body><x:AlternateContent xmlns:sh="${WPS_NS}">`
      + '<x:Choice Requires="sh"><w:p><sh:wsp/><w:r><w:t>CUSTOM_PREFIX_OK</w:t></w:r></w:p></x:Choice>'
      + '<x:Fallback><w:p><w:r><w:t>HIDDEN_FALLBACK</w:t></w:r></w:p></x:Fallback>'
      + '</x:AlternateContent></w:body></w:document>';
    const resolved = resolveAlternateContent(xml);
    assert.ok(resolved.includes('CUSTOM_PREFIX_OK'));
    assert.ok(!resolved.includes('HIDDEN_FALLBACK'));
    let malformed = false;
    new DOMParser({ onError: () => {malformed = true;} })
      .parseFromString(resolved, 'application/xml');
    assert.equal(malformed, false, `unwrapped XML must remain well-formed: ${resolved}`);
  });

  it('resolves nested AlternateContent blocks and self-closing empty Choices', () => {
    const xml = `<w:document xmlns:w="${WORD_NAMESPACE}" xmlns:mc="${MC_NS}" xmlns:wps="${WPS_NS}" xmlns:w14="${W14_NS}" xmlns:x="http://example.com/x">`
      + '<w:body><w:p>'
      + '<mc:AlternateContent>'
      + '<mc:Choice Requires="wps">'
      + '<mc:AlternateContent>'
      + '<mc:Choice Requires="x"><w:r><w:t>INNER_UNSUPPORTED</w:t></w:r></mc:Choice>'
      + '<mc:Fallback><w:r><w:t>INNER_FALLBACK_KEPT</w:t></w:r></mc:Fallback>'
      + '</mc:AlternateContent>'
      + '</mc:Choice>'
      + '<mc:Fallback><w:r><w:t>OUTER_FALLBACK_DROPPED</w:t></w:r></mc:Fallback>'
      + '</mc:AlternateContent>'
      + '<mc:AlternateContent><mc:Choice Requires="w14"/><mc:Fallback><w:r><w:t>DROPPED_BY_EMPTY_CHOICE</w:t></w:r></mc:Fallback></mc:AlternateContent>'
      + '</w:p></w:body></w:document>';
    const resolved = resolveAlternateContent(xml);
    assert.ok(resolved.includes('INNER_FALLBACK_KEPT'));
    assert.ok(!resolved.includes('INNER_UNSUPPORTED'));
    assert.ok(!resolved.includes('OUTER_FALLBACK_DROPPED'));
    assert.ok(!resolved.includes('DROPPED_BY_EMPTY_CHOICE'));
  });
});

describe('Single-pass xmlTextContent scanner', () => {
  it('collects only w:t, a:t, m:t and CDATA inside them while ignoring inter-tag formatting whitespace', () => {
    const prettyXml = [
      '<w:body>',
      '  <w:p>',
      '    <w:r>',
      '      <w:t>inter</w:t>',
      '    </w:r>',
      '    <w:r>',
      '      <w:t><![CDATA[national]]></w:t>',
      '    </w:r>',
      '    <w:r><w:t/></w:r>',
      '    <a:r><a:t> diagram</a:t></a:r>',
      '    <m:r><m:t> x+1</m:t></m:r>',
      '  </w:p>',
      '  <w:ignored>SHOULD_NOT_LEAK</w:ignored>',
      '</w:body>',
    ].join('\n');
    assert.equal(xmlTextContent(prettyXml), 'international diagram x+1\n');
  });

  it('skips non-visible subtrees and only emits tab/br/cr on opening tags', () => {
    const xml = '<w:p>'
      + '<w:r><w:t>A</w:t><w:tab></w:tab><w:t>B</w:t><w:br></w:br><w:t>C</w:t><w:cr></w:cr><w:t>D</w:t></w:r>'
      + '<w:del><w:r><w:t>DEL_LEAK</w:t><w:br/></w:r></w:del>'
      + '<w:moveFrom><w:p><w:r><w:t>MOVE_FROM_LEAK</w:t></w:r></w:p></w:moveFrom>'
      + '<w:r><w:instrText>INSTR_LEAK</w:instrText><w:delInstrText>DEL_INSTR_LEAK</w:delInstrText><w:fldData>QkFTRTY0</w:fldData></w:r>'
      + '<mc:Fallback><w:r><w:t>FALLBACK_LEAK</w:t></w:r></mc:Fallback>'
      + '</w:p>';
    assert.equal(xmlTextContent(xml), 'A\tB\nC\nD\n');
  });

  it('resolves custom XML prefixes and default xmlns for hidden-run removal and text extraction', () => {
    const customStyles = `<s:styles xmlns:s="${WORD_NAMESPACE}">`
      + '<s:style s:type="paragraph" s:styleId="HiddenPara"><s:rPr><s:vanish/></s:rPr></s:style>'
      + '<s:style s:type="table" s:styleId="HiddenTbl"><s:tblStylePr s:type="firstRow"><s:rPr><s:vanish/></s:rPr></s:tblStylePr></s:style>'
      + '</s:styles>';
    const customDoc = `<x:document xmlns:x="${WORD_NAMESPACE}" xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:eq="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:compat="http://schemas.openxmlformats.org/markup-compatibility/2006">`
      + '<x:body>'
      + '<x:p><x:pPr><x:pStyle x:val="HiddenPara"/></x:pPr>'
      + '<x:r><x:t>SECRET_STYLE</x:t></x:r>'
      + '<x:r><x:rPr><x:vanish x:val="0"/></x:rPr><x:t>VISIBLE_OVERRIDE</x:t></x:r>'
      + '</x:p>'
      + '<x:p>'
      + '<x:r><x:rPr><x:vanish/></x:rPr><x:t>SECRET_DIRECT</x:t></x:r>'
      + '<x:r><x:rPr><x:specVanish/></x:rPr><x:t>SECRET_SPEC</x:t></x:r>'
      + '<x:r><x:rPr><x:rPrChange><x:rPr><x:vanish/></x:rPr></x:rPrChange></x:rPr><x:t>VISIBLE_HISTORICAL</x:t></x:r>'
      + '<x:del><x:r><x:t>SECRET_DEL</x:t></x:r></x:del>'
      + '<compat:Fallback><x:r><x:t>SECRET_FALLBACK</x:t></x:r></compat:Fallback>'
      + '<d:r><d:t> shape</d:t></d:r><eq:r><eq:t> math</eq:t></eq:r>'
      + '</x:p>'
      + '<x:tbl><x:tblPr><x:tblStyle x:val="HiddenTbl"/></x:tblPr>'
      + '<x:tr><x:tc><x:p><x:r><x:t>SECRET_TBL_ROW</x:t></x:r></x:p></x:tc></x:tr>'
      + '<x:tr><x:tc><x:p><x:r><x:t>VISIBLE_TBL_ROW</x:t></x:r></x:p></x:tc></x:tr>'
      + '</x:tbl>'
      + '</x:body></x:document>';

    const styleInfo = readHiddenStyleInfo(customStyles);
    const cleaned = removeHiddenRuns(customDoc, styleInfo);
    assert.ok(!cleaned.includes('SECRET_STYLE'));
    assert.ok(!cleaned.includes('SECRET_DIRECT'));
    assert.ok(!cleaned.includes('SECRET_SPEC'));
    assert.ok(!cleaned.includes('SECRET_TBL_ROW'));
    assert.equal(
      xmlToLines(customDoc, styleInfo),
      'VISIBLE_OVERRIDE\nVISIBLE_HISTORICAL shape math\nVISIBLE_TBL_ROW',
    );
    const stripped = removeWordElements(cleaned, new Set(['vanish', 'specVanish']));
    assert.ok(!stripped.includes('<x:vanish'));
    assert.ok(!stripped.includes('<x:specVanish'));
  });

  it('resolves default xmlns (no prefix) and Strict OOXML URIs without allowing spoofed w: overrides', () => {
    const defaultStyles = `<styles xmlns="${WORD_NAMESPACE}">`
      + '<style type="character" styleId="SecretChar"><rPr><vanish/></rPr></style>'
      + '</styles>';
    const defaultDoc = `<document xmlns="${WORD_NAMESPACE}" xmlns:w="http://example.com/spoof">`
      + '<body><p>'
      + '<r><rPr><vanish/><w:vanish w:val="0"/></rPr><t>SECRET_DEFAULT</t></r>'
      + '<r><rPr><rStyle val="SecretChar"/></rPr><t>SECRET_CHAR_STYLE</t></r>'
      + '<r><rPr><rStyle val="SecretChar"/><vanish val="0"/></rPr><t>VISIBLE_DEFAULT</t></r>'
      + '<r><rPr><w:vanish/></rPr><t> KEPT_SPOOF</t></r>'
      + '</p></body></document>';

    const styleInfo = readHiddenStyleInfo(defaultStyles);
    const cleaned = removeHiddenRuns(defaultDoc, styleInfo);
    assert.ok(!cleaned.includes('SECRET_DEFAULT'));
    assert.ok(!cleaned.includes('SECRET_CHAR_STYLE'));
    assert.equal(xmlToLines(defaultDoc, styleInfo), 'VISIBLE_DEFAULT KEPT_SPOOF');

    const stripped = removeWordElements(cleaned, new Set(['vanish', 'specVanish']));
    assert.ok(!stripped.includes('<vanish'));
    assert.ok(stripped.includes('<w:vanish/>'), 'foreign-namespace element must not be removed');

    const strictXml = '<p:document xmlns:p="http://purl.oclc.org/ooxml/wordprocessingml/main">'
      + '<p:body><p:p>'
      + '<p:r><p:rPr><p:vanish/></p:rPr><p:t>SECRET_STRICT</p:t></p:r>'
      + '<p:r><p:t>VISIBLE_STRICT</p:t></p:r>'
      + '</p:p></p:body></p:document>';
    assert.equal(xmlToLines(strictXml), 'VISIBLE_STRICT');
    const currentTags = [...scanCurrentXmlTags(
      '<p:p xmlns:p="http://purl.oclc.org/ooxml/wordprocessingml/main"><p:pPr><p:pPrChange><p:pPr><p:outlineLvl p:val="0"/></p:pPr></p:pPrChange></p:pPr></p:p>',
    )];
    assert.ok(!currentTags.some((tag) => tag.localName === 'outlineLvl'));
  });
});
