import { strict as assert } from 'node:assert';
import { describe, it } from 'mocha';
import { MAX_NESTING_DEPTH, decodeEntities, htmlToText, parseHtml } from '../../src/text/htmlToText';

describe('Diff text: blocks', () => {
  it('writes one line per paragraph, separated by a blank line', () => {
    assert.equal(
      htmlToText('<p>First</p><p>Second</p>'),
      'First\n\nSecond\n',
    );
  });

  it('keeps a heading level as its own marker', () => {
    assert.equal(
      htmlToText('<h1>Title</h1><h3>Deeper</h3>'),
      '# Title\n\n### Deeper\n',
    );
  });

  it('collapses the whitespace Word moves around', () => {
    assert.equal(
      htmlToText('<p>  spaced   out\n\ttext  </p>'),
      'spaced out text\n',
    );
  });

  it('drops empty paragraphs rather than diffing their count', () => {
    assert.equal(
      htmlToText('<p>One</p><p></p><p>  </p><p>Two</p>'),
      'One\n\nTwo\n',
    );
  });

  it('splits a paragraph where a line break asked for one', () => {
    assert.equal(
      htmlToText('<p>First line<br />Second line</p>'),
      'First line\nSecond line\n',
    );
  });

  it('prefixes every line of a blockquote', () => {
    assert.equal(
      htmlToText('<blockquote><p>Quoted</p><p>Still quoted</p></blockquote>'),
      '> Quoted\n\n> Still quoted\n',
    );
  });

  it('returns an empty string for a document with no readable text', () => {
    assert.equal(htmlToText(''), '');
    assert.equal(htmlToText('<p></p>'), '');
  });
});

describe('Diff text: inline formatting', () => {
  it('marks bold, italic and struck-through runs', () => {
    assert.equal(
      htmlToText('<p><strong>b</strong> <em>i</em> <s>s</s></p>'),
      '**b** *i* ~~s~~\n',
    );
  });

  it('keeps the spacing around a formatted run outside its markers', () => {
    assert.equal(htmlToText('<p>a<strong> bold </strong>b</p>'), 'a **bold** b\n');
  });

  it('does not emit markers around an empty run', () => {
    assert.equal(htmlToText('<p>plain<strong></strong></p>'), 'plain\n');
  });

  it('keeps the target of a link that leaves the document', () => {
    assert.equal(
      htmlToText('<p><a href="https://example.com">Example</a></p>'),
      '[Example](https://example.com)\n',
    );
  });

  it('drops the target of a link back into the document', () => {
    // Footnote and bookmark targets are identifiers mammoth generated, so they
    // would change without the document changing.
    assert.equal(
      htmlToText('<p>Text<sup><a href="#footnote-1">[1]</a></sup></p>'),
      'Text[1]\n',
    );
  });

  it('wraps each line separately when emphasis spans a line break', () => {
    assert.equal(htmlToText('<p><strong>First<br />Second</strong></p>'), '**First**\n**Second**\n');
    assert.equal(htmlToText('<p><em>One<br />Two</em></p>'), '*One*\n*Two*\n');
    assert.equal(htmlToText('<p><s>Old<br />Lines</s></p>'), '~~Old~~\n~~Lines~~\n');
    assert.equal(htmlToText('<p><strong><em>Both<br />Lines</em></strong></p>'), '***Both***\n***Lines***\n');
  });

  it('folds line breaks inside link text so the link stays on one line', () => {
    assert.equal(
      htmlToText('<p><a href="https://example.com">First<br />Second</a></p>'),
      '[First Second](https://example.com)\n',
    );
  });
});

describe('Diff text: images', () => {
  it('reduces an inlined image to a stable digest', () => {
    const base64 = `data:image/png;base64,${'A'.repeat(500)}`;
    const first = htmlToText(`<p><img alt="Chart" src="${base64}" /></p>`);
    const second = htmlToText(`<p><img alt="Chart" src="${base64}" /></p>`);

    assert.equal(first, second);
    assert.match(first, /^!\[Chart]\(image:[0-9a-f]{64}\)\n$/);
    assert.ok(!first.includes('AAAA'), 'the base64 itself must not reach the diff');
  });

  it('changes the digest when the image changes', () => {
    const one = htmlToText(`<p><img src="data:image/png;base64,${'A'.repeat(500)}" /></p>`);
    const two = htmlToText(`<p><img src="data:image/png;base64,${'B'.repeat(500)}" /></p>`);
    assert.notEqual(one, two);
  });

  it('keeps a source short enough to read as it is', () => {
    assert.equal(
      htmlToText('<p><img alt="Logo" src="docx-image:1a2b3c4d" /></p>'),
      '![Logo](docx-image:1a2b3c4d)\n',
    );
  });

  it('names an image with no alternative text', () => {
    assert.equal(htmlToText('<p><img src="docx-image:00" /></p>'), '![image](docx-image:00)\n');
  });
});

describe('Diff text: the diff editor only (forDiff)', () => {
  const digest = 'ab'.repeat(32);
  const image = `<img alt="Logo" src="docx-image:${digest}" data-showdocx-type="image/PNG" data-showdocx-size="12698" />`;

  it('labels a document image with its type and size beside a short digest', () => {
    assert.equal(
      htmlToText(`<p>${image}</p>`, { forDiff: true }),
      '![Logo](docx-image:abababababab "image/png, 12.4 KB")\n',
    );
  });

  it('labels an image inside a link and a table cell the same way', () => {
    const linked = htmlToText(`<p><a href="https://example.com">${image}</a></p>`, { forDiff: true });
    assert.ok(linked.includes('docx-image:abababababab "image/png, 12.4 KB"'), linked);
    const cell = htmlToText(`<table><tr><td>${image}</td></tr></table>`, { forDiff: true });
    assert.ok(cell.includes('docx-image:abababababab "image/png, 12.4 KB"'), cell);
  });

  it('leaves out a content type that could break out of the title', () => {
    const forged = `<img src="docx-image:${digest}" data-showdocx-type='image/png" onerror="x' data-showdocx-size="10" />`;
    assert.equal(htmlToText(`<p>${forged}</p>`, { forDiff: true }), '![image](docx-image:abababababab "10 B")\n');
  });

  it('writes any other image as it would outside the diff', () => {
    const base64 = `<img alt="Chart" src="data:image/png;base64,${'A'.repeat(500)}" />`;
    assert.equal(htmlToText(`<p>${base64}</p>`, { forDiff: true }), htmlToText(`<p>${base64}</p>`));
  });

  it('keeps the full digest and no details for every other caller', () => {
    assert.equal(htmlToText(`<p>${image}</p>`), `![Logo](docx-image:${digest})\n`);
  });

  const wideRow = (label: string) => `<tr><td>${label} ${'a'.repeat(60)}</td><td>${'b'.repeat(60)}</td><td>c</td></tr>`;

  it('puts each cell of a row too wide to read on its own line', () => {
    const html = `<table><tr><td>H1</td><td>H2</td><td>H3</td></tr>${wideRow('one')}<tr><td>x</td><td>y</td><td>z</td></tr></table>`;
    assert.equal(
      htmlToText(html, { forDiff: true }),
      [
        '| H1 | H2 | H3 |',
        '| --- | --- | --- |',
        `| one ${'a'.repeat(60)}`,
        `  | ${'b'.repeat(60)}`,
        '  | c |',
        '| x | y | z |',
        '',
      ].join('\n'),
    );
  });

  it('changes only the edited cell line of a stacked row', () => {
    const before = htmlToText(`<table>${wideRow('one')}</table>`, { forDiff: true }).split('\n');
    const after = htmlToText(`<table>${wideRow('two')}</table>`, { forDiff: true }).split('\n');
    assert.equal(before.length, after.length);
    const changed = before.filter((line, index) => line !== after[index]);
    assert.deepEqual(changed, [`| one ${'a'.repeat(60)}`]);
  });

  it('keeps every row on one line for every other caller', () => {
    const text = htmlToText(`<table>${wideRow('one')}</table>`);
    assert.equal(text.split('\n')[0], `| one ${'a'.repeat(60)} | ${'b'.repeat(60)} | c |`);
  });
});

describe('Diff text: lists', () => {
  it('writes one line per bullet', () => {
    assert.equal(
      htmlToText('<ul><li>One</li><li>Two</li></ul>'),
      '- One\n- Two\n',
    );
  });

  it('numbers every ordered item 1., so inserting one does not renumber the rest', () => {
    const before = htmlToText('<ol><li>Alpha</li><li>Beta</li><li>Gamma</li></ol>');
    const after = htmlToText('<ol><li>Alpha</li><li>New</li><li>Beta</li><li>Gamma</li></ol>');

    assert.equal(before, '1. Alpha\n1. Beta\n1. Gamma\n');
    const changed = differingLines(before, after);
    assert.equal(changed, 1, `expected one added line, got ${changed}`);
  });

  it('numbers items for real when the numbers are the information', () => {
    // What the language model tool asks for: it answers questions about the
    // document, where "clause 3" has to be findable.
    assert.equal(
      htmlToText(
        '<ol><li>Alpha</li><li>Beta</li><li>Gamma</li></ol>',
        { stableOrderedNumbers: false },
      ),
      '1. Alpha\n2. Beta\n3. Gamma\n',
    );
  });

  it('numbers each list from one again', () => {
    assert.equal(
      htmlToText('<ol><li>a</li></ol><p>between</p><ol><li>b</li><li>c</li></ol>', {
        stableOrderedNumbers: false,
      }),
      '1. a\n\nbetween\n\n1. b\n2. c\n',
    );
  });

  it('indents a nested list under its item', () => {
    assert.equal(
      htmlToText('<ul><li>Outer<ul><li>Inner</li></ul></li></ul>'),
      '- Outer\n  - Inner\n',
    );
  });

  it('indents nested blocks under ordered items by the marker width', () => {
    assert.equal(
      htmlToText('<ol><li>Outer<ol><li>Inner</li></ol></li></ol>'),
      '1. Outer\n   1. Inner\n',
    );
    const items = `${'<li>Item</li>'.repeat(9)}<li>Ten<ul><li>Sub</li></ul></li>`;
    const rendered = htmlToText(`<ol>${items}</ol>`, { stableOrderedNumbers: false });
    assert.ok(rendered.endsWith('10. Ten\n    - Sub\n'), `unexpected output:\n${rendered}`);
  });

  it('reads an item whose text mammoth wrapped in a paragraph', () => {
    assert.equal(htmlToText('<ul><li><p>Wrapped</p></li></ul>'), '- Wrapped\n');
  });
});

describe('Diff text: tables', () => {
  it('writes one line per row, with a separator that never changes', () => {
    assert.equal(
      htmlToText(
        '<table><tr><th>A</th><th>B</th></tr><tr><td>1</td><td>2</td></tr></table>',
      ),
      '| A | B |\n| --- | --- |\n| 1 | 2 |\n',
    );
  });

  it('changes one line when one cell changes', () => {
    const before = htmlToText(
      '<table><tr><td>a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>',
    );
    const after = htmlToText(
      '<table><tr><td>a</td><td>b</td></tr><tr><td>c</td><td>CHANGED</td></tr></table>',
    );
    assert.equal(differingLines(before, after), 1);
  });

  it('holds a merged cell open so the rows below stay aligned', () => {
    assert.equal(
      htmlToText(
        '<table><tr><td colspan="2">Wide</td></tr><tr><td>a</td><td>b</td></tr></table>',
      ),
      '| Wide |  |\n| --- | --- |\n| a | b |\n',
    );
  });

  it('keeps vertically merged cells aligned across rows', () => {
    assert.equal(
      htmlToText(
        '<table><tr><th>Category</th><th>Item</th></tr><tr><td rowspan="2">Fruit</td><td>Apple</td></tr><tr><td>Banana</td></tr></table>',
      ),
      '| Category | Item |\n| --- | --- |\n| Fruit | Apple |\n|  | Banana |\n',
    );
  });

  it('tracks combined rowspan and colspan without shifting subsequent cells', () => {
    assert.equal(
      htmlToText(
        '<table><tr><th>A</th><th>B</th><th>C</th></tr>'
        + '<tr><td rowspan="2" colspan="2">AB</td><td>C1</td></tr>'
        + '<tr><td>C2</td></tr>'
        + '<tr><td>A3</td><td>B3</td><td>C3</td></tr></table>',
      ),
      '| A | B | C |\n| --- | --- | --- |\n| AB |  | C1 |\n|  |  | C2 |\n| A3 | B3 | C3 |\n',
    );
  });

  it('clears trailing rowspans when a following row has fewer cells', () => {
    assert.equal(
      htmlToText(
        '<table><tr><th>A</th><th>B</th><th>C</th></tr>'
        + '<tr><td>A1</td><td rowspan="2">B1</td><td rowspan="2">C1</td></tr>'
        + '<tr><td>A2</td></tr>'
        + '<tr><td>A3</td><td>B3</td><td>C3</td></tr></table>',
      ),
      '| A | B | C |\n| --- | --- | --- |\n| A1 | B1 | C1 |\n| A2 |  |  |\n| A3 | B3 | C3 |\n',
    );
  });

  it('clamps oversized rowspan values safely', () => {
    assert.equal(
      htmlToText(
        '<table><tr><td rowspan="1000000000">A</td><td>B1</td></tr><tr><td>B2</td></tr></table>',
      ),
      '| A | B1 |\n| --- | --- |\n|  | B2 |\n',
    );
  });

  it('pads a short row to the width of the widest one', () => {
    assert.equal(
      htmlToText('<table><tr><td>a</td></tr><tr><td>b</td><td>c</td></tr></table>'),
      '| a |  |\n| --- | --- |\n| b | c |\n',
    );
  });

  it('escapes a pipe inside a cell so it does not open a column', () => {
    assert.equal(
      htmlToText('<table><tr><td>a|b</td></tr></table>'),
      String.raw`| a\|b |` + '\n| --- |\n',
    );
  });

  it('flattens a multi-line cell onto its row', () => {
    assert.equal(
      htmlToText('<table><tr><td><p>one</p><p>two</p></td></tr></table>'),
      '| one two |\n| --- |\n',
    );
  });

  function outputCells(text: string): number {
    return text.split('\n').filter((line) => line.startsWith('|'))
      .reduce((total, line) => total + (line.match(/(?<!\\)\|/g)?.length ?? 1) - 1, 0);
  }

  it('budgets padded output cells, separator and notice rather than original cells', () => {
    const html = '<table><tr><td colspan="1000">wide</td></tr>'
      + '<tr><td>narrow</td></tr>'.repeat(9999) + '</table><p>after table</p>';
    const text = htmlToText(html);
    assert.ok(outputCells(text) <= 100000);
    assert.ok(text.length < 400000, `unexpected expansion to ${text.length} characters`);
    assert.ok(text.includes('[table truncated: safety limit reached]'));
    assert.ok(text.endsWith('after table\n'));
  });

  it('indicates colspan clamps even when there are no following cells', () => {
    for (const span of ['1001', '1000000000', '9'.repeat(400)]) {
      const text = htmlToText(`<table><tr><td colspan="${span}">wide</td></tr></table>`);
      assert.ok(text.includes('[table truncated: safety limit reached]'), span);
      assert.ok(outputCells(text) <= 3000);
    }
  });

  it('indicates trailing cells lost to column limits, but not an exact fit', () => {
    const row = '<td>cell</td>'.repeat(1000);
    const exact = htmlToText(`<table><tr>${row}</tr></table>`);
    assert.ok(!exact.includes('truncated'));
    const overflow = htmlToText(`<table><tr>${row}<td>lost tail</td></tr></table>`);
    assert.ok(overflow.includes('[table truncated: safety limit reached]'));
    assert.ok(!overflow.includes('lost tail'));
    const spanOverflow = htmlToText('<table><tr><td colspan="999">a</td><td colspan="2">b</td></tr></table>');
    assert.ok(spanOverflow.includes('[table truncated: safety limit reached]'));
  });

  it('indicates row-limit truncation without silently discarding the end of a table', () => {
    const text = htmlToText('<table>' + '<tr><td>kept</td></tr>'.repeat(10000)
      + '<tr><td>lost tail</td></tr></table><p>after</p>');
    assert.ok(text.includes('[table truncated: safety limit reached]'));
    assert.ok(!text.includes('lost tail'));
    assert.ok(text.endsWith('after\n'));
  });

  it('shares its output-cell budget across tables instead of resetting it for each one', () => {
    const table = '<table><tr><td colspan="1000">wide</td></tr>' + '<tr><td>x</td></tr>'.repeat(1000) + '</table>';
    const text = htmlToText(table.repeat(4) + '<p>after</p>');
    assert.ok(outputCells(text) <= 100000);
    assert.equal(text.match(/table truncated: safety limit reached/g)?.length, 4);
    assert.ok(text.endsWith('after\n'));
    assert.equal(htmlToText('<table><tr><td>fresh document</td></tr></table>'), '| fresh document |\n| --- |\n');
  });

  it('shares table budgets with nested tables while preserving ordinary nested cell text', () => {
    assert.equal(
      htmlToText('<table><tr><td>outer<table><tr><td>inner</td></tr></table></td></tr></table>'),
      String.raw`| outer \| inner \| \| --- \| |` + '\n| --- |\n',
    );
    const nested = '<table><tr><td colspan="1000">wide</td></tr>' + '<tr><td>x</td></tr>'.repeat(1000) + '</table>';
    const text = htmlToText(`<table><tr><td>${nested}</td><td>${nested}</td></tr></table>`);
    assert.ok(text.length < 800000);
    assert.ok(text.includes('table truncated: safety limit reached'));
  });

  it('bounds total output characters and reports the omitted document tail', () => {
    const text = htmlToText(`<p>${'a'.repeat(3 * 1024 * 1024)}</p><p>${'b'.repeat(2 * 1024 * 1024)}</p><p>lost tail</p>`);
    assert.ok(text.length <= 4 * 1024 * 1024);
    assert.ok(text.endsWith('[text truncated: safety limit reached]\n'));
    assert.ok(!text.includes('lost tail'));
  });

  it('bounds oversized table-cell text and reports truncation', () => {
    const text = htmlToText(`<table><tr><td>${'a'.repeat(5 * 1024 * 1024)}</td></tr></table>`);
    assert.ok(text.length <= 4 * 1024 * 1024);
    assert.ok(text.includes('text truncated: safety limit reached'));
  });

  it('ignores a thead or tbody wrapper around the rows', () => {
    assert.equal(
      htmlToText('<table><thead><tr><td>h</td></tr></thead><tbody><tr><td>b</td></tr></tbody></table>'),
      '| h |\n| --- |\n| b |\n',
    );
  });
});

describe('Diff text: what the document says stays text', () => {
  const bs = String.fromCharCode(0x5c);

  it('does not turn a paragraph into a heading, a quote or a list', () => {
    assert.equal(htmlToText('<p># of items</p>'), `${bs}# of items\n`);
    assert.equal(htmlToText('<p>&gt; quoted</p>'), `${bs}> quoted\n`);
    assert.equal(htmlToText('<p>- not a bullet</p>'), `${bs}- not a bullet\n`);
    assert.equal(htmlToText('<p>+ neither</p>'), `${bs}+ neither\n`);
    assert.equal(htmlToText('<p>1. Typed by hand</p>'), `1${bs}. Typed by hand\n`);
    assert.equal(htmlToText('<p>2) Also typed</p>'), `2${bs}) Also typed\n`);
  });

  it('does not let a line under a line break become a setext underline or a rule', () => {
    assert.equal(htmlToText('<p>Title<br />====</p>'), `Title\n${bs}====\n`);
    assert.equal(htmlToText('<p>Title<br />--</p>'), `Title\n${bs}--\n`);
    assert.equal(htmlToText('<p>- - -</p>'), `${bs}- - -\n`);
  });

  it('leaves a line that only looks like a block start alone', () => {
    assert.equal(htmlToText('<p>#hashtag</p>'), '#hashtag\n');
    assert.equal(htmlToText('<p>=== x</p>'), '=== x\n');
    assert.equal(htmlToText('<p>-1 degrees</p>'), '-1 degrees\n');
  });

  it('does not turn text into emphasis, code or a strikethrough', () => {
    assert.equal(htmlToText('<p>2*3*4 = 24</p>'), `2${bs}*3${bs}*4 = 24\n`);
    assert.equal(htmlToText('<p>run `make`</p>'), `run ${bs}\`make${bs}\`\n`);
    assert.equal(htmlToText('<p>~approx~</p>'), `${bs}~approx${bs}~\n`);
    assert.equal(htmlToText('<p>_underlined_</p>'), `${bs}_underlined${bs}_\n`);
  });

  it('leaves an underscore inside a word alone, so file names stay readable', () => {
    assert.equal(htmlToText('<p>see report_final_v2.docx</p>'), 'see report_final_v2.docx\n');
  });

  it('does not turn text into a tag, a link or an entity', () => {
    assert.equal(htmlToText('<p>List&lt;String&gt; type</p>'), `List${bs}<String> type\n`);
    assert.equal(htmlToText('<p>[draft](not-a-link)</p>'), `[draft${bs}](not-a-link)\n`);
    assert.equal(htmlToText('<p>&amp;copy; stays</p>'), `${bs}&copy; stays\n`);
    assert.equal(htmlToText('<p>[1]: a definition</p>'), `${bs}[1]: a definition\n`);
  });

  it('leaves characters that cannot be read as syntax where they stand', () => {
    assert.equal(htmlToText('<p>2 &lt; 3 and AT&amp;T, C:\\Users</p>'), '2 < 3 and AT&T, C:\\Users\n');
  });

  it('escapes a backslash only where it would escape something', () => {
    assert.equal(htmlToText(`<p>a${bs}*b</p>`), `a${bs}${bs}${bs}*b\n`);
  });

  it('keeps a closing hash in a heading', () => {
    assert.equal(htmlToText('<h2>Issue #</h2>'), `## Issue ${bs}#\n`);
    assert.equal(htmlToText('<h2>Using C#</h2>'), '## Using C#\n');
    assert.equal(htmlToText('<h1>###</h1>'), `# ${bs}###\n`);
    assert.equal(htmlToText('<h2>#</h2>'), `## ${bs}#\n`);
  });

  it('keeps brackets in a link\'s own text from ending it', () => {
    assert.equal(
      htmlToText('<p><a href="https://example.com">see [1]</a></p>'),
      `[see ${bs}[1${bs}]](https://example.com)\n`,
    );
  });

  it('writes a target with spaces or parentheses in angle brackets', () => {
    assert.equal(
      htmlToText('<p><a href="https://example.com/My Docs/a (1).pdf">file</a></p>'),
      '[file](<https://example.com/My Docs/a (1).pdf>)\n',
    );
    assert.equal(
      htmlToText('<p><a href="https://example.com/wiki/A">A</a></p>'),
      '[A](https://example.com/wiki/A)\n',
    );
  });

  it('writes code literally, in a fence longer than any backticks inside it', () => {
    assert.equal(htmlToText('<p><code>a*b</code></p>'), '`a*b`\n');
    assert.equal(htmlToText('<p><code>x `y` z</code></p>'), '``x `y` z``\n');
  });

  it('escapes brackets in an image\'s alternative text', () => {
    assert.equal(htmlToText('<p><img alt="Chart [Q1]" src="docx-image:00" /></p>'), `![Chart ${bs}[Q1${bs}]](docx-image:00)\n`);
  });
});

describe('Diff text: parsing', () => {
  it('decodes the entities mammoth escapes', () => {
    assert.equal(decodeEntities('a &amp; b &lt;c&gt; &quot;d&quot; &#39;e&#39;'), `a & b <c> "d" 'e'`);
    assert.equal(decodeEntities('&#x41;&#66;'), 'AB');
    assert.equal(decodeEntities('no entities here'), 'no entities here');
  });

  it('leaves an entity it does not know alone', () => {
    assert.equal(decodeEntities('&nosuchentity;'), '&nosuchentity;');
  });

  it('treats a non-breaking space as a space', () => {
    assert.equal(htmlToText('<p>a&nbsp;&nbsp;b</p>'), 'a b\n');
  });

  it('reads attribute values in either quoting style, or none', () => {
    const [element] = parseHtml('<img src="a" alt=\'b\' width=30 hidden>');
    assert.ok(element && element.type === 'element');
    assert.deepEqual(element.attributes, { src: 'a', alt: 'b', width: '30', hidden: '' });
  });

  it('survives an unclosed element', () => {
    assert.equal(htmlToText('<p>One<p>Two'), 'One\n\nTwo\n');
  });

  it('ignores a closing tag that was never opened', () => {
    assert.equal(htmlToText('</span><p>Text</p></div>'), 'Text\n');
  });

  it('skips comments and doctypes', () => {
    assert.equal(htmlToText('<!DOCTYPE html><!-- note --><p>Text</p>'), 'Text\n');
  });

  it('keeps a bare angle bracket as text', () => {
    assert.equal(htmlToText('<p>2 < 3</p>'), '2 < 3\n');
  });

  it('recurses into an element it does not know rather than dropping it', () => {
    assert.equal(htmlToText('<article><p>Text</p></article>'), 'Text\n');
  });
});

describe('Diff text: what a hostile document cannot write', () => {
  const bs = String.fromCharCode(0x5c);

  it('writes the text of a link whose target would run script or a command, without the target', () => {
    for (const href of [
      'javascript:alert(1)',
      'JavaScript:alert(1)',
      ' java&#10;script:alert(1)',
      'vbscript:msgbox(1)',
      'data:text/html;base64,PHNjcmlwdD4=',
      'data:image/png;base64,iVBORw0KGgo=',
      'file:///C:/Windows/System32/calc.exe',
      'command:workbench.action.terminal.new',
      'vscode://file/C:/secret.txt',
    ]) {
      assert.equal(htmlToText(`<p><a href="${href}">Click</a> here</p>`), 'Click here\n', href);
    }
    assert.equal(htmlToText('<p><a href="mailto:a@example.com">Mail</a></p>'), '[Mail](mailto:a@example.com)\n');
    assert.equal(htmlToText('<p><a href="docs/a.html">Relative</a></p>'), '[Relative](docs/a.html)\n');
  });

  it('judges a target by the scheme its character references spell', () => {
    // Each href is the attribute value after HTML decoding: `&amp;` leaves a
    // literal reference in it, which Markdown would decode in turn.
    for (const href of [
      '&amp;#106;avascript:alert(1)',
      '&amp;#x6A;avascript:alert(1)',
      '&amp;#X6a;AVASCRIPT:alert(1)',
      '&amp;#0000106;avascript:alert(1)',
      '&amp;#106avascript:alert(1)',
      'javascript&amp;#58;alert(1)',
      'javascript&amp;colon;alert(1)',
      'JAVASCRIPT&amp;Colon;alert(1)',
      'command&amp;#58;workbench.action.terminal.new',
      'command&amp;#x3a;workbench.action.terminal.new',
      'java&amp;Tab;script:alert(1)',
      'java&amp;NewLine;script:alert(1)',
      'java&amp;#9;script:alert(1)',
      'java&#9;script:alert(1)',
      ' &#1;&#31; JaVaScRiPt:alert(1)',
      '&amp;amp;#106;avascript:alert(1)',
      'vs&amp;#99;ode://file/C:/secret.txt',
    ]) {
      assert.equal(htmlToText(`<p><a href="${href}">Click</a> here</p>`), 'Click here\n', href);
      assert.equal(htmlToText(`<p><img alt="x" src="${href}" /></p>`), '![x]\n', href);
    }
  });

  it('writes an ampersand that could begin a reference in a target as one Markdown cannot decode', () => {
    assert.equal(
      htmlToText('<p><a href="https://example.com/?a=1&amp;amp;b=&amp;#106;">x</a></p>'),
      '[x](https://example.com/?a=1&amp;amp;b=&amp;#106;)\n',
    );
    assert.equal(
      htmlToText('<p><a href="https://example.com/?a=1&amp;b=2">x</a></p>'),
      '[x](https://example.com/?a=1&b=2)\n',
    );
    assert.equal(
      htmlToText('<p><img alt="x" src="docs/a&amp;#41;b.png" /></p>'),
      '![x](docs/a&amp;#41;b.png)\n',
    );
  });

  it('writes an image whose source would run script without the source', () => {
    assert.equal(htmlToText('<p><img alt="x" src="javascript:alert(1)" /></p>'), '![x]\n');
    assert.equal(htmlToText('<p><img alt="x" src="data:text/html,hi" /></p>'), '![x]\n');
    assert.equal(
      htmlToText('<p><img alt="x" src="data:image/png;base64,AA==" /></p>'),
      '![x](data:image/png;base64,AA==)\n',
    );
  });

  it('keeps a line break in a target or an alt text from ending the line', () => {
    assert.equal(
      htmlToText('<p><a href="https://example.com/a&#10;# Heading&#13;b">x</a></p>'),
      '[x](<https://example.com/a%0A# Heading%0Db>)\n',
    );
    assert.equal(
      htmlToText('<p><a href="https://example.com/a&#10;b">x</a></p>'),
      '[x](https://example.com/a%0Ab)\n',
    );
    assert.equal(
      htmlToText('<p><img alt="line one&#10;# line two" src="docx-image:00" /></p>'),
      '![line one # line two](docx-image:00)\n',
    );
  });

  it('escapes a backslash in a target written in angle brackets', () => {
    assert.equal(
      htmlToText(`<p><a href="https://example.com/a b${bs}">x</a></p>`),
      `[x](<https://example.com/a b${bs}${bs}>)\n`,
    );
  });

  it('keeps what is nested too deep to render as text of the deepest element kept', () => {
    const levels = 50_000;
    const html = '<div><b>'.repeat(levels) + 'bottom' + '</b></div>'.repeat(levels) + '<p>after</p>';

    const tree = parseHtml(html);
    let deepest = 0;
    let level: ReturnType<typeof parseHtml> = tree;
    while (level.length > 0) {
      const element = level.find((node) => node.type === 'element');
      if (!element || element.type !== 'element') {break;}
      deepest += 1;
      level = element.children;
    }

    assert.ok(deepest <= MAX_NESTING_DEPTH, `nested ${deepest} deep`);
    const text = htmlToText(html);
    assert.ok(text.includes('bottom'), text.slice(0, 200));
    assert.ok(text.trimEnd().endsWith('after'), text.slice(-200));
  });

  it('closes what was flattened along with the element that held it', () => {
    const tooDeep = '<div>'.repeat(MAX_NESTING_DEPTH) + '<p><b>bold</b></p>' + '</div>'.repeat(MAX_NESTING_DEPTH);

    assert.equal(htmlToText(`${tooDeep}<p><b>next</b></p>`), 'bold\n\n**next**\n');
  });

  it('reads only digits as a decimal reference, and never a lone surrogate', () => {
    assert.equal(decodeEntities('&#10a;'), '&#10a;');
    assert.equal(decodeEntities('&#xD800;&#55296;&#0;&#x110000;'), '&#xD800;&#55296;&#0;&#x110000;');
    assert.equal(decodeEntities('&#128512;&#x1F600;&#X41;'), '\u{1F600}\u{1F600}A');
  });

  it('decodes only the named entities it knows, never an inherited property', () => {
    assert.equal(decodeEntities('&constructor;&toString;&proto;&AMP;'), '&constructor;&toString;&proto;&');
  });
});

/** How many lines differ between two revisions, counting each side once. */
function differingLines(before: string, after: string): number {
  const left = before.split('\n');
  const right = after.split('\n');
  const shared = new Set(left);
  return right.filter((line) => line !== '' && !shared.has(line)).length;
}
