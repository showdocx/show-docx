import { strict as assert } from 'node:assert';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { runInNewContext } from 'node:vm';
import { describe, it } from 'mocha';
import * as documentExporter from '../../src/editor/documentExporter';
import {
  AUTO_PRINT_SCRIPT,
  addAutoPrintScript,
  createExportDocument,
  createPrintDocument,
  escapeHtml,
  escapeStyleText,
} from '../../shared/exportDocument';

describe('Document export formatting', () => {
  it('escapes special HTML characters in document titles', () => {
    assert.equal(
      escapeHtml('Sample <Document> & "Test" \'File\''),
      'Sample \x26lt;Document\x26gt; \x26amp; \x26quot;Test\x26quot; \x26#039;File\x26#039;',
    );
  });

  it('generates a clean standalone HTML wrapper', () => {
    const html = createExportDocument('report.docx', '<h1>Report</h1><p>Content</p>');
    assert.ok(html.includes('<!DOCTYPE html>'));
    assert.ok(html.includes('<title>report</title>'));
    assert.ok(html.includes('<h1>Report</h1>'));
  });

  it('escapes the file name in the exported title', () => {
    const html = createExportDocument('<script>alert(1)</script>.docx', '');
    assert.ok(!html.includes('<script>'));
    assert.ok(html.includes('\x26lt;script\x26gt;alert(1)\x26lt;/script\x26gt;'));
  });

  it('includes the Content-Security-Policy meta header in createExportDocument', () => {
    const html = createExportDocument('report.docx', '');
    assert.ok(html.includes('<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src data:; font-src data:; style-src \'unsafe-inline\'; script-src \'none\'; form-action \'none\'; base-uri \'none\'; object-src \'none\';">'));
  });
});

describe('Printable document formatting', () => {
  const styles = 'section.showdocx-visual { width: 595pt; }';
  const body = '<div class="showdocx-visual-wrapper">'
    + '<section class="showdocx-visual"><p>Page one</p></section>'
    + '<section class="showdocx-visual"><p>Page two</p></section>'
    + '</div>';

  it('carries the rendered pages and their generated CSS into the document', () => {
    const html = createPrintDocument('report.docx', styles, body);
    assert.ok(html.includes('<!DOCTYPE html>'));
    assert.ok(html.includes('<title>report</title>'));
    assert.ok(html.includes(styles));
    assert.ok(html.includes('<p>Page one</p>'));
    assert.ok(html.includes('<p>Page two</p>'));
  });

  it('breaks a page after every rendered section but the last', () => {
    const html = createPrintDocument('report.docx', styles, body);
    assert.ok(html.includes('@page { size: auto; margin: 0; }'));
    assert.match(
      html,
      /section.showdocx-visual {[^}]*page-break-after: always;/s,
    );
    assert.match(
      html,
      /section.showdocx-visual:last-child {[^}]*page-break-after: auto;/s,
    );
  });

  it('drops the on-screen page decoration so the print has no margins of its own', () => {
    const html = createPrintDocument('report.docx', styles, body);
    assert.ok(html.includes('box-shadow: none !important;'));
    assert.ok(html.includes('margin: 0 !important;'));
  });

  it('escapes the file name in the printable title', () => {
    const html = createPrintDocument('<script>alert(1)</script>.docx', '', '');
    assert.ok(!html.includes('<script>alert(1)'));
    assert.ok(html.includes('\x26lt;script\x26gt;alert(1)\x26lt;/script\x26gt;'));
  });

  it('keeps a document style name from closing the style element', () => {
    // A Word style name is free text and reaches the stylesheet as a selector.
    const hostile = '.showdocx-visual_</style><img src=x onerror=alert(1)> { color: red; }';
    const html = createPrintDocument('report.docx', hostile, body);
    assert.ok(!html.includes('</style><img'));
    assert.ok(html.includes('<\\/style>'));
  });

  it('includes the Content-Security-Policy meta header in createPrintDocument', () => {
    const html = createPrintDocument('report.docx', '', '');
    assert.ok(html.includes('<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src data:; font-src data:; style-src \'unsafe-inline\'; script-src \'none\'; form-action \'none\'; base-uri \'none\'; object-src \'none\';">'));
  });
});

describe('Style text escaping', () => {
  it('neutralizes a closing style tag in any casing', () => {
    assert.equal(escapeStyleText('a { } </STYLE> b { }'), 'a { } <\\/STYLE> b { }');
    assert.equal(escapeStyleText('a { } </style > b'), 'a { } <\\/style > b');
  });

  it('leaves ordinary CSS untouched', () => {
    const css = '.wrapper > section.page { margin: 0; content: "<a>"; }';
    assert.equal(escapeStyleText(css), css);
  });
});

function sha256Base64(text: string): string {
  return createHash('sha256').update(text, 'utf8').digest('base64');
}

function assertValidAutoPrintDocument(html: string): void {
  const cspMatch = html.match(
    /<meta http-equiv="Content-Security-Policy" content="([^"]+)">/,
  );
  assert.ok(cspMatch?.[1], 'expected a Content-Security-Policy meta header');
  const csp = cspMatch[1];

  const scripts = [...html.matchAll(/<script\b[^>]*>([\s\S]*?)<\/script>/gi)];
  assert.equal(scripts.length, 1, 'expected exactly one print script element');
  const scriptBody = scripts[0]?.[1] ?? '';
  assert.equal(scriptBody, AUTO_PRINT_SCRIPT);

  const expectedHash = sha256Base64(scriptBody);
  const scriptSrcMatch = csp.match(/(?:^|;\s*)script-src\s+([^;]+)/);
  assert.ok(scriptSrcMatch?.[1], 'expected a script-src directive');
  assert.equal(scriptSrcMatch[1], `'sha256-${expectedHash}'`);
  assert.ok(!scriptSrcMatch[1].includes('unsafe-inline'));
  assert.ok(!scriptSrcMatch[1].includes('unsafe-hashes'));

  assert.ok(csp.includes("default-src 'none'"));
  assert.ok(csp.includes("form-action 'none'"));
  assert.ok(csp.includes("base-uri 'none'"));
  assert.ok(csp.includes("object-src 'none'"));

  const expectedTail = `\n<script>${AUTO_PRINT_SCRIPT}</script>\n</body>\n</html>`;
  assert.ok(
    html.endsWith(expectedTail),
    'print script must be placed strictly before the template closing </body></html>',
  );
}

describe('Auto-print PDF export hardening', () => {
  const expectedDigest = sha256Base64(AUTO_PRINT_SCRIPT);

  it('adds the auto-print script with a matching SHA-256 CSP hash', () => {
    const visual = createPrintDocument('report.docx', 'body { color: #000; }', '<p>Hello</p>');
    const fallback = createExportDocument('report.docx', '<p>Fallback</p>');

    for (const source of [visual, fallback]) {
      const printable = addAutoPrintScript(source, expectedDigest);
      assertValidAutoPrintDocument(printable);
    }
  });

  it('does not inject into an earlier </body> inside document attributes or body content', () => {
    const hostileAttribute =
      '<span title="</body><meta http-equiv=refresh content=0;url=https://evil.example>">Text</span>';
    const decoyTail = '<p data-raw="</body>\n</html>">Keep intact</p>';
    const body = `${hostileAttribute}\n${decoyTail}`;
    const printable = addAutoPrintScript(
      createPrintDocument('report.docx', '', body),
      expectedDigest,
    );

    assertValidAutoPrintDocument(printable);
    assert.ok(
      printable.includes(hostileAttribute),
      'attribute containing </body> must remain intact and unsplit',
    );
    assert.ok(
      printable.includes(decoyTail),
      'body containing </body>\\n</html> must remain intact',
    );
  });

  it('updates only the head CSP when the body mentions script-src none', () => {
    const body = "<p>Example policy: script-src 'none';</p>";
    const printable = addAutoPrintScript(
      createExportDocument('report.docx', body),
      expectedDigest,
    );

    assertValidAutoPrintDocument(printable);
    assert.ok(printable.includes(body));
  });

  it('fails closed on unrecognized HTML and rejects malformed digests', () => {
    const unknown = '<html><body><p>No strict CSP head</p></body></html>';
    assert.equal(addAutoPrintScript(unknown, expectedDigest), unknown);

    const truncated = createPrintDocument('report.docx', '', '<p>Hi</p>').replace(
      '\n</body>\n</html>',
      '',
    );
    assert.equal(addAutoPrintScript(truncated, expectedDigest), truncated);

    assert.throws(
      () => addAutoPrintScript(createExportDocument('a.docx', ''), "bad' 'unsafe-inline"),
      RangeError,
    );
  });

  it('exercises DocxEditorProvider.exportPdf with CSP hash and safe tail insertion', async () => {
    interface PdfExporter {
      exportPdf(sourceUri: { path: string }, html: string): Promise<void>;
    }

    const exports = { DocxEditorProvider: { prototype: {} } };
    const written: string[] = [];
    const opened: unknown[] = [];
    const dependencies: Record<string, unknown> = {
      'node:path': path,
      vscode: {
        env: { openExternal: async (target: unknown) => { opened.push(target); return true; } },
        window: { showInformationMessage: async () => undefined },
      },
      './editor/documentExporter': documentExporter,
    };
    runInNewContext(readFileSync(path.resolve('dist-test/src/docxEditorProvider.js'), 'utf8'), {
      exports,
      require: (name: string) => dependencies[name] ?? {},
      Uint8Array,
    });

    const provider = Object.assign(
      Object.create(exports.DocxEditorProvider.prototype) as PdfExporter,
      {
        writeExport: async (_uri: unknown, contents: string) => {
          written.push(contents);
          return { path: '/report.html' };
        },
      },
    );

    const hostileBody =
      '<p title="</body><meta http-equiv=refresh content=0;url=https://evil.example>">Safe</p>';
    await provider.exportPdf(
      { path: '/report.docx' },
      createPrintDocument('report.docx', '', hostileBody),
    );
    await provider.exportPdf(
      { path: '/report.docx' },
      createExportDocument('report.docx', hostileBody),
    );

    assert.equal(written.length, 2);
    assert.equal(opened.length, 2);
    for (const html of written) {
      assertValidAutoPrintDocument(html);
      assert.ok(html.includes(hostileBody));
    }
  });
});
