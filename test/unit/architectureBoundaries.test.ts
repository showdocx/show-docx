import { strict as assert } from 'node:assert';
import { readFileSync, readdirSync } from 'node:fs';
import * as path from 'node:path';
import { describe, it } from 'mocha';
import type * as vscode from 'vscode';
import { parseWebviewMessage } from '../../shared/protocol';
import type { HostToWebviewMessage } from '../../shared/protocol';
import {
  copyStatusMessage,
  resolveExportTarget,
} from '../../src/editor/documentExporter';
import {
  ownBuffer,
  sendDocumentTransfer,
} from '../../src/editor/documentTransfer';
import type { DocumentTransferHost, TransferEntry } from '../../src/editor/documentTransfer';
import {
  hasReferencedHiddenStyles,
  hasTouchedHiddenStyles,
  readHiddenStyleInfo,
  removeHiddenRuns,
} from '../../src/text/hiddenText';
import { decodeEntities } from '../../src/text/xmlEntities';
import { DEFAULT_CHUNK_SIZE } from '../../src/utils/chunks';

const ROOT = path.join(__dirname, '..', '..', '..');

function listTypeScriptFiles(dir: string): string[] {
  const results: string[] = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const fullPath = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      results.push(...listTypeScriptFiles(fullPath));
    } else if (entry.name.endsWith('.ts')) {
      results.push(fullPath);
    }
  }
  return results;
}

function collectImportSpecifiers(source: string): string[] {
  const specifiers: string[] = [];
  const pattern = /\b(?:import|export)\s+(?:type\s+)?(?:[\s\S]*?\s+from\s+)?['"]([^'"]+)['"]/g;
  for (const match of source.matchAll(pattern)) {
    if (match[1]) {
      specifiers.push(match[1]);
    }
  }
  return specifiers;
}

describe('Architecture module boundaries (O45)', () => {
  it('forbids extension host files under src/ from importing webview-src/', () => {
    const violations: string[] = [];
    for (const filePath of listTypeScriptFiles(path.join(ROOT, 'src'))) {
      const content = readFileSync(filePath, 'utf8');
      for (const specifier of collectImportSpecifiers(content)) {
        if (specifier.includes('webview-src')) {
          violations.push(`${path.relative(ROOT, filePath)} -> ${specifier}`);
        }
      }
    }
    assert.deepEqual(violations, [], `Host modules must not import webview-src/: ${violations.join(', ')}`);
  });

  it('keeps shared/ free of vscode, src/, and webview-src/ imports', () => {
    const violations: string[] = [];
    for (const filePath of listTypeScriptFiles(path.join(ROOT, 'shared'))) {
      const content = readFileSync(filePath, 'utf8');
      for (const specifier of collectImportSpecifiers(content)) {
        if (
          specifier === 'vscode'
          || specifier.startsWith('node:')
          || specifier.includes('webview-src')
          || specifier.includes('/src/')
          || specifier.endsWith('/src')
        ) {
          violations.push(`${path.relative(ROOT, filePath)} -> ${specifier}`);
        }
      }
    }
    assert.deepEqual(violations, [], `Shared modules must stay pure: ${violations.join(', ')}`);
  });

  it('keeps XML text readers free of htmlToText imports for decodeEntities', () => {
    for (const rel of ['src/text/documentFacts.ts', 'src/text/documentStructure.ts', 'src/text/searchText.ts']) {
      const specifiers = collectImportSpecifiers(readFileSync(path.join(ROOT, rel), 'utf8'));
      assert.ok(
        !specifiers.includes('./htmlToText'),
        `${rel} should import decodeEntities from ./xmlEntities rather than ./htmlToText`,
      );
    }
    assert.equal(decodeEntities('a &amp; b &#65; &#x42; &nbsp; &constructor;'), 'a & b A B   &constructor;');
  });
});

describe('Typed host-webview protocol parser (O45)', () => {
  it('accepts valid WebviewToHostMessage payloads and narrows fields', () => {
    assert.deepEqual(parseWebviewMessage({ type: 'ready' }), { type: 'ready' });
    assert.deepEqual(parseWebviewMessage({ type: 'exportHtml', html: '<p>ok</p>' }), {
      type: 'exportHtml',
      html: '<p>ok</p>',
    });
    assert.deepEqual(parseWebviewMessage({ type: 'documentStats', pages: 3, transferId: 7 }), {
      type: 'documentStats',
      pages: 3,
      transferId: 7,
    });
    assert.deepEqual(parseWebviewMessage({ type: 'copySelection', text: 'abc', kind: 'table-tsv' }), {
      type: 'copySelection',
      text: 'abc',
      kind: 'table-tsv',
    });
    // Unknown copy kind is dropped safely while keeping the copySelection text intact.
    assert.deepEqual(parseWebviewMessage({ type: 'copySelection', text: 'abc', kind: 'unknown-kind' }), {
      type: 'copySelection',
      text: 'abc',
    });
  });

  it('rejects malformed or unknown webview messages', () => {
    assert.equal(parseWebviewMessage(null), undefined);
    assert.equal(parseWebviewMessage('ready'), undefined);
    assert.equal(parseWebviewMessage({}), undefined);
    assert.equal(parseWebviewMessage({ type: 'unknownCommand' }), undefined);
    assert.equal(parseWebviewMessage({ type: 'exportHtml', html: 42 }), undefined);
    assert.equal(parseWebviewMessage({ type: 'exportPdf' }), undefined);
    assert.equal(parseWebviewMessage({ type: 'documentStats', pages: '3' }), undefined);
    assert.equal(parseWebviewMessage({ type: 'openExternal', href: 123 }), undefined);
  });
});

describe('Extracted documentTransfer and documentExporter modules (O45)', () => {
  it('unwraps Node Buffers and slices sub-views into standalone Uint8Arrays via ownBuffer', () => {
    const full = new Uint8Array([10, 20, 30, 40]);
    assert.equal(ownBuffer(full), full);

    const sub = full.subarray(1, 3);
    const copied = ownBuffer(sub);
    assert.notEqual(copied.buffer, full.buffer);
    assert.deepEqual([...copied], [20, 30]);

    const nodeBuf = Buffer.from([5, 6, 7]);
    const wrapped = ownBuffer(nodeBuf);
    assert.equal(wrapped.constructor, Uint8Array);
    assert.deepEqual([...wrapped], [5, 6, 7]);
  });

  it('streams multi-chunk documents in order and aborts with hostError when a chunk fails', async () => {
    const payload = new Uint8Array(DEFAULT_CHUNK_SIZE * 2 + 128);
    payload.fill(7);
    const posted: HostToWebviewMessage[] = [];
    const logged: string[] = [];
    let failOnChunk = -1;
    let seq = 0;

    const entry: TransferEntry = {
      document: {
        uri: { path: '/workspace/large.docx', toString: () => 'file:///workspace/large.docx' },
        data: payload,
      },
      lifecycle: 'loading',
      disposed: false,
      transferId: 0,
    };

    const host: DocumentTransferHost<TransferEntry> = {
      nextTransferId: () => ++seq,
      isTransferAlive: (candidate, id) => !candidate.disposed && candidate.transferId === id,
      isWebviewVisibleOrRetained: () => true,
      getReloadedPackage: () => undefined,
      loadPackage: async () => ({} as never),
      prepareBytes: async (bytes) => bytes,
      getSettings: () => ({
        defaultMode: 'visual',
        defaultZoom: 100,
        defaultPageTheme: 'paper',
        maxFileSizeMb: 100,
        autoReload: true,
      }),
      getSavedState: () => undefined,
      startReadingFacts: () => undefined,
      postToPanel: async (_entry, message) => {
        if (message.type === 'documentChunk' && message.index === failOnChunk) {
          return false;
        }
        posted.push(message);
        return true;
      },
      notifyError: () => undefined,
      toUserMessage: (error) => String(error),
      logError: (message) => { logged.push(message); },
    };

    const id = await sendDocumentTransfer(entry, false, host);
    assert.equal(id, 1);
    assert.deepEqual(
      posted.map((m) => m.type),
      ['documentStart', 'documentChunk', 'documentChunk', 'documentChunk', 'documentEnd'],
    );

    posted.length = 0;
    failOnChunk = 1;
    const failedId = await sendDocumentTransfer(entry, true, host);
    assert.equal(failedId, undefined);
    assert.equal(entry.transferId, 0);
    assert.deepEqual(
      posted.map((m) => m.type),
      ['documentStart', 'documentChunk', 'hostError'],
    );
    assert.equal(logged.length, 1);
  });

  it('resolves export target and formats copy status messages directly from documentExporter', async () => {
    const warnings: string[] = [];
    const fakeUri = (filePath: string): vscode.Uri => ({
      scheme: 'file',
      path: filePath,
      fsPath: filePath,
      with: (change: { path?: string }) => fakeUri(change.path ?? filePath),
      toString: () => `file://${filePath}`,
    } as unknown as vscode.Uri);

    const target = await resolveExportTarget(
      fakeUri('/workspace/report.docx'),
      { extension: '.html', filters: { HTML: ['html'] }, title: 'Export' },
      {
        getExportLocation: () => 'alongside',
        exists: async () => false,
        showSaveDialog: async () => undefined,
        showWarningMessage: async (msg) => { warnings.push(msg); return undefined; },
        isUriContained: async () => true,
        logWarn: () => undefined,
      },
    );
    assert.equal(target?.path, '/workspace/report.html');
    assert.deepEqual(warnings, []);
    assert.equal(copyStatusMessage('table-markdown'), 'ShowDocx copied the table as Markdown.');
    assert.equal(copyStatusMessage(undefined), 'ShowDocx copied the selection.');
  });
});

describe('Extracted hiddenText style-chain engine (O45)', () => {
  it('resolves cyclic basedOn chains deterministically and strips hidden runs', () => {
    const stylesXml = `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:style w:type="paragraph" w:styleId="A"><w:basedOn w:val="B"/><w:rPr><w:vanish/></w:rPr></w:style>
      <w:style w:type="paragraph" w:styleId="B"><w:basedOn w:val="A"/></w:style>
      <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="A"/><w:rPr><w:vanish/></w:rPr></w:style>
    </w:styles>`;
    const info = readHiddenStyleInfo(stylesXml);
    assert.equal(hasTouchedHiddenStyles(info), true);
    assert.equal(info.byId.get('A'), true);
    assert.equal(info.byId.get('B'), true);
    // Child toggles vanish on top of hidden cycle -> visible (false).
    assert.equal(info.byId.get('Child'), false);

    const docXml = `<w:body xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:p><w:pPr><w:pStyle w:val="B"/></w:pPr><w:r><w:t>secret</w:t></w:r></w:p>
      <w:p><w:pPr><w:pStyle w:val="Child"/></w:pPr><w:r><w:t>shown</w:t></w:r></w:p>
    </w:body>`;
    assert.equal(hasReferencedHiddenStyles([docXml], info), true);
    const cleaned = removeHiddenRuns(docXml, info);
    assert.ok(!cleaned.includes('secret'));
    assert.ok(cleaned.includes('shown'));
  });
});
