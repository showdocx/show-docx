import { strict as assert } from 'node:assert';
import * as path from 'node:path';
import * as vscode from 'vscode';
import { after, before, describe, it } from 'mocha';
import type { ShowDocxTestApi } from '../../src/extension';

/**
 * The clipboard commands end to end: host to webview and back, then into the
 * real clipboard. The conversion itself is covered by unit tests; what this
 * proves is that pressing the command puts the document where the user can
 * paste it.
 */
describe('Copying a document to the clipboard', () => {
  let fixtures: string;
  let api: ShowDocxTestApi;
  let originalClipboard = '';

  before(async function () {
    this.timeout(60_000);
    const extension = vscode.extensions.getExtension<ShowDocxTestApi>('showdocx.show-docx');
    assert.ok(extension, 'Expected the ShowDocx extension to be installed.');
    const activated = await extension.activate();
    assert.ok(activated, 'Expected the test API in test mode.');
    api = activated;
    fixtures = path.join(extension.extensionPath, 'test', 'fixtures');

    // These tests write to the real clipboard, so put back what was there.
    originalClipboard = await vscode.env.clipboard.readText();
  });

  after(async () => {
    await vscode.env.clipboard.writeText(originalClipboard);
    await vscode.commands.executeCommand('workbench.action.closeAllEditors');
  });

  it('copies the document as Markdown', async function () {
    this.timeout(60_000);

    const text = await copyWith('showDocx.copyAsMarkdown', 'simple.docx');

    assert.ok(text.includes('ShowDocx Sample'), text.slice(0, 200));
    assert.ok(text.includes('- Visual page rendering'), 'a list should survive');
    assert.ok(text.includes('**bold**'), 'emphasis should survive');
  });

  it('copies a table as rows rather than loose paragraphs', async function () {
    this.timeout(60_000);

    const text = await copyWith('showDocx.copyAsMarkdown', 'with-tables.docx');

    assert.ok(
      text.includes('| Page layout | Preserved | Simplified |'),
      text.slice(0, 300),
    );
  });

  it('copies plain text with no markup at all', async function () {
    this.timeout(60_000);

    const text = await copyWith('showDocx.copyAsText', 'simple.docx');

    assert.ok(text.includes('ShowDocx Sample'));
    assert.ok(!text.includes('**'), 'plain text must carry no emphasis markers');
    assert.ok(!text.includes('# '), 'plain text must carry no heading markers');
  });

  async function copyWith(command: string, fixture: string): Promise<string> {
    await vscode.commands.executeCommand('workbench.action.closeAllEditors');
    await vscode.env.clipboard.writeText('');

    const uri = vscode.Uri.file(path.join(fixtures, fixture));
    const rendered = api.whenRendered(uri);
    await vscode.commands.executeCommand('vscode.openWith', uri, 'showDocx.docxViewer');
    assert.ok(await withTimeout(rendered, 45_000) >= 1, 'expected the viewer to render the document');

    await vscode.commands.executeCommand(command);
    const copied = await waitForClipboard(10_000);
    assert.notEqual(copied, '', `${command} put nothing on the clipboard`);
    return copied;
  }
});

function withTimeout<T>(promise: Promise<T>, milliseconds: number): Promise<T> {
  return Promise.race([
    promise,
    new Promise<T>((_resolve, reject) => {
      setTimeout(() => reject(new Error('The viewer never reported a render.')), milliseconds);
    }),
  ]);
}

async function waitForClipboard(timeoutMs: number): Promise<string> {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    const text = await vscode.env.clipboard.readText();
    if (text !== '') {
      return text;
    }
    await new Promise((resolve) => setTimeout(resolve, 50));
  }
  return '';
}
