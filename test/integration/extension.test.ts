import { strict as assert } from 'node:assert';
import * as vscode from 'vscode';
import { describe, it } from 'mocha';

describe('ShowDocx extension', () => {
  it('activates and registers every command its manifest declares', async () => {
    const extension = vscode.extensions.getExtension('showdocx.show-docx');
    assert.ok(extension, 'Expected the ShowDocx extension to be installed.');
    await extension.activate();

    const manifest = extension.packageJSON as { contributes?: { commands?: Array<{ command: string }> } };
    const declared = (manifest.contributes?.commands ?? []).map((entry) => entry.command);
    assert.ok(declared.length > 0, 'Expected the manifest to declare commands.');
    assert.equal(new Set(declared).size, declared.length, 'Expected no command to be declared twice.');

    const registered = new Set(await vscode.commands.getCommands(true));
    const missing = declared.filter((command) => !registered.has(command));
    assert.deepEqual(missing, [], `Expected every manifest command to be registered; missing: ${missing.join(', ')}`);
  });

  it('avoids unconditional startup activation in its manifest', () => {
    const extension = vscode.extensions.getExtension('showdocx.show-docx');
    assert.ok(extension, 'Expected the ShowDocx extension to be installed.');

    const manifest = extension.packageJSON as { activationEvents?: readonly string[] };
    const events = manifest.activationEvents ?? [];
    assert.ok(!events.includes('onStartupFinished'), 'ShowDocx must not activate on every VS Code startup.');
    assert.ok(!events.includes('*'), 'ShowDocx must not use wildcard activation.');
    assert.ok(events.includes('workspaceContains:**/*.{docx,docm,dotx,dotm}'));
    assert.ok(events.includes('onLanguageModelTool:showdocx_readDocx'));
  });
});
