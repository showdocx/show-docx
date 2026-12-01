import { strict as assert } from 'node:assert';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { runInNewContext } from 'node:vm';
import { describe, it } from 'mocha';

/**
 * A link clicked in a rendered document reaches the host as an `openExternal`
 * message. The host decides whether to follow it: only web and mail links,
 * and none at all in a workspace the user has not trusted.
 */
describe('Opening a link from a document', () => {
  interface LinkOpener {
    openExternal(href: string): Promise<void>;
  }

  function loadProvider(trusted: boolean) {
    const opened: string[] = [];
    const warnings: string[] = [];
    const logged: string[] = [];
    const fakeVscode = {
      Uri: {
        parse: (value: string, strict?: boolean) => {
          const match = /^([a-zA-Z][a-zA-Z0-9+.-]*):/.exec(value);
          if (!match?.[1]) {
            if (strict) {
              throw new Error(`[UriError]: Scheme is missing: ${value}`);
            }
            return { scheme: 'file', toString: () => value };
          }
          return { scheme: match[1], toString: () => value };
        },
      },
      workspace: { isTrusted: trusted },
      env: {
        openExternal: async (uri: { toString(): string }) => {
          opened.push(uri.toString());
          return true;
        },
      },
      window: {
        showWarningMessage: async (message: string) => {
          warnings.push(message);
          return undefined;
        },
        showErrorMessage: async () => undefined,
      },
    };
    const dependencies: Record<string, unknown> = {
      'node:path': path,
      vscode: fakeVscode,
      './log': {
        getLog: () => ({
          info: () => undefined,
          warn: (message: string) => { logged.push(message); },
          error: () => undefined,
          show: () => undefined,
        }),
      },
    };
    const exports = { DocxEditorProvider: { prototype: {} } };
    runInNewContext(readFileSync(path.resolve('dist-test/src/docxEditorProvider.js'), 'utf8'), {
      exports,
      require: (name: string) => dependencies[name] ?? {},
      Uint8Array,
    });
    const provider = Object.create(exports.DocxEditorProvider.prototype) as LinkOpener;
    return { provider, opened, warnings, logged, fakeVscode };
  }

  it('opens web and mail links in a trusted workspace', async () => {
    const { provider, opened, warnings } = loadProvider(true);

    for (const href of ['https://example.com/spec', 'HTTP://example.com/', 'mailto:team@example.com']) {
      await provider.openExternal(href);
    }

    assert.deepEqual(opened, ['https://example.com/spec', 'HTTP://example.com/', 'mailto:team@example.com']);
    assert.deepEqual(warnings, []);
  });

  it('never opens a link whose scheme could run something or reach local files', async () => {
    const { provider, opened, logged } = loadProvider(true);

    for (const href of [
      'command:workbench.action.terminal.new',
      'vscode://file/c:/secret.txt',
      'file:///etc/passwd',
      'javascript:alert(1)',
      'data:text/html,<script>alert(1)</script>',
    ]) {
      await provider.openExternal(href);
    }

    assert.deepEqual(opened, []);
    assert.equal(logged.filter((message) => message.includes('unsupported scheme')).length, 5);
  });

  it('opens no link at all in a restricted workspace, and says why', async () => {
    const { provider, opened, warnings, fakeVscode } = loadProvider(false);

    await provider.openExternal('https://example.com/spec');
    await provider.openExternal('mailto:team@example.com');

    assert.deepEqual(opened, []);
    assert.equal(warnings.length, 2);
    assert.ok(warnings.every((message) => message.includes('restricted workspace')));

    // Trusting the workspace is what lets the same link through.
    fakeVscode.workspace.isTrusted = true;
    await provider.openExternal('https://example.com/spec');
    assert.deepEqual(opened, ['https://example.com/spec']);
  });

  it('ignores a malformed link with a warning rather than failing', async () => {
    const { provider, opened, warnings } = loadProvider(true);

    await provider.openExternal('not a link');

    assert.deepEqual(opened, []);
    assert.ok(warnings.some((message) => message.includes('malformed link')));
  });
});
