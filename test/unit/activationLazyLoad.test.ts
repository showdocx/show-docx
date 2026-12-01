import { strict as assert } from 'node:assert';
import { execFileSync } from 'node:child_process';
import { existsSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import * as path from 'node:path';
import { runInThisContext } from 'node:vm';
import { describe, it } from 'mocha';
import { build as esbuild } from 'esbuild';
import { DOCUMENT_EXTENSIONS, FILENAME_PATTERN } from '../../shared/documentExtensions';

const COMPILED_ROOT = path.join(__dirname, '..', '..');
const DEFAULT_ROOT = path.join(__dirname, '..', '..', '..');
const ROOT = existsSync(path.join(DEFAULT_ROOT, 'src', 'text', 'docxText.ts')) ? DEFAULT_ROOT : process.cwd();
const FIXTURES = path.join(ROOT, 'test', 'fixtures');

function runNodeScript(script: string, env: Record<string, string> = {}): string {
  return execFileSync(process.execPath, ['-e', script], {
    cwd: ROOT,
    env: { ...process.env, ...env },
    encoding: 'utf8',
  });
}

describe('Extension activation and lazy loading', () => {
  it('declares targeted activation events without onStartupFinished', () => {
    const manifest = JSON.parse(readFileSync(path.join(ROOT, 'package.json'), 'utf8')) as {
      activationEvents?: readonly string[];
      contributes?: {
        customEditors?: ReadonlyArray<{ viewType: string }>;
        commands?: ReadonlyArray<{ command: string }>;
        chatParticipants?: ReadonlyArray<{ id: string }>;
        languageModelTools?: ReadonlyArray<{ name: string }>;
      };
    };

    const events = manifest.activationEvents ?? [];
    assert.ok(!events.includes('onStartupFinished'), 'onStartupFinished would activate ShowDocx in non-Word workspaces');
    assert.ok(!events.includes('*'), 'wildcard activation must not be used');

    const workspaceEvents = events.filter((event) => event.startsWith('workspaceContains:'));
    assert.deepEqual(workspaceEvents, [`workspaceContains:**/${FILENAME_PATTERN}`]);
    for (const extension of DOCUMENT_EXTENSIONS) {
      assert.ok(workspaceEvents[0]?.includes(extension.slice(1)), `missing ${extension} in workspaceContains`);
    }

    assert.ok(
      events.includes('onFileSystem:showdocx-diff'),
      'onFileSystem:showdocx-diff is required so restored diff tabs activate ShowDocx in non-Word workspaces',
    );
    assert.ok(events.includes('onLanguageModelTool:showdocx_readDocx'));
    assert.ok((manifest.contributes?.customEditors?.length ?? 0) > 0);
    assert.ok((manifest.contributes?.commands?.length ?? 0) > 0);
    assert.ok((manifest.contributes?.chatParticipants?.length ?? 0) > 0);
    assert.ok((manifest.contributes?.languageModelTools?.length ?? 0) > 0);
  });

  it('does not load mammoth when docxText is imported or when makeVisibleDocxBytes runs, and loads it on first conversion', () => {
    const script = `
      const assert = require('node:assert/strict');
      const fs = require('node:fs');
      const path = require('node:path');
      const mammothSegment = path.sep + 'node_modules' + path.sep + 'mammoth' + path.sep;
      const isMammothLoaded = () => Object.keys(require.cache).some((id) => id.includes(mammothSegment));

      const docxText = require(process.env.DOCX_TEXT_MODULE);
      assert.equal(isMammothLoaded(), false, 'mammoth must not be required on module load');

      (async () => {
        const loader = require(process.env.DOCX_LOADER_MODULE);
        const bytes = new Uint8Array(fs.readFileSync(process.env.SIMPLE_DOCX));
        const pkg = await loader.loadDocxPackage(bytes);
        await docxText.makeVisibleDocxBytes(bytes, pkg);
        assert.equal(isMammothLoaded(), false, 'makeVisibleDocxBytes must not require mammoth');

        const result = await docxText.convertDocxToText(pkg);
        assert.ok(result.text.includes('ShowDocx Sample'));
        assert.equal(isMammothLoaded(), true, 'convertDocxToText should load mammoth on first use');

        const plain = await docxText.convertDocxToPlainText(pkg);
        assert.ok(plain.text.includes('ShowDocx Sample'));
      })().catch((error) => {
        console.error(error);
        process.exit(1);
      });
    `;

    runNodeScript(script, {
      DOCX_TEXT_MODULE: path.join(COMPILED_ROOT, 'src', 'text', 'docxText.js'),
      DOCX_LOADER_MODULE: path.join(COMPILED_ROOT, 'src', 'docxLoader.js'),
      SIMPLE_DOCX: path.join(FIXTURES, 'simple.docx'),
    });
  });

  it('activates without requiring mammoth and creates the workspace watcher only when mirror or search needs it', () => {
    const script = `
      const assert = require('node:assert/strict');
      const Module = require('node:module');
      const path = require('node:path');

      const mammothSegment = path.sep + 'node_modules' + path.sep + 'mammoth' + path.sep;
      const isMammothLoaded = () => Object.keys(require.cache).some((id) => id.includes(mammothSegment));

      const makeEmitter = () => {
        const listeners = new Set();
        return {
          event: (listener) => {
            listeners.add(listener);
            return { dispose: () => listeners.delete(listener) };
          },
          fire: (value) => {
            for (const listener of [...listeners]) { listener(value); }
          },
        };
      };

      const configEmitter = makeEmitter();
      const folderEmitter = makeEmitter();
      const trustEmitter = makeEmitter();
      const commands = new Map();
      const registeredSchemes = [];
      const watchers = [];
      let isTrusted = true;
      let globalMirrorMode = 'off';
      let folderMirrorModes = new Map();
      let workspaceFolders = [];

      const createUri = (filePath) => ({
        scheme: 'file',
        path: filePath,
        fsPath: filePath,
        toString: () => 'file://' + filePath,
      });

      const vscodeStub = {
        ExtensionMode: { Production: 1, Development: 2, Test: 3 },
        StatusBarAlignment: { Left: 1, Right: 2 },
        EventEmitter: class {
          constructor() {
            const inner = makeEmitter();
            this.event = inner.event;
            this.fire = inner.fire;
          }
          dispose() {}
        },
        Uri: {
          file: createUri,
          joinPath: (base, ...parts) => createUri(path.posix.join(base.path, ...parts)),
        },
        window: {
          activeTextEditor: undefined,
          createOutputChannel: () => ({
            info: () => {},
            warn: () => {},
            error: () => {},
            debug: () => {},
            trace: () => {},
            appendLine: () => {},
            show: () => {},
            dispose: () => {},
          }),
          registerCustomEditorProvider: () => ({ dispose: () => {} }),
          createStatusBarItem: () => ({
            show: () => {},
            hide: () => {},
            dispose: () => {},
          }),
          createQuickPick: () => ({
            onDidChangeValue: () => ({ dispose: () => {} }),
            onDidAccept: () => ({ dispose: () => {} }),
            onDidHide: () => ({ dispose: () => {} }),
            show: () => {},
            hide: () => {},
            dispose: () => {},
          }),
        },
        commands: {
          registerCommand: (id, handler) => {
            commands.set(id, handler);
            return { dispose: () => commands.delete(id) };
          },
          executeCommand: async () => undefined,
        },
        workspace: {
          get isTrusted() { return isTrusted; },
          get workspaceFolders() { return workspaceFolders; },
          fs: { stat: async () => ({ size: 0, ctime: 0, mtime: 0 }), readFile: async () => new Uint8Array() },
          getConfiguration: (_section, resource) => ({
            get: (key, fallback) => {
              if (key === 'markdownMirror') {
                if (resource && folderMirrorModes.has(resource.toString())) {
                  return folderMirrorModes.get(resource.toString());
                }
                return globalMirrorMode;
              }
              return fallback;
            },
          }),
          createFileSystemWatcher: (glob) => {
            const watcher = {
              glob,
              disposed: false,
              onDidChange: () => ({ dispose: () => {} }),
              onDidCreate: () => ({ dispose: () => {} }),
              onDidDelete: () => ({ dispose: () => {} }),
              dispose() { this.disposed = true; },
            };
            watchers.push(watcher);
            return watcher;
          },
          registerTextDocumentContentProvider: (scheme) => {
            registeredSchemes.push(scheme);
            return { dispose: () => {} };
          },
          onDidCloseTextDocument: () => ({ dispose: () => {} }),
          onDidChangeConfiguration: configEmitter.event,
          onDidChangeWorkspaceFolders: folderEmitter.event,
          onDidGrantWorkspaceTrust: trustEmitter.event,
        },
      };

      const originalLoad = Module._load;
      Module._load = function (request, parent, isMain) {
        if (request === 'vscode') { return vscodeStub; }
        return originalLoad.call(this, request, parent, isMain);
      };

      const extension = require(process.env.EXTENSION_MODULE);
      assert.equal(isMammothLoaded(), false, 'requiring extension must not load mammoth');

      const subscriptions = [];
      const context = {
        subscriptions,
        extensionMode: vscodeStub.ExtensionMode.Production,
        extensionUri: createUri('/ext'),
        workspaceState: { get: () => undefined, update: async () => undefined },
      };

      extension.activate(context);
      assert.equal(isMammothLoaded(), false, 'activating extension must not load mammoth');
      assert.equal(watchers.length, 0, 'watcher must not be created while markdownMirror is off');
      assert.ok(registeredSchemes.length > 0, 'extension must register its diff content provider scheme');
      const manifest = JSON.parse(require('node:fs').readFileSync(path.join(process.cwd(), 'package.json'), 'utf8'));
      for (const scheme of registeredSchemes) {
        assert.ok(
          (manifest.activationEvents ?? []).includes('onFileSystem:' + scheme),
          'package.json must declare onFileSystem:' + scheme + ' for registered content provider',
        );
      }

      // Enabling markdownMirror dynamically starts the watcher.
      globalMirrorMode = 'onChange';
      configEmitter.fire({ affectsConfiguration: (section) => section === 'showDocx' || section === 'showDocx.markdownMirror' });
      assert.equal(watchers.length, 1);
      assert.equal(watchers[0].disposed, false);

      // Disabling markdownMirror disposes the watcher while search has not been used.
      globalMirrorMode = 'off';
      configEmitter.fire({ affectsConfiguration: (section) => section === 'showDocx' || section === 'showDocx.markdownMirror' });
      assert.equal(watchers[0].disposed, true);

      // Adding a workspace folder with markdownMirror enabled starts a watcher; removing it disposes it.
      const folderUri = createUri('/repo-mirrored');
      folderMirrorModes.set(folderUri.toString(), 'onChange');
      workspaceFolders = [{ uri: folderUri }];
      folderEmitter.fire({ added: [{ uri: folderUri }], removed: [] });
      assert.equal(watchers.length, 2);
      assert.equal(watchers[1].disposed, false);

      workspaceFolders = [];
      folderEmitter.fire({ added: [], removed: [{ uri: folderUri }] });
      assert.equal(watchers[1].disposed, true);

      // Untrusted workspace must not start the watcher even if markdownMirror is onChange until trust is granted.
      isTrusted = false;
      globalMirrorMode = 'onChange';
      configEmitter.fire({ affectsConfiguration: (section) => section === 'showDocx.markdownMirror' });
      assert.equal(watchers.length, 2, 'restricted workspace must not start mirror watcher');

      isTrusted = true;
      trustEmitter.fire(undefined);
      assert.equal(watchers.length, 3, 'granting workspace trust should start mirror watcher');
      assert.equal(watchers[2].disposed, false);

      globalMirrorMode = 'off';
      configEmitter.fire({ affectsConfiguration: (section) => section === 'showDocx.markdownMirror' });
      assert.equal(watchers[2].disposed, true);

      // Running workspace search starts the watcher for cache invalidation.
      const searchCommand = commands.get('showDocx.searchWorkspace');
      assert.equal(typeof searchCommand, 'function');
      searchCommand();
      assert.equal(watchers.length, 4);
      assert.equal(watchers[3].disposed, false);

      for (const disposable of subscriptions) {
        disposable.dispose();
      }
      assert.equal(watchers[3].disposed, true);
      assert.equal(isMammothLoaded(), false, 'watcher and activation lifecycle must never load mammoth');
    `;

    runNodeScript(script, {
      EXTENSION_MODULE: path.join(COMPILED_ROOT, 'src', 'extension.js'),
    });
  });

  it('bundles with esbuild so mammoth stays in its own lazy chunk and converts on first use', async () => {
    const externalizeMammoth = {
      name: 'externalize-mammoth',
      setup(buildApi: { onResolve: (options: { filter: RegExp }, cb: () => { path: string; external: boolean }) => void }) {
        buildApi.onResolve({ filter: /^mammoth$/ }, () => ({
          path: './mammoth.js',
          external: true,
        }));
      },
    };

    const localRequire = createRequire(__filename);
    const mammothEntry = localRequire.resolve('mammoth');
    const [docxTextBuild, mammothBuild] = await Promise.all([
      esbuild({
        entryPoints: [path.join(ROOT, 'src', 'text', 'docxText.ts')],
        outfile: 'docxText.js',
        bundle: true,
        write: false,
        platform: 'node',
        format: 'cjs',
        target: 'node18',
        supported: { 'dynamic-import': false },
        minify: true,
        plugins: [externalizeMammoth],
      }),
      esbuild({
        entryPoints: [mammothEntry],
        outfile: 'mammoth.js',
        bundle: true,
        write: false,
        platform: 'node',
        format: 'cjs',
        target: 'node18',
        minify: true,
      }),
    ]);

    const docxTextCode = docxTextBuild.outputFiles[0]?.text ?? '';
    const mammothCode = mammothBuild.outputFiles[0]?.text ?? '';
    assert.ok(docxTextCode.length > 0 && mammothCode.length > 0);
    assert.ok(docxTextCode.includes('./mammoth.js'), 'expected docxText bundle to reference ./mammoth.js');

    let mammothLoads = 0;
    let cachedMammoth: unknown;
    const evaluateCjs = (code: string, filename: string, customRequire: (id: string) => unknown): unknown => {
      const mod: { exports: unknown } = { exports: {} };
      const wrapped = runInThisContext(
        `(function (exports, require, module, __filename, __dirname) {\n${code}\n})`,
        { filename },
      ) as (exports: unknown, req: (id: string) => unknown, m: { exports: unknown }, f: string, d: string) => void;
      wrapped(mod.exports, customRequire, mod, filename, path.dirname(filename));
      return mod.exports;
    };

    const bundleRequire = (id: string): unknown => {
      if (id === './mammoth.js') {
        mammothLoads += 1;
        cachedMammoth ??= evaluateCjs(mammothCode, 'mammoth.js', localRequire);
        return cachedMammoth;
      }
      return localRequire(id);
    };

    const bundled = evaluateCjs(docxTextCode, 'docxText.js', bundleRequire) as {
      convertDocxToText(data: Uint8Array): Promise<{ readonly text: string }>;
    };
    assert.equal(mammothLoads, 0, 'loading bundled docxText must not require ./mammoth.js');

    const bytes = new Uint8Array(readFileSync(path.join(FIXTURES, 'simple.docx')));
    const converted = await bundled.convertDocxToText(bytes);
    assert.ok(converted.text.includes('ShowDocx Sample'));
    assert.equal(mammothLoads, 1, 'convertDocxToText must lazily require ./mammoth.js on first use');
  });
});
