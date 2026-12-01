import { strict as assert } from 'node:assert';
import { readFileSync, readdirSync } from 'node:fs';
import * as path from 'node:path';
import { ESLint } from 'eslint';
import { describe, it } from 'mocha';
import * as ts from 'typescript';

const ROOT = path.join(__dirname, '..', '..', '..');

function listSourceFiles(dir: string, extensions: readonly string[]): string[] {
  const results: string[] = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const fullPath = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      results.push(...listSourceFiles(fullPath, extensions));
    } else if (extensions.some((ext) => entry.name.endsWith(ext))) {
      results.push(fullPath);
    }
  }
  return results;
}

function getTsDiagnosticsForVirtualFile(
  tsconfigName: string,
  virtualRelPath: string,
  sourceText: string,
): string[] {
  const configPath = path.join(ROOT, tsconfigName);
  const configFile = ts.readConfigFile(configPath, (filePath) => ts.sys.readFile(filePath));
  assert.equal(configFile.error, undefined, `Failed to read ${tsconfigName}`);
  const parsed = ts.parseJsonConfigFileContent(configFile.config, ts.sys, ROOT);
  const virtualAbsPath = path.join(ROOT, virtualRelPath);
  const resolvedVirtual = path.resolve(virtualAbsPath);

  const host = ts.createCompilerHost(parsed.options);
  const originalGetSourceFile = host.getSourceFile.bind(host);
  host.getSourceFile = (fileName, languageVersion, onError, shouldCreateNewSourceFile) => {
    if (path.resolve(fileName) === resolvedVirtual) {
      return ts.createSourceFile(fileName, sourceText, languageVersion);
    }
    return originalGetSourceFile(fileName, languageVersion, onError, shouldCreateNewSourceFile);
  };

  const program = ts.createProgram([...parsed.fileNames, virtualAbsPath], parsed.options, host);
  const sourceFile = program.getSourceFile(virtualAbsPath);
  assert.ok(sourceFile, `Virtual source file ${virtualRelPath} was not loaded`);
  return program
    .getSemanticDiagnostics(sourceFile)
    .map((diagnostic) => ts.flattenDiagnosticMessageText(diagnostic.messageText, ' '));
}

describe('Environment isolation and type-aware linting (O36, O37)', function () {
  // Type-aware ESLint and ts.createProgram parse the project once on cold start.
  this.timeout(20_000);

  // These tests lint in-memory probes under real file paths. With CI=true, typescript-eslint
  // otherwise infers a single run and types each file from its contents on disk, so a probe's
  // own promises would go unchecked. Keep the program in step with the text being linted.
  const eslint = new ESLint({
    cwd: ROOT,
    overrideConfig: [
      {
        files: ['**/*.ts'],
        languageOptions: { parserOptions: { disallowAutomaticSingleRunInference: true } },
      },
    ],
  });

  async function lintRuleIds(relPath: string, code: string): Promise<string[]> {
    const [result] = await eslint.lintText(code, { filePath: path.join(ROOT, relPath) });
    assert.ok(result, `ESLint returned no result for ${relPath}`);
    return result.messages
      .map((message) => message.ruleId)
      .filter((ruleId): ruleId is string => ruleId !== null);
  }

  describe('O36: Node/browser environment isolation and root .mjs lint coverage', () => {
    it('isolates globals across src/ (Node), webview-src/ (browser), and shared/ (pure ES2022)', async () => {
      // src/ allows Node 20 globals without inline /* global */ workarounds and forbids browser globals.
      const srcNodeRules = await lintRuleIds(
        'src/extension.ts',
        'export const probe = [AbortController, AbortSignal, Buffer, process.platform];\n',
      );
      assert.ok(!srcNodeRules.includes('no-undef'), `src/ should allow Node globals: ${srcNodeRules.join(', ')}`);

      const srcBrowserRules = await lintRuleIds(
        'src/extension.ts',
        'export const probe = [window, document, acquireVsCodeApi];\n',
      );
      assert.equal(
        srcBrowserRules.filter((id) => id === 'no-undef').length,
        3,
        `src/ must reject browser globals: ${srcBrowserRules.join(', ')}`,
      );

      // webview-src/ allows browser + VS Code webview globals and forbids Node globals and imports.
      const webviewBrowserRules = await lintRuleIds(
        'webview-src/main.ts',
        'export const probe = [window, document, acquireVsCodeApi, AbortController];\n',
      );
      assert.ok(!webviewBrowserRules.includes('no-undef'), `webview-src/ should allow browser globals: ${webviewBrowserRules.join(', ')}`);

      const webviewNodeRules = await lintRuleIds(
        'webview-src/main.ts',
        'export const probe = [process, Buffer, __dirname];\n',
      );
      assert.equal(
        webviewNodeRules.filter((id) => id === 'no-undef').length,
        3,
        `webview-src/ must reject Node globals: ${webviewNodeRules.join(', ')}`,
      );

      const webviewNodeImportRules = await lintRuleIds(
        'webview-src/main.ts',
        'import { readFileSync } from "node:fs";\nexport const fn = readFileSync;\n',
      );
      assert.ok(
        webviewNodeImportRules.includes('no-restricted-imports'),
        `webview-src/ must forbid node:* imports: ${webviewNodeImportRules.join(', ')}`,
      );

      // shared/ allows ES2022 builtins only and forbids both Node and browser globals.
      const sharedEsRules = await lintRuleIds(
        'shared/protocol.ts',
        'export const bytes = new Uint8Array(new ArrayBuffer(4));\n',
      );
      assert.ok(!sharedEsRules.includes('no-undef'), `shared/ should allow ES2022 builtins: ${sharedEsRules.join(', ')}`);

      const sharedLeakRules = await lintRuleIds(
        'shared/protocol.ts',
        'export const leaks = [process, Buffer, console, window, document];\n',
      );
      assert.equal(
        sharedLeakRules.filter((id) => id === 'no-undef').length,
        5,
        `shared/ must reject Node and browser globals: ${sharedLeakRules.join(', ')}`,
      );

      // Preserve O45 restriction: src/ must not import webview-src/.
      const hostToWebviewRules = await lintRuleIds(
        'src/extension.ts',
        'import { clamp } from "../webview-src/zoom";\nexport const fn = clamp;\n',
      );
      assert.ok(
        hostToWebviewRules.includes('no-restricted-imports'),
        `src/ must keep no-restricted-imports for webview-src/: ${hostToWebviewRules.join(', ')}`,
      );
    });

    it('includes root .mjs files in the lint script and lints them under the Node environment', async () => {
      const manifest = JSON.parse(readFileSync(path.join(ROOT, 'package.json'), 'utf8')) as {
        scripts: Record<string, string>;
      };
      const lintScript = manifest.scripts.lint ?? '';
      for (const rootFile of ['esbuild.mjs', 'playwright.config.mjs', 'eslint.config.mjs']) {
        assert.ok(
          lintScript.includes(rootFile),
          `package.json lint script must include ${rootFile}: ${lintScript}`,
        );
        assert.equal(
          await eslint.isPathIgnored(path.join(ROOT, rootFile)),
          false,
          `${rootFile} must not be ignored by ESLint`,
        );

        const nodeAllowed = await lintRuleIds(rootFile, 'export const env = process.env;\n');
        assert.ok(!nodeAllowed.includes('no-undef'), `${rootFile} should allow Node globals`);

        const browserRejected = await lintRuleIds(rootFile, 'export const dom = window;\n');
        assert.ok(browserRejected.includes('no-undef'), `${rootFile} must reject browser globals`);
      }
    });

    it('removes temporary /* global ... */ comments made obsolete by environment globals', () => {
      const offenders: string[] = [];
      for (const dir of ['src', 'shared', 'webview-src', 'test']) {
        for (const filePath of listSourceFiles(path.join(ROOT, dir), ['.ts', '.mjs'])) {
          const content = readFileSync(filePath, 'utf8');
          if (/^\s*\/\*\s*global\b/m.test(content)) {
            offenders.push(path.relative(ROOT, filePath));
          }
        }
      }
      assert.deepEqual(offenders, [], `Unexpected inline /* global */ comments: ${offenders.join(', ')}`);
    });

    it('excludes ambient @types/vscode and @types/mocha from tsconfig.webview.json and DOM from tsconfig.json', () => {
      const webviewConfig = JSON.parse(
        readFileSync(path.join(ROOT, 'tsconfig.webview.json'), 'utf8'),
      ) as { compilerOptions?: { types?: unknown } };
      assert.deepEqual(
        webviewConfig.compilerOptions?.types,
        [],
        'tsconfig.webview.json must explicitly set "types": [] to prevent ambient @types leakage',
      );

      // Without "types": [], @types/mocha's global `describe` and @types/vscode's `vscode` module leak into webview-src.
      const webviewDiagnostics = getTsDiagnosticsForVirtualFile(
        'tsconfig.webview.json',
        'webview-src/__isolationProbe.ts',
        'export const mochaLeak = describe;\n',
      );
      assert.ok(
        webviewDiagnostics.some((msg) => msg.includes("Cannot find name 'describe'")),
        `tsconfig.webview.json must not expose ambient @types/mocha globals: ${webviewDiagnostics.join(' | ')}`,
      );

      const hostDiagnostics = getTsDiagnosticsForVirtualFile(
        'tsconfig.json',
        'src/__isolationProbe.ts',
        'export const domLeak = [window, document];\n',
      );
      assert.ok(
        hostDiagnostics.some((msg) => msg.includes("Cannot find name 'window'")),
        `tsconfig.json must not expose DOM globals: ${hostDiagnostics.join(' | ')}`,
      );
    });
  });

  describe('O37: type-aware promise safety rules', () => {
    it('flags floating promises, floating vscode.Thenables, misused promises, and non-thenable awaits in src/', async () => {
      const code = [
        'import * as vscode from "vscode";',
        'export async function sample(): Promise<void> {',
        '  Promise.resolve(1);',
        '  vscode.window.showWarningMessage("floating thenable");',
        '  await 42;',
        '}',
        'export const callback: () => void = async () => {};',
        '',
      ].join('\n');

      const rules = await lintRuleIds('src/extension.ts', code);
      assert.equal(
        rules.filter((id) => id === '@typescript-eslint/no-floating-promises').length,
        2,
        `Expected 2 no-floating-promises errors (Promise + vscode.Thenable), got: ${rules.join(', ')}`,
      );
      assert.ok(
        rules.includes('@typescript-eslint/no-misused-promises'),
        `Expected no-misused-promises error, got: ${rules.join(', ')}`,
      );
      assert.ok(
        rules.includes('@typescript-eslint/await-thenable'),
        `Expected await-thenable error, got: ${rules.join(', ')}`,
      );
    });

    it('flags floating promises, async DOM event listeners, and non-thenable awaits in webview-src/', async () => {
      const code = [
        'export async function sample(): Promise<void> {',
        '  Promise.resolve(1);',
        '  await "not-a-promise";',
        '  window.addEventListener("click", async () => {',
        '    await Promise.resolve();',
        '  });',
        '}',
        '',
      ].join('\n');

      const rules = await lintRuleIds('webview-src/main.ts', code);
      assert.ok(
        rules.includes('@typescript-eslint/no-floating-promises'),
        `Expected no-floating-promises error in webview-src, got: ${rules.join(', ')}`,
      );
      assert.ok(
        rules.includes('@typescript-eslint/no-misused-promises'),
        `Expected no-misused-promises error for async DOM listener, got: ${rules.join(', ')}`,
      );
      assert.ok(
        rules.includes('@typescript-eslint/await-thenable'),
        `Expected await-thenable error in webview-src, got: ${rules.join(', ')}`,
      );
    });

    it('flags floating promises and non-thenable awaits in shared/', async () => {
      const code = [
        'export async function sample(): Promise<void> {',
        '  Promise.resolve(1);',
        '  await 123;',
        '}',
        '',
      ].join('\n');

      const rules = await lintRuleIds('shared/protocol.ts', code);
      assert.ok(
        rules.includes('@typescript-eslint/no-floating-promises'),
        `Expected no-floating-promises error in shared/, got: ${rules.join(', ')}`,
      );
      assert.ok(
        rules.includes('@typescript-eslint/await-thenable'),
        `Expected await-thenable error in shared/, got: ${rules.join(', ')}`,
      );
    });
  });
});
