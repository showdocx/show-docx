import { strict as assert } from 'node:assert';
import { readFileSync, readdirSync } from 'node:fs';
import * as path from 'node:path';
import { runInNewContext } from 'node:vm';
import { describe, it } from 'mocha';

const ROOT = path.join(__dirname, '..', '..', '..');
const CODICON_CSS_PATH = path.join(ROOT, 'node_modules', '@vscode', 'codicons', 'dist', 'codicon.css');

function loadAvailableCodicons(): Set<string> {
  const css = readFileSync(CODICON_CSS_PATH, 'utf8');
  return new Set([...css.matchAll(/\.codicon-([a-z0-9-]+):before/g)].map((match) => match[1]!));
}

function walkFiles(dir: string, extensions: readonly string[]): string[] {
  const results: string[] = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const fullPath = path.join(dir, entry.name);
    if (entry.isDirectory()) {
      results.push(...walkFiles(fullPath, extensions));
    } else if (extensions.some((ext) => entry.name.endsWith(ext))) {
      results.push(fullPath);
    }
  }
  return results;
}

function collectCodiconClassRefs(text: string): string[] {
  const matches: string[] = [];
  for (const match of text.matchAll(/\bcodicon-([a-z0-9-]+)\b/g)) {
    const name = match[1];
    if (name && name !== 'modifier') {
      matches.push(name);
    }
  }
  return matches;
}

function collectVsCodeIconTokens(text: string): string[] {
  const matches: string[] = [];
  for (const match of text.matchAll(/\$\(([a-z0-9-]+)\)/g)) {
    const name = match[1];
    if (name) {
      matches.push(name);
    }
  }
  return matches;
}

describe('Codicon icon validation (O22)', () => {
  const available = loadAvailableCodicons();

  it('loads the @vscode/codicons stylesheet definitions', () => {
    assert.ok(available.size > 400, `expected >400 codicons, found ${available.size}`);
    assert.equal(available.has('file'), true);
    assert.equal(available.has('file-pdf'), true);
    assert.equal(available.has('file-word'), false);
    assert.equal(available.has('printer'), false);
  });

  it('verifies every codicon class and $(icon) token used across source, harness, and manifest exists in @vscode/codicons', () => {
    const sourceFiles = [
      ...walkFiles(path.join(ROOT, 'src'), ['.ts']),
      ...walkFiles(path.join(ROOT, 'webview-src'), ['.ts', '.css']),
      path.join(ROOT, 'scripts', 'webview-harness.html'),
    ];

    const used = new Map<string, string[]>();
    const record = (name: string, filePath: string): void => {
      const rel = path.relative(ROOT, filePath);
      const list = used.get(name) ?? [];
      list.push(rel);
      used.set(name, list);
    };

    for (const filePath of sourceFiles) {
      const content = readFileSync(filePath, 'utf8');
      for (const icon of collectCodiconClassRefs(content)) {
        record(icon, filePath);
      }
      if (filePath.endsWith('.ts') && filePath.startsWith(path.join(ROOT, 'src'))) {
        for (const icon of collectVsCodeIconTokens(content)) {
          record(icon, filePath);
        }
      }
    }

    const manifest = JSON.parse(readFileSync(path.join(ROOT, 'package.json'), 'utf8')) as {
      contributes?: {
        commands?: Array<{ icon?: string }>;
        languageModelTools?: Array<{ icon?: string }>;
      };
    };
    for (const entry of [
      ...(manifest.contributes?.commands ?? []),
      ...(manifest.contributes?.languageModelTools ?? []),
    ]) {
      if (entry.icon) {
        for (const icon of collectVsCodeIconTokens(entry.icon)) {
          record(icon, path.join(ROOT, 'package.json'));
        }
      }
    }

    assert.ok(used.size >= 15, `expected at least 15 distinct codicon names, found ${used.size}`);
    assert.ok(used.has('file'), 'expected valid "file" icon to be used');
    assert.ok(used.has('file-pdf'), 'expected valid "file-pdf" icon to be used');

    const missing = [...used.entries()]
      .filter(([name]) => !available.has(name))
      .map(([name, locations]) => `${name} (${locations.join(', ')})`);

    assert.deepEqual(missing, [], `Unknown codicon names referenced: ${missing.join('; ')}`);
  });

  it('formats DocumentStatusBar with an icon defined in @vscode/codicons', () => {
    const statusItem = {
      name: '',
      command: '',
      text: '',
      tooltip: '',
      shown: false,
      show() { this.shown = true; },
      hide() { this.shown = false; },
      dispose() { /* no-op */ },
    };
    const exports = {} as {
      DocumentStatusBar: new () => {
        update(stats: { words: number; pages?: number } | undefined): void;
      };
    };
    const dependencies: Record<string, unknown> = {
      vscode: {
        StatusBarAlignment: { Right: 2 },
        window: {
          createStatusBarItem: () => statusItem,
        },
      },
      './text/documentFacts': {
        describeDocument: (stats: { words: number; pages?: number }) =>
          `${stats.pages ?? 0} pages, ${stats.words} words`,
      },
    };
    runInNewContext(readFileSync(path.join(ROOT, 'dist-test', 'src', 'statusBar.js'), 'utf8'), {
      exports,
      require: (name: string) => dependencies[name] ?? {},
    });

    const bar = new exports.DocumentStatusBar();
    bar.update({ words: 120, pages: 2 });

    const tokens = collectVsCodeIconTokens(statusItem.text);
    assert.equal(tokens.length, 1);
    assert.equal(available.has(tokens[0]!), true, `StatusBar icon "$(${tokens[0]})" is not in @vscode/codicons`);
  });
});
