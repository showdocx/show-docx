import { strict as assert } from 'node:assert';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { describe, it } from 'mocha';

interface SettingSchema {
  readonly scope?: string;
  readonly default?: unknown;
}

interface Manifest {
  readonly capabilities: {
    readonly untrustedWorkspaces: { readonly restrictedConfigurations: readonly string[] };
  };
  readonly contributes: {
    readonly configuration: { readonly properties: Record<string, SettingSchema> };
  };
}

const root = path.join(__dirname, '..', '..', '..');
const manifest = JSON.parse(readFileSync(path.join(root, 'package.json'), 'utf8')) as Manifest;
const settings = manifest.contributes.configuration.properties;

describe('Settings in the manifest', () => {
  it('declares a scope for every setting', () => {
    const unscoped = Object.entries(settings)
      .filter(([, schema]) => schema.scope === undefined)
      .map(([key]) => key);
    assert.deepEqual(unscoped, []);
  });

  it('lets a workspace folder decide what concerns its own documents', () => {
    // Each of these is read for the document it applies to, so a multi-root
    // workspace can set them folder by folder.
    const resource = Object.entries(settings)
      .filter(([, schema]) => schema.scope === 'resource')
      .map(([key]) => key)
      .sort();
    assert.deepEqual(resource, [
      'showDocx.autoReload',
      'showDocx.exportLocation',
      'showDocx.markdownMirror',
      'showDocx.markdownMirrorDirectory',
    ]);
  });

  it('ignores an untrusted workspace\'s value for every setting that writes files or spends memory', () => {
    const restricted = [...manifest.capabilities.untrustedWorkspaces.restrictedConfigurations].sort();
    assert.deepEqual(restricted, [
      'showDocx.exportLocation',
      'showDocx.markdownMirror',
      'showDocx.markdownMirrorDirectory',
      'showDocx.maxFileSizeMb',
      'showDocx.retainHiddenTabs',
    ]);
    for (const key of restricted) {
      assert.ok(settings[key], `${key} is restricted but not contributed`);
    }
  });

  it('documents every setting in the README, with its default', () => {
    const readme = readFileSync(path.join(root, 'README.md'), 'utf8');
    const rows = new Map(
      [...readme.matchAll(/^\| `(showDocx\.[A-Za-z]+)` \| `([^`]*)` \|/gm)]
        .map((match) => [match[1], match[2]] as const),
    );
    assert.deepEqual([...rows.keys()].sort(), Object.keys(settings).sort());
    for (const [key, schema] of Object.entries(settings)) {
      const shown = typeof schema.default === 'string' && schema.default === '' ? '""' : String(schema.default);
      assert.equal(rows.get(key), shown, key);
    }
  });
});
