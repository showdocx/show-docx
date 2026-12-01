import { strict as assert } from 'node:assert';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { describe, it } from 'mocha';
import {
  DOCUMENT_EXTENSIONS,
  FILENAME_PATTERN,
  RESOURCE_EXTNAME_CLAUSE,
  isDocumentPath,
  stripDocumentExtension,
} from '../../shared/documentExtensions';

describe('Word file types', () => {
  it('covers the four OOXML Word packages', () => {
    assert.deepEqual([...DOCUMENT_EXTENSIONS], ['.docx', '.docm', '.dotx', '.dotm']);
  });

  it('recognizes each of them, in any casing', () => {
    for (const extension of DOCUMENT_EXTENSIONS) {
      assert.ok(isDocumentPath(`spec${extension}`), extension);
      assert.ok(isDocumentPath(`SPEC${extension.toUpperCase()}`), extension);
      assert.ok(isDocumentPath(`/a/b/spec${extension}`), extension);
    }
  });

  it('does not recognize anything else', () => {
    for (const name of ['notes.txt', 'legacy.doc', 'sheet.xlsx', 'spec.docx.exe', 'docx', '']) {
      assert.equal(isDocumentPath(name), false, name);
    }
  });

  it('strips the extension to derive an export name', () => {
    assert.equal(stripDocumentExtension('report.docx'), 'report');
    assert.equal(stripDocumentExtension('form.docm'), 'form');
    assert.equal(stripDocumentExtension('letterhead.DOTX'), 'letterhead');
    assert.equal(stripDocumentExtension('/a/b/spec.dotm'), '/a/b/spec');
  });

  it('leaves a name it does not recognize whole', () => {
    // Truncating here would silently produce a wrong export file name.
    assert.equal(stripDocumentExtension('notes.txt'), 'notes.txt');
    assert.equal(stripDocumentExtension('report'), 'report');
  });

  it('keeps a name that only contains an extension elsewhere', () => {
    assert.equal(stripDocumentExtension('docx.notes.txt'), 'docx.notes.txt');
  });
});

describe('The manifest and the file type list', () => {
  const manifest = JSON.parse(
    readFileSync(path.join(__dirname, '..', '..', '..', 'package.json'), 'utf8'),
  ) as {
    contributes: {
      customEditors: Array<{ selector: Array<{ filenamePattern: string }> }>;
      menus: Record<string, Array<{ command?: string; submenu?: string; when?: string; group?: string }>>;
      submenus?: Array<{ id: string; label: string }>;
      commands: Array<{ command: string; enablement?: string; icon?: string }>;
      keybindings?: Array<{ command: string }>;
    };
  };

  it('registers the custom editor for every type', () => {
    // The manifest cannot import the list, so this is what keeps the two in step.
    assert.equal(
      manifest.contributes.customEditors[0]?.selector[0]?.filenamePattern,
      FILENAME_PATTERN,
    );
  });

  it('offers the explorer menu for every type', () => {
    for (const item of manifest.contributes.menus['explorer/context'] ?? []) {
      assert.ok(item.when?.includes(RESOURCE_EXTNAME_CLAUSE), item.command ?? item.submenu ?? '?');
    }
  });

  it('declares every command a menu or keybinding points at', () => {
    // VS Code reports an undeclared reference as an error on the extension's own
    // Runtime Status page, which is the first thing a curious user opens. It
    // shipped once, in 1.2.0, because nothing here was checking.
    const declared = new Set(manifest.contributes.commands.map((command) => command.command));
    const declaredSubmenus = new Set((manifest.contributes.submenus ?? []).map((submenu) => submenu.id));
    const referenced = [
      ...Object.entries(manifest.contributes.menus ?? {})
        .flatMap(([menu, items]) => items.map((item) => [menu, item.command ?? `submenu ${item.submenu ?? '?'}`] as const)),
      ...(manifest.contributes.keybindings ?? [])
        .map((binding) => ['keybindings', binding.command] as const),
    ];

    const undeclared = referenced.filter(([, command]) => (
      command.startsWith('submenu ')
        ? !declaredSubmenus.has(command.slice('submenu '.length))
        : !declared.has(command)
    ));
    assert.deepEqual(undeclared, [], `undeclared: ${undeclared.map(([m, c]) => `${m} → ${c}`).join(', ')}`);

    // A submenu nothing populates shows as an empty entry.
    for (const id of declaredSubmenus) {
      assert.ok((manifest.contributes.menus[id] ?? []).length > 0, `empty submenu ${id}`);
    }
  });

  it('offers the comparisons from the Source Control view', () => {
    // The SCM view sets no resource context keys, so the menu cannot filter by
    // file type there: it is scoped to git, and the commands check the file.
    const entry = (manifest.contributes.menus['scm/resourceState/context'] ?? [])
      .find((item) => item.submenu !== undefined);
    assert.ok(entry?.submenu, 'expected a ShowDocx submenu in the Source Control view');
    assert.match(entry.when ?? '', /scmProvider == git/);
    const commands = (manifest.contributes.menus[entry.submenu] ?? []).map((item) => item.command);
    assert.deepEqual(commands, ['showDocx.openWith', 'showDocx.compareWithHead', 'showDocx.compareWithRevision']);

    // Enablement is evaluated in the menu's own context, where resourceExtname
    // is whatever editor happens to be focused, so it must admit the SCM view.
    for (const id of ['showDocx.compareWithHead', 'showDocx.compareWithRevision']) {
      const command = manifest.contributes.commands.find((item) => item.command === id);
      assert.match(command?.enablement ?? '', /\|\| scmProvider == git$/, id);
    }
  });

  it('offers a way back to the preview from a ShowDocx diff', () => {
    const entry = (manifest.contributes.menus['editor/title'] ?? [])
      .find((item) => item.when === 'resourceScheme == showdocx-diff');
    assert.equal(entry?.command, 'showDocx.openWith');
    assert.equal(entry?.group, 'navigation');
    // Without an icon a navigation entry falls into the overflow menu.
    const command = manifest.contributes.commands.find((item) => item.command === 'showDocx.openWith');
    assert.ok(command?.icon, 'expected an icon on showDocx.openWith');
  });

  it('enables the comparison commands for every type', () => {
    for (const id of [
      'showDocx.compareWithHead',
      'showDocx.compareWithRevision',
      'showDocx.compareSelected',
      'showDocx.selectForCompare',
      'showDocx.compareWithSelected',
    ]) {
      const command = manifest.contributes.commands.find((entry) => entry.command === id);
      assert.ok(command?.enablement?.includes(RESOURCE_EXTNAME_CLAUSE), id);
    }
  });
});
