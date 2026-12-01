import { strict as assert } from 'node:assert';
import { execFile } from 'node:child_process';
import { copyFile, mkdtemp, realpath, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import * as path from 'node:path';
import { promisify } from 'node:util';
import * as vscode from 'vscode';
import { after, before, describe, it } from 'mocha';
import { resolveGitPath } from '../../src/diff/compareWithHead';
import { decodeDiffUri, encodeDiffUri } from '../../src/diff/diffProvider';
import { createGitRunner, listFileCommits } from '../../src/diff/git';

const run = promisify(execFile);

describe('Comparing a DOCX with HEAD', () => {
  let repository: string | undefined;
  let document: vscode.Uri | undefined;
  let fixtures: string;

  before(async function () {
    this.timeout(60_000);
    const extension = await activate();
    fixtures = path.join(extension.extensionPath, 'test', 'fixtures');

    if (!await hasGit()) {
      // Without git there is nothing to compare against. Skipping is honest;
      // silently passing would hide a broken feature.
      this.skip();
    }
    const workspace = vscode.workspace.workspaceFolders?.[0];
    assert.ok(workspace, 'Expected the test workspace to be open.');
    repository = await createRepository(fixtures, workspace.uri.fsPath);
    document = vscode.Uri.file(path.join(repository, 'spec.docx'));
  });

  after(async () => {
    await vscode.commands.executeCommand('workbench.action.closeAllEditors');
    if (repository) {
      await removeTemporary(repository);
    }
  });

  it('registers the comparison commands', async () => {
    const commands = await vscode.commands.getCommands(true);
    assert.ok(commands.includes('showDocx.compareWithHead'));
    assert.ok(commands.includes('showDocx.compareWithRevision'));
    assert.ok(commands.includes('showDocx.compareSelected'));
    assert.ok(commands.includes('showDocx.selectForCompare'));
    assert.ok(commands.includes('showDocx.compareWithSelected'));
  });

  it('opens the diff editor with both revisions of the document', async function () {
    this.timeout(60_000);
    assert.ok(document);

    await vscode.commands.executeCommand('showDocx.compareWithHead', document);
    await waitFor(() => currentDiffInput() !== undefined, 'the diff editor to open');

    const input = currentDiffInput();
    assert.ok(input, 'expected a diff editor');
    assert.equal(input.original.scheme, 'showdocx-diff');
    assert.equal(input.modified.scheme, 'showdocx-diff');

    const original = decodeDiffUri(input.original);
    const modified = decodeDiffUri(input.modified);
    assert.equal(original?.ref, 'HEAD');
    assert.equal(modified?.ref, undefined);
    assert.equal(original?.uri.fsPath, document.fsPath);
  });

  it('serves each side as the readable text of that revision', async function () {
    this.timeout(60_000);
    assert.ok(document);

    await vscode.commands.executeCommand('showDocx.compareWithHead', document);
    await waitFor(() => currentDiffInput() !== undefined, 'the diff editor to open');
    const input = currentDiffInput();
    assert.ok(input);

    const committed = (await vscode.workspace.openTextDocument(input.original)).getText();
    const working = (await vscode.workspace.openTextDocument(input.modified)).getText();

    // The repository holds simple.docx committed and with-headings.docx on disk.
    assert.ok(committed.includes('ShowDocx Sample'), committed.slice(0, 200));
    assert.ok(working.includes('# Chapter 1: Getting Started'), working.slice(0, 200));
    assert.notEqual(committed, working);
    // Neither side may leak the binary it was produced from.
    assert.ok(!committed.includes('PK'));
  });

  it('compares the document a Source Control resource state carries', async function () {
    this.timeout(60_000);
    assert.ok(document);
    await vscode.commands.executeCommand('workbench.action.closeAllEditors');

    // The scm/resourceState/context menu passes a SourceControlResourceState.
    await vscode.commands.executeCommand('showDocx.compareWithHead', { resourceUri: document });
    await waitFor(() => currentDiffInput() !== undefined, 'the diff editor to open from a resource state');

    const input = currentDiffInput();
    assert.ok(input);
    assert.equal(decodeDiffUri(input.original)?.ref, 'HEAD');
    assert.equal(decodeDiffUri(input.modified)?.uri.fsPath, document.fsPath);
  });

  it('does not compare the focused document when the menu passed some other file', async function () {
    this.timeout(60_000);
    assert.ok(repository);
    assert.ok(document);
    await vscode.commands.executeCommand('workbench.action.closeAllEditors');
    const viewed = document;
    await vscode.commands.executeCommand('vscode.openWith', viewed, 'showDocx.docxViewer');
    await waitFor(() => currentCustomInput(viewed) !== undefined, 'the viewer to open');

    const other = vscode.Uri.file(path.join(repository, 'notes.txt'));
    await vscode.commands.executeCommand('showDocx.compareWithHead', { resourceUri: other });

    assert.equal(currentDiffInput(), undefined, 'expected no diff editor for a non-Word resource');
  });

  it('opens the preview of the document behind a diff side', async function () {
    this.timeout(60_000);
    assert.ok(document);
    await vscode.commands.executeCommand('workbench.action.closeAllEditors');
    await vscode.commands.executeCommand('showDocx.compareWithHead', document);
    await waitFor(() => currentDiffInput() !== undefined, 'the diff editor to open');
    const input = currentDiffInput();
    assert.ok(input);

    // The diff editor's title bar passes the side it shows.
    const source = document;
    await vscode.commands.executeCommand('showDocx.openWith', input.modified);
    await waitFor(() => currentCustomInput(source) !== undefined, 'the preview to open from the diff');
  });

  it('serves images in the diff-only shape, with their type and size', async function () {
    this.timeout(60_000);
    const uri = vscode.Uri.file(path.join(fixtures, 'with-images.docx'));
    const text = (await vscode.workspace.openTextDocument(encodeDiffUri(uri, undefined))).getText();
    assert.match(text, /!\[[^\]]*]\(docx-image:[0-9a-f]{12} "image\/[\w.+-]+, \d+(?:\.\d)? (?:B|KB|MB)"\)/, text.slice(0, 400));
  });

  it('reads a pre-rename commit using its historical path', async function () {
    this.timeout(60_000);
    assert.ok(repository);
    assert.ok(document);

    const commits = await listFileCommits(repository, 'spec.docx', createGitRunner(resolveGitPath()));
    const preRename = commits.find((commit) => commit.path === 'old.docx');
    assert.ok(preRename, 'expected git log --follow to find the pre-rename commit');

    const diffUri = encodeDiffUri(document, preRename.hash, preRename.path, `spec.docx (${preRename.shortHash})`);
    const text = (await vscode.workspace.openTextDocument(diffUri)).getText();
    assert.ok(text.includes('ShowDocx Sample'), text.slice(0, 200));
  });

  it('follows an uncommitted staged rename (git mv) when comparing with HEAD', async function () {
    this.timeout(60_000);
    assert.ok(repository);
    assert.ok(document);

    const renamed = vscode.Uri.file(path.join(repository, 'renamed.docx'));
    await run('git', ['mv', 'spec.docx', 'renamed.docx'], { cwd: repository });
    try {
      await vscode.commands.executeCommand('workbench.action.closeAllEditors');
      await vscode.commands.executeCommand('showDocx.compareWithHead', renamed);
      await waitFor(() => currentDiffInput() !== undefined, 'the diff editor to open for a staged rename');

      const input = currentDiffInput();
      assert.ok(input);
      const original = decodeDiffUri(input.original);
      assert.equal(original?.ref, 'HEAD');
      assert.equal(original?.path, 'spec.docx');

      const committed = (await vscode.workspace.openTextDocument(input.original)).getText();
      const working = (await vscode.workspace.openTextDocument(input.modified)).getText();
      assert.ok(committed.includes('ShowDocx Sample'), committed.slice(0, 200));
      assert.ok(working.includes('# Chapter 1: Getting Started'), working.slice(0, 200));
    } finally {
      await vscode.commands.executeCommand('workbench.action.closeAllEditors');
      await run('git', ['mv', 'renamed.docx', 'spec.docx'], { cwd: repository });
    }
  });

  it('does not open a diff for a document outside a repository', async function () {
    this.timeout(60_000);
    const outside = await mkdtemp(path.join(await realpath(tmpdir()), 'showdocx-loose-'));
    try {
      const loose = vscode.Uri.file(path.join(outside, 'loose.docx'));
      await copyFile(path.join(fixtures, 'simple.docx'), loose.fsPath);
      await vscode.commands.executeCommand('workbench.action.closeAllEditors');

      await vscode.commands.executeCommand('showDocx.compareWithHead', loose);

      assert.equal(currentDiffInput(), undefined, 'expected no diff editor');
    } finally {
      await removeTemporary(outside);
    }
  });

  it('does not run git for a repository outside the open workspace', async function () {
    this.timeout(60_000);
    const outsideRepo = await createRepository(fixtures, await realpath(tmpdir()));
    try {
      const outsideDoc = vscode.Uri.file(path.join(outsideRepo, 'spec.docx'));
      assert.equal(vscode.workspace.getWorkspaceFolder(outsideDoc), undefined);
      await vscode.commands.executeCommand('workbench.action.closeAllEditors');

      await vscode.commands.executeCommand('showDocx.compareWithHead', outsideDoc);
      assert.equal(currentDiffInput(), undefined, 'expected no diff editor for outside-workspace repo');

      const forgedDiffUri = encodeDiffUri(outsideDoc, 'HEAD');
      await assert.rejects(
        async () => vscode.workspace.openTextDocument(forgedDiffUri),
        /workspace/i,
      );
    } finally {
      await removeTemporary(outsideRepo);
    }
  });

  it('compares two selected documents on disk without git', async function () {
    this.timeout(60_000);
    const folder = await mkdtemp(path.join(await realpath(tmpdir()), 'showdocx-pair-'));
    try {
      const first = vscode.Uri.file(path.join(folder, 'first.docx'));
      const second = vscode.Uri.file(path.join(folder, 'second.docx'));
      await copyFile(path.join(fixtures, 'simple.docx'), first.fsPath);
      await copyFile(path.join(fixtures, 'with-headings.docx'), second.fsPath);
      await vscode.commands.executeCommand('workbench.action.closeAllEditors');

      await vscode.commands.executeCommand('showDocx.compareSelected', first, [first, second]);
      await waitFor(() => currentDiffInput() !== undefined, 'the diff editor to open');

      const input = currentDiffInput();
      assert.ok(input);
      const original = decodeDiffUri(input.original);
      const modified = decodeDiffUri(input.modified);
      assert.equal(original?.ref, undefined);
      assert.equal(modified?.ref, undefined);
      assert.equal(original?.uri.fsPath, first.fsPath);
      assert.equal(modified?.uri.fsPath, second.fsPath);
    } finally {
      await removeTemporary(folder);
    }
  });

  it('compares two documents via Select for Compare and Compare with Selected', async function () {
    this.timeout(60_000);
    const folder = await mkdtemp(path.join(await realpath(tmpdir()), 'showdocx-select-'));
    try {
      const first = vscode.Uri.file(path.join(folder, 'first.docx'));
      const second = vscode.Uri.file(path.join(folder, 'second.docx'));
      await copyFile(path.join(fixtures, 'simple.docx'), first.fsPath);
      await copyFile(path.join(fixtures, 'with-headings.docx'), second.fsPath);
      await vscode.commands.executeCommand('workbench.action.closeAllEditors');

      await vscode.commands.executeCommand('showDocx.selectForCompare', first);
      await vscode.commands.executeCommand('showDocx.compareWithSelected', second);
      await waitFor(() => currentDiffInput() !== undefined, 'the diff editor to open');

      const input = currentDiffInput();
      assert.ok(input);
      assert.equal(decodeDiffUri(input.original)?.uri.fsPath, first.fsPath);
      assert.equal(decodeDiffUri(input.modified)?.uri.fsPath, second.fsPath);
    } finally {
      await removeTemporary(folder);
    }
  });

  it('refuses to compare a document with itself', async function () {
    this.timeout(60_000);
    assert.ok(document);
    await vscode.commands.executeCommand('workbench.action.closeAllEditors');

    await vscode.commands.executeCommand('showDocx.compareSelected', document, [document, document]);

    assert.equal(currentDiffInput(), undefined, 'expected no diff editor');
  });
});

describe('Diff document URIs', () => {
  const source = vscode.Uri.file(path.join('/repo', 'docs', 'a spec & draft.docx'));

  it('survives the round trip VS Code puts a URI through', () => {
    const encoded = encodeDiffUri(source, 'HEAD');
    const reparsed = vscode.Uri.parse(encoded.toString(), true);
    const decoded = decodeDiffUri(reparsed);

    assert.equal(decoded?.ref, 'HEAD');
    assert.equal(decoded?.uri.toString(), source.toString());
    assert.equal(decoded?.path, undefined);
  });

  it('carries a pre-rename commit path through the URI query when provided', () => {
    const encoded = encodeDiffUri(source, '3f2a9c1', 'drafts/old-spec.docx');
    const reparsed = vscode.Uri.parse(encoded.toString(), true);
    const decoded = decodeDiffUri(reparsed);

    assert.equal(decoded?.ref, '3f2a9c1');
    assert.equal(decoded?.path, 'drafts/old-spec.docx');
    assert.equal(decoded?.uri.toString(), source.toString());
  });

  it('marks the working tree side by having no revision', () => {
    assert.equal(decodeDiffUri(encodeDiffUri(source, undefined))?.ref, undefined);
  });

  it('names each side after the document and its revision or custom label', () => {
    assert.ok(encodeDiffUri(source, 'HEAD').path.endsWith('a spec & draft.docx (HEAD).md'));
    assert.ok(encodeDiffUri(source, undefined).path.endsWith('(working tree).md'));
    assert.ok(encodeDiffUri(source, undefined, undefined, 'a spec & draft.docx (docs)').path.endsWith('a spec & draft.docx (docs).md'));
  });

  it('gives two documents from different folders different URIs', () => {
    const other = vscode.Uri.file(path.join('/repo', 'other', 'a spec & draft.docx'));
    assert.notEqual(
      encodeDiffUri(source, 'HEAD').toString(),
      encodeDiffUri(other, 'HEAD').toString(),
    );
  });

  it('rejects a URI that names no document', () => {
    assert.equal(decodeDiffUri(vscode.Uri.parse('showdocx-diff:/x.md')), undefined);
  });

  it('returns undefined rather than throwing URIError on malformed percent-encoding', () => {
    const malformed = vscode.Uri.from({
      scheme: 'showdocx-diff',
      path: '/bad.md',
      query: 'ref=HEAD&source=%E0%A4%A',
    });
    assert.equal(decodeDiffUri(malformed), undefined);
  });

  it('replaces slashes inside labels so the virtual URI stays a single path segment', () => {
    const nested = encodeDiffUri(source, undefined, undefined, 'spec.docx (v1/docs)');
    assert.equal(nested.path, '/spec.docx (v1›docs).md');
    const branch = encodeDiffUri(source, 'origin/main');
    assert.equal(branch.path, '/a spec & draft.docx (origin›main).md');
  });
});

async function activate(): Promise<vscode.Extension<unknown>> {
  const extension = vscode.extensions.getExtension('showdocx.show-docx');
  assert.ok(extension, 'Expected the ShowDocx extension to be installed.');
  await extension.activate();
  return extension;
}

async function hasGit(): Promise<boolean> {
  try {
    await run('git', ['--version']);
    return true;
  } catch {
    return false;
  }
}

/** A repository with a renamed commit history and a modified document on disk. */
async function createRepository(fixtures: string, parentDirectory: string): Promise<string> {
  // realpath first: on macOS temp/workspace directories can be reached through
  // symlinks, and git reports the repository under its resolved path.
  const root = await mkdtemp(path.join(parentDirectory, 'showdocx-diff-'));
  const initial = path.join(root, 'old.docx');
  const target = path.join(root, 'spec.docx');
  const git = (...args: string[]) => run('git', args, { cwd: root });

  await git('init', '--quiet');
  await git('config', 'user.email', 'test@example.invalid');
  await git('config', 'user.name', 'ShowDocx Test');
  await copyFile(path.join(fixtures, 'simple.docx'), initial);
  await git('add', 'old.docx');
  await git('commit', '--quiet', '--no-gpg-sign', '-m', 'Add the specification');
  await git('mv', 'old.docx', 'spec.docx');
  await git('commit', '--quiet', '--no-gpg-sign', '-m', 'Rename the specification');
  await copyFile(path.join(fixtures, 'with-headings.docx'), target);

  return root;
}

/**
 * Removes a temporary directory, patiently.
 *
 * Windows keeps a handle on a directory that was watched or read a moment ago,
 * and closing an editor does not release it synchronously. This is housekeeping
 * on a temp directory the operating system will reclaim anyway, so it retries
 * and then gives up rather than failing a run over it.
 */
async function removeTemporary(directory: string): Promise<void> {
  try {
    await rm(directory, { recursive: true, force: true, maxRetries: 10, retryDelay: 250 });
  } catch (error: unknown) {
    console.warn(`Could not remove the temporary directory ${directory}:`, error);
  }
}

function currentDiffInput(): vscode.TabInputTextDiff | undefined {
  for (const group of vscode.window.tabGroups.all) {
    for (const tab of group.tabs) {
      if (tab.input instanceof vscode.TabInputTextDiff
        && tab.input.original.scheme === 'showdocx-diff') {
        return tab.input;
      }
    }
  }
  return undefined;
}

function currentCustomInput(uri: vscode.Uri): vscode.TabInputCustom | undefined {
  for (const group of vscode.window.tabGroups.all) {
    for (const tab of group.tabs) {
      if (tab.input instanceof vscode.TabInputCustom
        && tab.input.viewType === 'showDocx.docxViewer'
        && tab.input.uri.fsPath === uri.fsPath) {
        return tab.input;
      }
    }
  }
  return undefined;
}

async function waitFor(condition: () => boolean, description: string): Promise<void> {
  for (let attempt = 0; attempt < 200; attempt += 1) {
    if (condition()) {
      return;
    }
    await new Promise((resolve) => setTimeout(resolve, 100));
  }
  throw new Error(`Timed out waiting for ${description}.`);
}
