import * as path from 'node:path';
import * as vscode from 'vscode';
import { disambiguateDiffLabels, isSameFilePath } from './diffLabels';
import {
  EmptyRepositoryError,
  GitAbortedError,
  GitAccessDeniedError,
  GitOutputTooLargeError,
  GitTimeoutError,
  GitUnavailableError,
  NotInRepositoryError,
  RevisionNotFoundError,
  checkGitAccess,
  createGitRunner,
  findHeadPath,
  formatCommitQuickPick,
  gitAccessDenialMessage,
  listFileCommits,
  locateInRepository,
  readFileAtRef,
  refExists,
  resolveGitExecutable,
} from './git';
import type { FileCommit, RepositoryLocation } from './git';
import { WORKING_TREE, encodeDiffUri, isComparableDocx } from './diffProvider';
import type { DocxDiffContentProvider } from './diffProvider';
import { DocxFileTooLargeError } from '../errors';
import { getLog } from '../log';
import { forNotification } from '../utils/forNotification';

export { isComparableDocx } from './diffProvider';

/**
 * Compare a DOCX with a git revision or with another DOCX on disk, in VS Code's
 * own diff editor. Git reports a DOCX as "Binary files differ" and the diff
 * editor cannot open one, so both sides are served as readable text instead.
 */

export const HEAD = 'HEAD';

/** Context key set once a document has been chosen by "Select for Compare". */
export const COMPARE_SELECTION_CONTEXT = 'showDocx.hasCompareSelection';

/** How long the status bar confirms a "Select for Compare". */
const SELECTION_MESSAGE_MS = 6000;

/**
 * Runs `task` with a progress indicator in the status bar. Reading a revision
 * out of git and converting both sides of a large document takes a while, and
 * nothing else on screen says that anything is happening.
 */
async function withCompareProgress<T>(title: string, task: () => Promise<T>): Promise<T> {
  return vscode.window.withProgress(
    { location: vscode.ProgressLocation.Window, title: `ShowDocx: ${title}` },
    task,
  );
}

/**
 * Tracks the document marked by "Select for Compare" for the lifetime of an
 * extension activation and clears both the reference and context key on dispose.
 */
export class CompareSelection implements vscode.Disposable {
  private selected: vscode.Uri | undefined;

  public get current(): vscode.Uri | undefined {
    return this.selected;
  }

  /** Marks a document as the left-hand side for "Compare with Selected". */
  public async select(target: vscode.Uri | undefined): Promise<void> {
    if (!target || !isComparableDocx(target)) {
      void vscode.window.showWarningMessage(
        'ShowDocx: open or select a .docx file to mark it for comparison.',
      );
      return;
    }
    if (target.scheme !== 'file') {
      void vscode.window.showWarningMessage(
        'ShowDocx can only compare documents stored on this machine.',
      );
      return;
    }
    this.selected = target;
    await vscode.commands.executeCommand('setContext', COMPARE_SELECTION_CONTEXT, true);
    getLog().info(`Selected ${path.basename(target.path)} for comparison.`);
    // Nothing else on screen changes, so say what happened and what comes next.
    vscode.window.setStatusBarMessage(
      `$(diff) ShowDocx: ${forNotification(path.basename(target.path))} selected for comparison. Run "Compare with Selected" on another document.`,
      SELECTION_MESSAGE_MS,
    );
  }

  /** Compares `target` against the document previously chosen by `select`. */
  public async compareWith(
    target: vscode.Uri | undefined,
    provider: DocxDiffContentProvider,
  ): Promise<void> {
    if (!this.selected) {
      void vscode.window.showWarningMessage(
        'ShowDocx: select a Word document for comparison first.',
      );
      return;
    }
    if (!target || !isComparableDocx(target)) {
      void vscode.window.showWarningMessage(
        'ShowDocx: open or select a .docx file to compare with the selected document.',
      );
      return;
    }
    await compareDocuments(this.selected, target, provider);
  }

  public clear(): void {
    const hadSelection = this.selected !== undefined;
    this.selected = undefined;
    if (hadSelection) {
      void Promise.resolve(
        vscode.commands.executeCommand('setContext', COMPARE_SELECTION_CONTEXT, false),
      ).catch(() => undefined);
    }
  }

  public dispose(): void {
    this.clear();
  }
}

interface BuiltinGitExtension {
  getAPI?(version: 1): { readonly git?: { readonly path?: unknown } } | undefined;
}

function readConfiguredGitPath(): string | readonly string[] | undefined {
  const configuration = vscode.workspace.getConfiguration('git');
  const inspected = configuration.inspect<string | string[]>('path');
  if (inspected?.workspaceValue !== undefined || inspected?.workspaceFolderValue !== undefined) {
    // Never accept a repository's own `.vscode/settings.json` for `git.path`.
    return inspected.globalValue ?? inspected.defaultValue;
  }
  return configuration.get<string | string[]>('path');
}

function readGitExtensionPath(): string | undefined {
  const extension = vscode.extensions.getExtension<BuiltinGitExtension>('vscode.git');
  if (!extension?.isActive) {
    return undefined;
  }
  try {
    const gitPath = extension.exports?.getAPI?.(1)?.git?.path;
    return typeof gitPath === 'string' && gitPath.trim() !== '' ? gitPath.trim() : undefined;
  } catch {
    return undefined;
  }
}

/**
 * Resolves the git executable to an absolute path independent of `cwd`,
 * preferring user `git.path`, then VS Code's built-in `vscode.git` extension,
 * then a safe `PATH` scan excluding `cwd` and any document/workspace folders.
 */
export function resolveGitPath(excludedDirectories: readonly string[] = []): string {
  return resolveGitExecutable({
    configuredPath: readConfiguredGitPath(),
    extensionGitPath: readGitExtensionPath(),
    excludedDirectories,
  });
}

export async function readDocxAtRef(
  uri: vscode.Uri,
  ref: string,
  maxBytes?: number,
  commitPath?: string,
  signal?: AbortSignal,
  location?: RepositoryLocation,
): Promise<Uint8Array> {
  const access = checkGitAccess({
    hasTarget: true,
    scheme: uri.scheme,
    isTrusted: vscode.workspace.isTrusted,
    workspaceFolder: vscode.workspace.getWorkspaceFolder(uri)?.uri.fsPath,
  });
  if (!access.allowed) {
    throw new GitAccessDeniedError(access.reason);
  }
  const run = createGitRunner(
    resolveGitPath([path.dirname(uri.fsPath), access.workspaceFolder]),
    undefined,
    undefined,
    { signal },
  );
  const resolved = location ?? await locateInRepository(uri.fsPath, run, undefined, access.workspaceFolder);
  return readFileAtRef(resolved.root, commitPath ?? resolved.relativePath, ref, run, maxBytes);
}

/**
 * Opens the comparison against `HEAD`, or explains why it cannot be opened.
 * Every failure here is a condition of the user's repository rather than a bug,
 * so each one gets its own message instead of a generic error.
 */
export async function compareWithHead(
  target: vscode.Uri | undefined,
  provider: DocxDiffContentProvider,
): Promise<void> {
  const workspaceFolder = authorizeGitCompare(target, HEAD);
  if (!target || workspaceFolder === undefined) {
    return;
  }

  const name = path.basename(target.path);
  try {
    await withCompareProgress(`comparing ${forNotification(name)} with ${HEAD}...`, async () => {
      const run = createGitRunner(resolveGitPath([path.dirname(target.fsPath), workspaceFolder]));
      const location = await locateInRepository(target.fsPath, run, undefined, workspaceFolder);
      if (!await refExists(location.root, HEAD, run)) {
        throw new EmptyRepositoryError(HEAD);
      }
      const headPath = await findHeadPath(location.root, location.relativePath, run);
      await openRevisionDiff(target, HEAD, HEAD, location, provider, headPath);
    });
  } catch (error: unknown) {
    if (error instanceof GitAbortedError) {
      return;
    }
    getLog().error(`Comparing ${name} with ${HEAD} failed.`, error);
    void vscode.window.showWarningMessage(`ShowDocx: ${toUserMessage(error, name, HEAD)}`);
  }
}

export interface RevisionQuickPickItem extends vscode.QuickPickItem {
  readonly commit: FileCommit;
}

async function promptForRevision(
  commits: readonly FileCommit[],
  name: string,
  currentPath: string,
): Promise<FileCommit | undefined> {
  const items: RevisionQuickPickItem[] = commits.map((commit) => ({
    ...formatCommitQuickPick(commit, currentPath),
    commit,
  }));
  const picked = await vscode.window.showQuickPick(items, {
    title: `Compare ${name} with Revision`,
    placeHolder: 'Select a commit to compare with the working tree',
    matchOnDescription: true,
    matchOnDetail: true,
  });
  return picked?.commit;
}

/**
 * Lists the commits that touched `target` and compares the picked revision
 * against the working tree through the same path as `compareWithHead`.
 */
export async function compareWithRevision(
  target: vscode.Uri | undefined,
  provider: DocxDiffContentProvider,
  pickCommit: (
    commits: readonly FileCommit[],
    name: string,
    currentPath: string,
  ) => Promise<FileCommit | undefined> = promptForRevision,
): Promise<void> {
  const workspaceFolder = authorizeGitCompare(target, 'a revision');
  if (!target || workspaceFolder === undefined) {
    return;
  }

  const name = path.basename(target.path);
  let displayRef = HEAD;
  try {
    const safeName = forNotification(name);
    const run = createGitRunner(resolveGitPath([path.dirname(target.fsPath), workspaceFolder]));
    // The picker is not inside the progress: waiting on the reader is not work.
    const { location, commits } = await withCompareProgress(`reading the history of ${safeName}...`, async () => {
      const found = await locateInRepository(target.fsPath, run, undefined, workspaceFolder);
      let listed = await listFileCommits(found.root, found.relativePath, run);
      if (listed.length === 0) {
        const headPath = await findHeadPath(found.root, found.relativePath, run);
        if (headPath !== undefined) {
          listed = await listFileCommits(found.root, headPath, run);
        }
      }
      return { location: found, commits: listed };
    });
    const { relativePath } = location;
    if (commits.length === 0) {
      throw new RevisionNotFoundError(HEAD, relativePath);
    }
    const commit = await pickCommit(commits, name, relativePath);
    if (!commit) {
      return;
    }
    displayRef = commit.shortHash;
    const commitPath = commit.path !== '' && commit.path !== relativePath ? commit.path : undefined;
    await withCompareProgress(
      `comparing ${safeName} with ${commit.shortHash}...`,
      () => openRevisionDiff(target, commit.hash, commit.shortHash, location, provider, commitPath),
    );
  } catch (error: unknown) {
    if (error instanceof GitAbortedError) {
      return;
    }
    getLog().error(`Comparing ${name} with ${displayRef} failed.`, error);
    void vscode.window.showWarningMessage(`ShowDocx: ${toUserMessage(error, name, displayRef)}`);
  }
}

function authorizeGitCompare(
  target: vscode.Uri | undefined,
  destination: string,
): string | undefined {
  const decision = checkGitAccess({
    hasTarget: target !== undefined,
    scheme: target?.scheme,
    isTrusted: vscode.workspace.isTrusted,
    workspaceFolder: target ? vscode.workspace.getWorkspaceFolder(target)?.uri.fsPath : undefined,
  });
  if (decision.allowed) {
    return decision.workspaceFolder;
  }
  const message = decision.reason === 'missing-target'
    ? `ShowDocx: open or select a .docx file to compare it with ${destination}.`
    : gitAccessDenialMessage(decision.reason);
  void vscode.window.showWarningMessage(message);
  return undefined;
}

async function openRevisionDiff(
  target: vscode.Uri,
  ref: string,
  displayRef: string,
  location: RepositoryLocation,
  provider: DocxDiffContentProvider,
  commitPath?: string,
): Promise<void> {
  const name = path.basename(target.path);
  const customLabel = displayRef === ref ? undefined : `${name} (${displayRef})`;
  const left = encodeDiffUri(target, ref, commitPath, customLabel);
  const right = encodeDiffUri(target, undefined);
  try {
    // Read and validate the historical bytes once, reusing the already-resolved
    // repository location. The provider consumes this exact buffer when VS Code
    // asks for the left side, avoiding a second git show and another copy of a
    // large blob in memory.
    await provider.preflightRevision(left, undefined, location);
    await provider.preflightWorkingTree(right);
    // Both sides may already be open from an earlier comparison of the same
    // document, in which case VS Code would otherwise reuse what it cached.
    provider.refresh(left);
    provider.refresh(right);

    await vscode.commands.executeCommand(
      'vscode.diff',
      left,
      right,
      `${name} (${displayRef} ↔ ${WORKING_TREE})`,
      { preview: true },
    );
    getLog().info(`Comparing ${location.relativePath} with ${displayRef}.`);
  } catch (error: unknown) {
    provider.clearPreflight(left);
    throw error;
  }
}

/**
 * Compares two working-tree Word documents in VS Code's diff editor. Neither
 * side uses git, so this works in a restricted workspace as long as both files
 * are on disk.
 */
export async function compareDocuments(
  leftTarget: vscode.Uri,
  rightTarget: vscode.Uri,
  provider: DocxDiffContentProvider,
): Promise<void> {
  if (leftTarget.scheme !== 'file' || rightTarget.scheme !== 'file') {
    void vscode.window.showWarningMessage(
      'ShowDocx can only compare documents stored on this machine.',
    );
    return;
  }
  if (isSameFilePath(leftTarget.fsPath, rightTarget.fsPath)) {
    void vscode.window.showWarningMessage(
      'ShowDocx: select two different Word documents to compare.',
    );
    return;
  }

  const [leftLabel, rightLabel] = disambiguateDiffLabels(leftTarget.fsPath, rightTarget.fsPath);
  const left = encodeDiffUri(leftTarget, undefined, undefined, leftLabel);
  const right = encodeDiffUri(rightTarget, undefined, undefined, rightLabel);

  try {
    await withCompareProgress(
      `comparing ${forNotification(leftLabel)} with ${forNotification(rightLabel)}...`,
      async () => {
        await provider.preflightWorkingTree(left);
        await provider.preflightWorkingTree(right);
        provider.refresh(left);
        provider.refresh(right);

        await vscode.commands.executeCommand(
          'vscode.diff',
          left,
          right,
          `${leftLabel} ↔ ${rightLabel}`,
          { preview: true },
        );
      },
    );
    getLog().info(`Comparing ${leftLabel} with ${rightLabel}.`);
  } catch (error: unknown) {
    getLog().error(`Comparing ${leftLabel} with ${rightLabel} failed.`, error);
    void vscode.window.showWarningMessage(
      `ShowDocx: ${toDocumentCompareMessage(error, leftLabel, rightLabel)}`,
    );
  }
}

/**
 * Compares the two Word documents selected in the Explorer. VS Code passes
 * `(clickedUri, selectedUris[])` to explorer context commands.
 */
export async function compareSelected(
  clickedUri: vscode.Uri | undefined,
  selectedUris: readonly vscode.Uri[] | vscode.Uri | undefined,
  provider: DocxDiffContentProvider,
): Promise<void> {
  const candidates = Array.isArray(selectedUris)
    ? selectedUris
    : clickedUri && selectedUris instanceof vscode.Uri
      ? [clickedUri, selectedUris]
      : undefined;
  const [left, right] = candidates ?? [];
  if (!candidates || candidates.length !== 2 || !isComparableDocx(left) || !isComparableDocx(right)) {
    void vscode.window.showWarningMessage(
      'ShowDocx: select two Word documents in the Explorer to compare them.',
    );
    return;
  }
  await compareDocuments(left, right, provider);
}

function toDocumentCompareMessage(error: unknown, leftLabel: string, rightLabel: string): string {
  if (error instanceof DocxFileTooLargeError) {
    return `One of the selected documents exceeds ShowDocx's maximum file size.`;
  }
  return `${forNotification(leftLabel)} and ${forNotification(rightLabel)} could not be compared. See the ShowDocx log for details.`;
}

function toUserMessage(error: unknown, name: string, ref: string = HEAD): string {
  const safeName = forNotification(name);
  if (error instanceof DocxFileTooLargeError) {
    return `${safeName} exceeds ShowDocx's maximum file size.`;
  }
  if (error instanceof NotInRepositoryError) {
    return `${safeName} is not inside a git repository, so there is no revision to compare it with.`;
  }
  if (error instanceof EmptyRepositoryError) {
    return `This repository has no commits yet, so ${safeName} has no previous revision.`;
  }
  if (error instanceof RevisionNotFoundError) {
    return `${safeName} is not in ${ref}. A file that is new, or was renamed in the working tree, has no revision under this name.`;
  }
  if (error instanceof GitAccessDeniedError) {
    return error.message;
  }
  if (error instanceof GitUnavailableError) {
    return error.message;
  }
  if (error instanceof GitTimeoutError) {
    return error.message;
  }
  if (error instanceof GitOutputTooLargeError) {
    return `${safeName} exceeds ShowDocx's maximum git output size.`;
  }
  return `${safeName} could not be compared with ${ref}. See the ShowDocx log for details.`;
}
