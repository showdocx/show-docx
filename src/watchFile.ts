import * as path from 'node:path';
import * as vscode from 'vscode';
import { isSameFilePath } from './diff/diffLabels';

/** Characters a glob reads as syntax: wildcards, ranges and alternations. */
const GLOB_SYNTAX = /[*?[\]{}]/;

/**
 * What to watch for one file: the file's own folder, without recursion.
 *
 * The pattern is a glob, so a name is only usable as one when it holds no glob
 * syntax. "Rapor [v2].docx" read as a glob is "Rapor v.docx" or "Rapor 2.docx",
 * and never matched the file itself — its changes simply never arrived. Such a
 * name is watched as `*`, every file in the folder, which costs one URI
 * comparison per event: the listeners below already accept only the file.
 */
export function watchPatternFor(uri: vscode.Uri): vscode.RelativePattern {
  const fileName = path.posix.basename(uri.path);
  const folder = uri.with({ path: path.posix.dirname(uri.path) });
  return new vscode.RelativePattern(folder, GLOB_SYNTAX.test(fileName) ? '*' : fileName);
}

/**
 * Whether a file event is about the watched file. On Windows the same file can
 * arrive spelled with another case — `C:\Docs\Spec.docx` opened, the watcher
 * reporting `c:\docs\spec.docx` — and comparing URI strings would drop the
 * event. Local paths are compared the way the platform compares them.
 */
export function isWatchedUri(
  candidate: vscode.Uri,
  watched: vscode.Uri,
  platform: string = process.platform,
): boolean {
  if (candidate.scheme === 'file' && watched.scheme === 'file') {
    return candidate.authority.toLowerCase() === watched.authority.toLowerCase()
      && isSameFilePath(candidate.fsPath, watched.fsPath, platform);
  }
  return candidate.toString() === watched.toString();
}

export interface WatchFileOptions {
  /**
   * Called, at once, when the file is deleted. Without it a deletion counts as
   * a change. A change still pending from before the deletion is dropped; a
   * file that comes back, as it does when an editor saves by replacing it, is
   * reported as a change again.
   */
  readonly onDelete?: () => void;
}

/** Collapses the burst of file events one external save produces into one call. */
const WATCH_DEBOUNCE_MS = 250;

/**
 * Watches a single file for changes on disk.
 *
 * Word and LibreOffice write a document several times during a single save —
 * temp file, rename, final write. Without the delay each of those events is a
 * full reload, and a partially written file can even pass the signature check
 * and flash a corruption error.
 */
export function watchFile(
  uri: vscode.Uri,
  onChange: () => void,
  options: WatchFileOptions = {},
): vscode.Disposable {
  const watcher = vscode.workspace.createFileSystemWatcher(watchPatternFor(uri));
  const matches = (candidate: vscode.Uri) => isWatchedUri(candidate, uri);

  let pending: ReturnType<typeof setTimeout> | undefined;
  const cancel = () => {
    if (pending) {
      clearTimeout(pending);
      pending = undefined;
    }
  };
  const schedule = () => {
    cancel();
    pending = setTimeout(() => {
      pending = undefined;
      onChange();
    }, WATCH_DEBOUNCE_MS);
  };
  const { onDelete } = options;
  const deleted = onDelete
    ? () => {
      cancel();
      onDelete();
    }
    : schedule;

  return vscode.Disposable.from(
    watcher,
    watcher.onDidChange((candidate) => matches(candidate) && schedule()),
    watcher.onDidCreate((candidate) => matches(candidate) && schedule()),
    watcher.onDidDelete((candidate) => matches(candidate) && deleted()),
    { dispose: cancel },
  );
}
