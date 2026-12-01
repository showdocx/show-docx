import * as path from 'node:path';
import * as vscode from 'vscode';
import { isPhysicalPathContained } from '../mirror/mirrorSafety';

/**
 * Whether writing `target` stays inside `base` once every link along the way is
 * followed. A path that looks contained can still leave through a symbolic
 * link, including a dangling one: writing through it creates the file wherever
 * the link points.
 *
 * Local files are resolved physically. Other providers expose no readlink, so
 * any link along their path is refused outright.
 */
export async function isUriContained(
  target: vscode.Uri,
  base: vscode.Uri,
  platform: string = process.platform,
): Promise<boolean> {
  if (target.scheme !== base.scheme || !isSameAuthority(target, base, platform)) {return false;}
  if (target.scheme === 'file') {
    // URI paths preserve drive-letter casing; native paths compare it correctly on Windows.
    return isPhysicalPathContained(target.fsPath, base.fsPath);
  }
  const relative = path.posix.relative(base.path, target.path);
  if (relative === '..' || relative.startsWith('../') || path.posix.isAbsolute(relative)) {return false;}

  // Never interpret a remote/virtual URI's fsPath on the extension host. The
  // provider API has no readlink, so links (including dangling ones) are refused.
  try {
    const basePath = base.path.replace(/\/+$/, '') || '/';
    let current = target;
    while (true) {
      try {
        const stat = await vscode.workspace.fs.stat(current);
        if ((stat.type & vscode.FileType.SymbolicLink) !== 0) {return false;}
        if (current.path === basePath && (stat.type & vscode.FileType.Directory) === 0) {return false;}
      } catch (error) {
        if (!isFileNotFound(error) || current.path === basePath) {return false;}
      }
      if (current.path === basePath) {return true;}
      const parent = path.posix.dirname(current.path);
      if (parent === current.path) {return false;}
      current = current.with({ path: parent });
    }
  } catch {
    return false;
  }
}

/**
 * Whether two URIs name the same host. On Windows a UNC server is one machine
 * whatever case it is spelled in — `file://SERVER/share` and
 * `file://server/share` are the same share — as `isWatchedUri` compares it.
 */
function isSameAuthority(target: vscode.Uri, base: vscode.Uri, platform: string): boolean {
  if (target.scheme === 'file' && platform === 'win32') {
    return target.authority.toLowerCase() === base.authority.toLowerCase();
  }
  return target.authority === base.authority;
}

function isFileNotFound(error: unknown): boolean {
  return error instanceof vscode.FileSystemError && error.code === 'FileNotFound';
}
