import * as path from 'node:path';
import * as vscode from 'vscode';
import { isDocumentPath } from '../../shared/documentExtensions';
import { convertDocxToText } from '../text/docxText';
import { getLog } from '../log';
import type { ZipValidationOptions } from '../docxLoader';
import { sanitizeDiffUriLabel } from './diffLabels';
import { GitAbortedError, GitAccessDeniedError } from './git';
import type { RepositoryLocation } from './git';

/**
 * Serves the readable text of a DOCX revision to the diff editor, as a virtual
 * read-only document. VS Code's diff editor works on text, and this is the text
 * it is given for each side.
 */

export const DIFF_SCHEME = 'showdocx-diff';

/** Marks the side of the diff that reads the file as it is on disk. */
export const WORKING_TREE = 'working tree';

/** True for a URI the comparison commands and diff provider can act on. */
export function isComparableDocx(uri: vscode.Uri | undefined): uri is vscode.Uri {
  return uri !== undefined
    && uri.scheme !== DIFF_SCHEME
    && isDocumentPath(uri.path);
}

/**
 * The Word document a command was invoked on, from whatever the menu passed.
 * The Explorer and editor title pass a URI, the Source Control view passes a
 * resource state carrying one, and a side of a ShowDocx diff stands for the
 * document it was produced from. Anything else, or a file that is not a Word
 * document, is undefined: the caller then says so rather than acting on some
 * other document.
 */
export function documentUriOf(argument: unknown): vscode.Uri | undefined {
  const uri = argument instanceof vscode.Uri ? argument : resourceUriOf(argument);
  if (uri?.scheme === DIFF_SCHEME) {
    const source = decodeDiffUri(uri)?.uri;
    return isComparableDocx(source) ? source : undefined;
  }
  return isComparableDocx(uri) ? uri : undefined;
}

function resourceUriOf(argument: unknown): vscode.Uri | undefined {
  if (typeof argument !== 'object' || argument === null) {
    return undefined;
  }
  const { resourceUri } = argument as { readonly resourceUri?: unknown };
  return resourceUri instanceof vscode.Uri ? resourceUri : undefined;
}

export interface DiffSource {
  /** The DOCX the text was produced from. */
  readonly uri: vscode.Uri;
  /** The git revision, or undefined for the file on disk. */
  readonly ref: string | undefined;
  /**
   * Repository-relative path of the file at `ref`, when the commit predates a
   * rename. Undefined when the current path of `uri` is used.
   */
  readonly path?: string;
}

/**
 * Builds the URI for one side of the diff. The `.md` suffix is what gives the
 * document Markdown highlighting; the label before it is what the diff editor
 * shows above that side.
 */
export function encodeDiffUri(
  source: vscode.Uri,
  ref: string | undefined,
  commitPath?: string,
  customLabel?: string,
): vscode.Uri {
  const label = sanitizeDiffUriLabel(
    customLabel ?? `${path.basename(source.path)} (${ref ?? WORKING_TREE})`,
  );
  const pathQuery = commitPath ? `&path=${encodeURIComponent(commitPath)}` : '';
  return vscode.Uri.from({
    scheme: DIFF_SCHEME,
    path: `/${label}.md`,
    query: `ref=${encodeURIComponent(ref ?? '')}&source=${encodeURIComponent(source.toString())}${pathQuery}`,
  });
}

export function decodeDiffUri(uri: vscode.Uri): DiffSource | undefined {
  try {
    const parameters = new Map<string, string>();
    for (const pair of uri.query.split('&')) {
      const separator = pair.indexOf('=');
      if (separator > 0) {
        parameters.set(pair.slice(0, separator), decodeURIComponent(pair.slice(separator + 1)));
      }
    }

    const source = parameters.get('source');
    if (!source) {
      return undefined;
    }
    const ref = parameters.get('ref');
    const commitPath = parameters.get('path');
    return {
      uri: vscode.Uri.parse(source, true),
      ref: ref === '' ? undefined : ref,
      ...(commitPath ? { path: commitPath } : {}),
    };
  } catch {
    return undefined;
  }
}

function assertValidDiffSource(source: DiffSource): void {
  if (!isComparableDocx(source.uri)) {
    throw new Error('ShowDocx can only compare Word documents (.docx, .docm, .dotx, .dotm).');
  }
  if (source.ref !== undefined && source.uri.scheme !== 'file') {
    throw new GitAccessDeniedError('non-file');
  }
}

export interface DiffContentHost {
  /** Reads the document as it is on disk, size-checked like the viewer does. */
  readWorkingTree(uri: vscode.Uri): Promise<Uint8Array>;
  /** Lightweight existence and size check before opening a working-tree diff. */
  checkWorkingTree?(uri: vscode.Uri): Promise<void>;
  /** Reads the document as it was at a git revision. */
  readAtRef(
    uri: vscode.Uri,
    ref: string,
    commitPath?: string,
    signal?: AbortSignal,
    location?: RepositoryLocation,
  ): Promise<Uint8Array>;
  /** Watches the file on disk, so an open diff does not go stale. */
  watch(uri: vscode.Uri, onChange: () => void): vscode.Disposable;
  zipValidationOptions?(): ZipValidationOptions;
}

export class DocxDiffContentProvider
implements vscode.TextDocumentContentProvider, vscode.Disposable {
  private readonly changeEmitter = new vscode.EventEmitter<vscode.Uri>();
  /** One watcher per open working-tree side, keyed by its virtual URI. */
  private readonly watchers = new Map<string, vscode.Disposable>();
  /** A preflighted historical blob, consumed once when VS Code requests it. */
  private readonly preloadedRevisions = new Map<string, Uint8Array>();
  private readonly subscriptions: vscode.Disposable[] = [];
  private disposed = false;

  public readonly onDidChange = this.changeEmitter.event;

  public constructor(private readonly host: DiffContentHost) {
    this.subscriptions.push(vscode.workspace.onDidCloseTextDocument((document) => {
      if (document.uri.scheme === DIFF_SCHEME) {
        this.stopWatching(document.uri);
        this.clearPreflight(document.uri);
      }
    }));
  }

  /** Reads a revision before opening the diff and reuses those bytes in the editor. */
  public async preflightRevision(
    uri: vscode.Uri,
    signal?: AbortSignal,
    location?: RepositoryLocation,
  ): Promise<void> {
    const source = decodeDiffUri(uri);
    if (!source || source.ref === undefined) {
      throw new Error('ShowDocx could not tell which document revision to compare.');
    }
    assertValidDiffSource(source);
    this.preloadedRevisions.set(
      uri.toString(),
      await this.host.readAtRef(source.uri, source.ref, source.path, signal, location),
    );
  }

  /** Verifies a working-tree target exists and fits the size limit before opening a diff tab. */
  public async preflightWorkingTree(uri: vscode.Uri): Promise<void> {
    const source = decodeDiffUri(uri);
    if (!source || source.ref !== undefined) {
      throw new Error('ShowDocx could not tell which working-tree document to compare.');
    }
    assertValidDiffSource(source);
    if (this.host.checkWorkingTree) {
      await this.host.checkWorkingTree(source.uri);
    } else {
      await this.host.readWorkingTree(source.uri);
    }
  }

  public clearPreflight(uri: vscode.Uri): void {
    this.preloadedRevisions.delete(uri.toString());
  }

  public async provideTextDocumentContent(
    uri: vscode.Uri,
    token: vscode.CancellationToken,
  ): Promise<string> {
    if (token.isCancellationRequested || this.disposed) {
      return '';
    }
    const source = decodeDiffUri(uri);
    if (!source) {
      throw new Error('ShowDocx could not tell which document this comparison is for.');
    }
    assertValidDiffSource(source);

    let data: Uint8Array;
    if (source.ref === undefined) {
      data = await this.host.readWorkingTree(source.uri);
    } else {
      const preloaded = this.preloadedRevisions.get(uri.toString());
      if (preloaded) {
        this.preloadedRevisions.delete(uri.toString());
        data = preloaded;
      } else {
        const controller = new AbortController();
        const cancellation = token.onCancellationRequested(() => controller.abort());
        if (token.isCancellationRequested) {
          controller.abort();
        }
        try {
          data = await this.host.readAtRef(
            source.uri,
            source.ref,
            source.path,
            controller.signal,
          );
        } catch (error: unknown) {
          if (error instanceof GitAbortedError || token.isCancellationRequested) {
            return '';
          }
          throw error;
        } finally {
          cancellation.dispose();
        }
      }
    }
    if (token.isCancellationRequested || this.disposed) {
      return '';
    }

    const { text, messages } = await convertDocxToText(
      data,
      { forDiff: true },
      this.host.zipValidationOptions?.(),
    );
    if (token.isCancellationRequested || this.disposed) {
      return '';
    }
    if (source.ref === undefined) {
      this.ensureWatching(uri, source.uri);
    }
    for (const message of messages) {
      getLog().warn(`${path.basename(source.uri.path)}: ${message}`);
    }
    // An empty document would leave the diff editor blank with no explanation.
    return text === '' ? '(this revision has no readable text)\n' : text;
  }

  /** Re-reads both sides of a comparison that is already open. */
  public refresh(uri: vscode.Uri): void {
    this.changeEmitter.fire(uri);
  }

  public dispose(): void {
    this.disposed = true;
    for (const watcher of this.watchers.values()) {
      watcher.dispose();
    }
    this.watchers.clear();
    this.preloadedRevisions.clear();
    for (const subscription of this.subscriptions) {
      subscription.dispose();
    }
    this.subscriptions.length = 0;
    this.changeEmitter.dispose();
  }

  private ensureWatching(diffUri: vscode.Uri, source: vscode.Uri): void {
    if (this.disposed) {
      return;
    }
    const key = diffUri.toString();
    if (!this.watchers.has(key)) {
      this.watchers.set(key, this.host.watch(source, () => this.changeEmitter.fire(diffUri)));
    }
  }

  private stopWatching(uri: vscode.Uri): void {
    const key = uri.toString();
    this.watchers.get(key)?.dispose();
    this.watchers.delete(key);
  }
}
