import * as vscode from 'vscode';
import {
  CompareSelection,
  compareSelected,
  compareWithHead,
  compareWithRevision,
  isComparableDocx,
  readDocxAtRef,
} from './diff/compareWithHead';
import { DIFF_SCHEME, DocxDiffContentProvider, documentUriOf } from './diff/diffProvider';
import { DocxEditorProvider } from './docxEditorProvider';
import type { SearchRevealTarget } from './docxEditorProvider';
import { DocxFileTooLargeError } from './errors';
import { extractImages } from './extractImages';
import { cancelMirrorRefresh, disposeMirrorRefreshes, scheduleMirrorRefresh, writeWorkspaceMirrors } from './mirror/markdownMirror';
import { DocumentTextIndex, showWorkspaceSearch } from './search/workspaceSearch';
import { validateDocxBytes, zipValidationOptionsFor } from './docxLoader';
import { disposeLog, getLog } from './log';
import { registerChatParticipant } from './lm/chatParticipant';
import { registerReadDocxTool } from './lm/readDocxTool';
import { watchFile } from './watchFile';
import { SEARCH_FILENAME_PATTERN } from '../shared/documentExtensions';

/**
 * What the integration tests can ask of a running extension: whether a real
 * webview, in a real VS Code, received a document and rendered it. Nothing
 * else can see inside the webview, and the harness the webview tests use is
 * not VS Code. Returned only in test mode, so it is no API anyone can rely on.
 */
export interface ShowDocxTestApi {
  /** Resolves with the pages rendered, once the viewer of this document reports them. */
  whenRendered(uri: vscode.Uri): Promise<number>;
}

export function activate(context: vscode.ExtensionContext): ShowDocxTestApi | undefined {
  const log = getLog();
  log.info('ShowDocx activated.');
  const provider = DocxEditorProvider.register(context);
  // The workspace search reads documents nobody opened; it applies the same
  // size limit as opening one.
  const documentText = new DocumentTextIndex(vscode.workspace.fs, {
    maxFileSize: () => provider.maxFileSize,
  });

  const mirrorHost = {
    read: (uri: vscode.Uri) => provider.readDocument(uri),
    zipValidationOptions: () => zipValidationOptionsFor(provider.maxFileSize),
  };

  let searchActive = false;
  let watcherDisposables: vscode.Disposable[] = [];

  const disposeDocumentWatcher = (): void => {
    for (const disposable of watcherDisposables) {
      disposable.dispose();
    }
    watcherDisposables = [];
  };

  const syncDocumentWatcher = (): void => {
    const needed = searchActive || isMarkdownMirrorEnabled();
    if (needed && watcherDisposables.length === 0) {
      const documentWatcher = vscode.workspace.createFileSystemWatcher('**/' + SEARCH_FILENAME_PATTERN);
      watcherDisposables = [
        documentWatcher,
        documentWatcher.onDidChange((uri) => {
          documentText.forget(uri);
          scheduleMirrorRefresh(uri, mirrorHost);
        }),
        documentWatcher.onDidCreate((uri) => {
          documentText.forget(uri);
          scheduleMirrorRefresh(uri, mirrorHost);
        }),
        documentWatcher.onDidDelete((uri) => {
          documentText.forget(uri);
          cancelMirrorRefresh(uri);
        }),
      ];
    } else if (!needed && watcherDisposables.length > 0) {
      disposeDocumentWatcher();
    }
  };

  syncDocumentWatcher();
  context.subscriptions.push(
    { dispose: disposeDocumentWatcher },
    { dispose: disposeMirrorRefreshes },
  );

  const diffProvider = new DocxDiffContentProvider({
    readWorkingTree: (uri) => provider.readDocument(uri),
    checkWorkingTree: async (uri) => {
      const stat = await vscode.workspace.fs.stat(uri);
      const maxSize = provider.maxFileSize;
      if (stat.size > maxSize) {
        throw new DocxFileTooLargeError(stat.size, maxSize);
      }
    },
    readAtRef: async (uri, ref, commitPath, signal, location) => {
      // A comparison restored from an earlier session reaches here without the
      // command's own check.
      if (!vscode.workspace.isTrusted) {
        throw new Error('ShowDocx does not run git in a restricted workspace.');
      }
      if (uri.scheme !== 'file' || !vscode.workspace.getWorkspaceFolder(uri)) {
        throw new Error('ShowDocx only runs git for documents inside an open trusted workspace folder.');
      }
      const maxSize = provider.maxFileSize;
      return validateDocxBytes(
        await readDocxAtRef(uri, ref, maxSize, commitPath, signal, location),
        maxSize,
      );
    },
    watch: watchFile,
    zipValidationOptions: () => zipValidationOptionsFor(provider.maxFileSize),
  });
  const compareSelection = new CompareSelection();

  /**
   * The Explorer, editor title and Source Control menus pass what they were
   * invoked on; the palette and keybindings pass nothing, so the focused
   * document, or the document behind a focused ShowDocx diff, stands in. A menu
   * that passed something other than a Word document gets no stand-in: the
   * Source Control menu shows for every changed file, and acting on whichever
   * document happened to be focused instead would compare the wrong one.
   */
  const resolveDocumentTarget = (argument?: unknown): vscode.Uri | undefined => {
    if (argument !== undefined) {
      return documentUriOf(argument);
    }
    const active = provider.getActiveDocumentUri();
    if (isComparableDocx(active)) {
      return active;
    }
    return documentUriOf(vscode.window.activeTextEditor?.document.uri);
  };

  // Undefined on a VS Code without the language model tool API, which is the
  // supported case rather than a failure: engines stays at ^1.85.0.
  const readDocxTool = registerReadDocxTool({
    workspaceFolders: () => (vscode.workspace.workspaceFolders ?? [])
      .filter((folder) => folder.uri.scheme === 'file')
      .map((folder) => folder.uri.fsPath),
    read: (uri) => provider.readDocument(uri),
    zipValidationOptions: () => zipValidationOptionsFor(provider.maxFileSize),
  });
  if (readDocxTool) {
    context.subscriptions.push(readDocxTool);
  }

  // Undefined on a VS Code without the chat API, which is supported rather than
  // a failure, for the same reason the tool above is feature-detected.
  const chatParticipant = registerChatParticipant(context, {
    activeDocument: () => provider.getLastVisibleDocumentUri(),
    read: (uri) => provider.readDocument(uri),
    zipValidationOptions: () => zipValidationOptionsFor(provider.maxFileSize),
  });
  if (chatParticipant) {
    context.subscriptions.push(chatParticipant);
  }

  context.subscriptions.push(
    log,
    diffProvider,
    compareSelection,
    vscode.workspace.registerTextDocumentContentProvider(DIFF_SCHEME, diffProvider),
    vscode.commands.registerCommand('showDocx.compareWithHead', async (argument?: unknown) => {
      await compareWithHead(resolveDocumentTarget(argument), diffProvider);
    }),
    vscode.commands.registerCommand('showDocx.compareWithRevision', async (argument?: unknown) => {
      await compareWithRevision(resolveDocumentTarget(argument), diffProvider);
    }),
    vscode.commands.registerCommand(
      'showDocx.compareSelected',
      async (clickedUri?: vscode.Uri, selectedUris?: readonly vscode.Uri[] | vscode.Uri) => {
        await compareSelected(clickedUri, selectedUris, diffProvider);
      },
    ),
    vscode.commands.registerCommand('showDocx.selectForCompare', async (argument?: unknown) => {
      await compareSelection.select(resolveDocumentTarget(argument));
    }),
    vscode.commands.registerCommand('showDocx.compareWithSelected', async (argument?: unknown) => {
      await compareSelection.compareWith(resolveDocumentTarget(argument), diffProvider);
    }),
    vscode.commands.registerCommand('showDocx.showLog', () => {
      log.show();
    }),
    // Also the diff editor's way back to the preview: its title bar passes the
    // side it shows, which stands for the document that side was read from.
    vscode.commands.registerCommand('showDocx.openWith', async (argument?: unknown) => {
      const target = resolveDocumentTarget(argument);
      if (!target) {
        void vscode.window.showWarningMessage('Select a DOCX file to open with ShowDocx.');
        return;
      }
      await vscode.commands.executeCommand('vscode.openWith', target, DocxEditorProvider.viewType);
    }),
    vscode.commands.registerCommand('showDocx.exportHtml', () => {
      provider.sendToActivePanel('requestExportHtml');
    }),
    vscode.commands.registerCommand('showDocx.exportMarkdown', () => {
      provider.sendToActivePanel('requestExportMarkdown');
    }),
    vscode.commands.registerCommand('showDocx.exportPdf', () => {
      provider.sendToActivePanel('requestExportPdf');
    }),
    vscode.commands.registerCommand('showDocx.copyAsMarkdown', () => {
      provider.sendToActivePanel('requestCopyMarkdown');
    }),
    vscode.commands.registerCommand('showDocx.copyAsText', () => {
      provider.sendToActivePanel('requestCopyText');
    }),
    vscode.commands.registerCommand('showDocx.search', () => {
      provider.sendToActivePanel('search');
    }),
    vscode.commands.registerCommand('showDocx.searchWorkspace', (query?: unknown) => {
      searchActive = true;
      syncDocumentWatcher();
      showWorkspaceSearch(documentText, typeof query === 'string' ? query : undefined);
    }),
    vscode.commands.registerCommand('showDocx.showProperties', () => {
      provider.sendToActivePanel('showProperties');
    }),
    vscode.commands.registerCommand('showDocx.writeMarkdownMirror', async () => {
      await writeWorkspaceMirrors(mirrorHost);
    }),
    vscode.commands.registerCommand('showDocx.extractImages', async (argument?: unknown) => {
      await extractImages(resolveDocumentTarget(argument), {
        read: (target) => provider.readDocument(target),
        zipValidationOptions: () => zipValidationOptionsFor(provider.maxFileSize),
      });
    }),
    // Opens the in-document search already carrying a query. Not in the command
    // palette: it takes an argument, and the workspace search is what sends it.
    vscode.commands.registerCommand('showDocx.searchFor', (query?: unknown, target?: unknown) => {
      provider.revealSearchHit(
        typeof query === 'string' ? query : undefined,
        parseSearchRevealTarget(target),
      );
    }),
    vscode.commands.registerCommand('showDocx.zoomIn', () => {
      provider.sendToActivePanel('zoomIn');
    }),
    vscode.commands.registerCommand('showDocx.zoomOut', () => {
      provider.sendToActivePanel('zoomOut');
    }),
    vscode.commands.registerCommand('showDocx.zoomReset', () => {
      provider.sendToActivePanel('zoomReset');
    }),
    vscode.commands.registerCommand('showDocx.toggleMode', () => {
      provider.sendToActivePanel('toggleMode');
    }),
    vscode.commands.registerCommand('showDocx.cyclePageTheme', () => {
      provider.sendToActivePanel('cyclePageTheme');
    }),
    vscode.commands.registerCommand('showDocx.fitToWidth', () => {
      provider.sendToActivePanel('fitWidth');
    }),
    vscode.commands.registerCommand('showDocx.fitToPage', () => {
      provider.sendToActivePanel('fitPage');
    }),
    vscode.workspace.onDidChangeConfiguration((event) => {
      if (event.affectsConfiguration('showDocx')) {
        provider.broadcastSettings();
      }
      if (event.affectsConfiguration('showDocx.markdownMirror')) {
        syncDocumentWatcher();
      }
    }),
    vscode.workspace.onDidChangeWorkspaceFolders(() => {
      syncDocumentWatcher();
    }),
    vscode.workspace.onDidGrantWorkspaceTrust(() => {
      syncDocumentWatcher();
    }),
  );

  if (context.extensionMode !== vscode.ExtensionMode.Test) {
    return undefined;
  }
  return {
    whenRendered: (uri) => new Promise<number>((resolve) => {
      const subscription = provider.onDidRender((event) => {
        if (event.uri.toString() === uri.toString()) {
          subscription.dispose();
          resolve(event.pages);
        }
      });
    }),
  };
}

export function deactivate(): void {
  // Disposables registered in the extension context handle cleanup.
  disposeLog();
}

function isMarkdownMirrorEnabled(): boolean {
  if (!vscode.workspace.isTrusted) {
    return false;
  }
  if (vscode.workspace.getConfiguration('showDocx').get<string>('markdownMirror', 'off') === 'onChange') {
    return true;
  }
  for (const folder of vscode.workspace.workspaceFolders ?? []) {
    if (vscode.workspace.getConfiguration('showDocx', folder.uri).get<string>('markdownMirror', 'off') === 'onChange') {
      return true;
    }
  }
  return false;
}

function parseSearchRevealTarget(target: unknown): SearchRevealTarget | undefined {
  if (typeof target === 'number') {
    return Number.isInteger(target) && target >= 0 ? { matchIndex: target } : undefined;
  }
  if (!target || typeof target !== 'object') {
    return undefined;
  }
  const candidate = target as { uri?: unknown; matchIndex?: unknown; line?: unknown };
  const uri = isUriLike(candidate.uri) ? candidate.uri : undefined;
  const matchIndex = typeof candidate.matchIndex === 'number'
    && Number.isInteger(candidate.matchIndex)
    && candidate.matchIndex >= 0
    ? candidate.matchIndex
    : undefined;
  const line = typeof candidate.line === 'number'
    && Number.isInteger(candidate.line)
    && candidate.line >= 0
    ? candidate.line
    : undefined;
  if (uri === undefined && matchIndex === undefined && line === undefined) {
    return undefined;
  }
  return { uri, matchIndex, line };
}

function isUriLike(value: unknown): value is vscode.Uri {
  if (!value || typeof value !== 'object') {
    return false;
  }
  const candidate = value as Partial<vscode.Uri>;
  return typeof candidate.scheme === 'string'
    && typeof candidate.path === 'string'
    && typeof candidate.toString === 'function';
}
