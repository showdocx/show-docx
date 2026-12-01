import * as path from 'node:path';
import * as vscode from 'vscode';
import { DocxDocument, type DocxDocumentHost } from './docxDocument';
import {
  DocxFileTooLargeError,
  InvalidDocxError,
} from './errors';
import { DocumentStateStore } from './documentState';
import {
  loadDocxPackage,
  loadValidatedDocx,
  zipValidationOptionsFor,
} from './docxLoader';
import type { DocxPackage } from './docxLoader';
import {
  copyDocumentToClipboard,
  copyStatusMessage,
  exportPdfDocument,
  saveHtmlExport,
  saveMarkdownExport,
  writeExportFile,
} from './editor/documentExporter';
import type { DocumentExportHost, ExportLocation, ExportOptions } from './editor/documentExporter';
import {
  abortTransfer as abortPanelTransfer,
  sendDocumentTransfer,
} from './editor/documentTransfer';
import type { DocumentTransferHost, PanelLifecycle } from './editor/documentTransfer';
import { getLog } from './log';
import { cancelMirrorRefresh, scheduleMirrorRefresh } from './mirror/markdownMirror';
import { DocumentStatusBar } from './statusBar';
import { convertDocxToPlainText, convertDocxToText, makeVisibleDocxBytes } from './text/docxText';
import { countWords, pageCount, readDocumentProperties } from './text/documentFacts';
import type { DocumentProperties, DocumentStats } from './text/documentFacts';
import { readDocumentStructure } from './text/documentStructure';
import type { DocumentStructure } from './text/documentStructure';
import { extractSearchText } from './text/searchText';
import type { PageTheme, RenderMode, ViewerSettings } from '../shared/documentTypes';
import { clamp } from '../shared/format';
import { parseWebviewMessage } from '../shared/protocol';
import type {
  HostToWebviewMessage,
  SearchMessage,
  SimpleHostCommandType,
  WebviewToHostMessage,
} from '../shared/protocol';
import { getNonce } from './utils/getNonce';
import { getWebviewUri } from './utils/getWebviewUri';
import { isUriContained } from './utils/uriContainment';
import { watchFile } from './watchFile';

export interface SearchRevealTarget {
  readonly uri?: vscode.Uri;
  readonly matchIndex?: number;
  readonly line?: number;
}

interface PendingReveal {
  readonly query?: string;
  readonly matchIndex?: number;
  readonly line?: number;
}

/**
 * Read once, at registration: VS Code fixes this when the provider registers,
 * so changing it takes effect on the next window. The setting says so.
 */
function readRetainSetting(): boolean {
  return vscode.workspace.getConfiguration('showDocx').get<boolean>('retainHiddenTabs', false);
}

interface PanelEntry {
  panel: vscode.WebviewPanel;
  document: DocxDocument;
  /** Single source of truth for whether this panel's webview can accept messages. */
  lifecycle: PanelLifecycle;
  disposed: boolean;
  transferId: number;
  subscriptions: vscode.Disposable[];
  /** Messages that arrived before the webview could receive them. */
  pending: HostToWebviewMessage[];
  /** Latest reveal/search request waiting for this panel's webview to become ready. */
  pendingReveal?: PendingReveal;
  /** What the document says about itself, read once per document. */
  facts?: DocumentFacts;
  /** The ZIP has already passed bounded streaming validation. */
  validatedData?: Uint8Array;
  /** Read-only: shared by preparation, the facts and the exports of `validatedData`. */
  validatedZip?: DocxPackage;
  /** Safe bytes with hidden runs removed, reused across preview retries. */
  preparedData?: Uint8Array;
  /** Pages the viewer has actually rendered for the current transfer. */
  renderedPages?: number;
}

interface DocumentFacts {
  readonly properties: DocumentProperties;
  readonly structure: DocumentStructure;
  readonly words?: number;
}

export class DocxEditorProvider implements vscode.CustomReadonlyEditorProvider<DocxDocument> {
  public static readonly viewType = 'showDocx.docxViewer';
  private readonly panels = new Set<PanelEntry>();
  private activeEntry: PanelEntry | undefined;
  private lastVisibleEntry: PanelEntry | undefined;
  /**
   * Holds a reveal request when `showDocx.searchFor` runs before
   * `resolveCustomEditor` registers the entry for that URI. Claimed once.
   */
  private readonly pendingRevealsByUri = new Map<string, PendingReveal>();
  private transferSequence = 0;
  /** Packages a reload validated before accepting their bytes, so a render need not open them again. */
  private readonly reloadedPackages = new WeakMap<Uint8Array, DocxPackage>();
  private readonly documentState: DocumentStateStore;
  private readonly statusBar = new DocumentStatusBar();
  /** Fires when a viewer reports how many pages it rendered for a document. */
  private readonly renderedEmitter = new vscode.EventEmitter<{ uri: vscode.Uri; pages: number }>();
  public readonly onDidRender = this.renderedEmitter.event;

  public static register(context: vscode.ExtensionContext): DocxEditorProvider {
    const retainContextWhenHidden = readRetainSetting();
    const provider = new DocxEditorProvider(context, retainContextWhenHidden);
    context.subscriptions.push(
      vscode.window.registerCustomEditorProvider(
        DocxEditorProvider.viewType,
        provider,
        {
          supportsMultipleEditorsPerDocument: false,
          webviewOptions: {
            // Off by default. Keeping a hidden tab rendered holds its whole
            // document and DOM in memory for something nobody is looking at,
            // and that grows with every open tab; VS Code's own documentation
            // calls the overhead high. The cost of not keeping it is one
            // re-render on return -- measured at about 190ms for a document of
            // 4,000 paragraphs -- and the reader lands back where they were,
            // because the reading position is restored either way.
            retainContextWhenHidden,
          },
        },
      ),
      provider,
    );
    return provider;
  }

  public constructor(
    private readonly context: vscode.ExtensionContext,
    private readonly retainContextWhenHidden = false,
  ) {
    this.documentState = new DocumentStateStore(context.workspaceState);
  }

  public async openCustomDocument(
    uri: vscode.Uri,
    _openContext: vscode.CustomDocumentOpenContext,
    _token: vscode.CancellationToken,
  ): Promise<DocxDocument> {
    const settings = this.getSettings(uri);
    const name = path.basename(uri.path);
    let data: Uint8Array;
    try {
      data = await this.readDocument(uri);
    } catch (error: unknown) {
      this.pendingRevealsByUri.delete(uri.toString());
      getLog().error(`Opening ${name} failed.`, error);
      throw error;
    }
    getLog().info(`Opened ${name} (${data.byteLength} bytes).`);
    const host = this.createDocumentHost();
    const document = new DocxDocument(uri, data, host);
    if (settings.autoReload) {
      document.startWatching();
    }
    return document;
  }

  public async resolveCustomEditor(
    document: DocxDocument,
    panel: vscode.WebviewPanel,
    _token: vscode.CancellationToken,
  ): Promise<void> {
    panel.webview.options = {
      enableScripts: true,
      localResourceRoots: [
        vscode.Uri.joinPath(this.context.extensionUri, 'dist', 'webview'),
      ],
    };

    const entry: PanelEntry = {
      panel,
      document,
      lifecycle: 'unready',
      disposed: false,
      transferId: 0,
      subscriptions: [],
      pending: [],
      pendingReveal: this.claimPendingReveal(document.uri),
    };
    this.panels.add(entry);
    this.syncPanelFocus(entry);

    // A workspace-wide watcher cannot see standalone documents. Keep their
    // mirrors independent of the preview's autoReload setting as well.
    if (!vscode.workspace.getWorkspaceFolder(document.uri)) {
      entry.subscriptions.push(watchFile(document.uri, () => {
        scheduleMirrorRefresh(document.uri, {
          read: (target) => this.readDocument(target),
          zipValidationOptions: () => zipValidationOptionsFor(this.maxFileSize),
        });
      }, {
        // A deleted document has nothing left to mirror, and a refresh already
        // queued for it must not run against whatever takes its place.
        onDelete: () => cancelMirrorRefresh(document.uri),
      }));
    }

    entry.subscriptions.push(panel.webview.onDidReceiveMessage(
      (rawMessage: unknown) => {
        const message = parseWebviewMessage(rawMessage);
        if (!message) {
          return;
        }
        void this.onMessage(entry, message).catch((error: unknown) => {
          getLog().error('Handling a viewer message for ' + path.basename(document.uri.path) + ' failed.', error);
          void this.notify('error', 'ShowDocx could not complete this operation. See the ShowDocx log for details.');
        });
      },
    ));
    entry.subscriptions.push(panel.onDidChangeViewState(
      ({ webviewPanel }) => {
        this.handleViewStateChange(entry, webviewPanel);
      },
    ));
    entry.subscriptions.push(panel.onDidDispose(() => {
      this.markEntryDisposed(entry);
      this.refreshStatusBar();
    }));
    entry.subscriptions.push(document.onDidChange(
      () => {
        if (this.canReceiveDocument(entry)) {
          void this.deliverDocument(entry, true);
        }
      },
    ));
    entry.subscriptions.push(document.onDidError(
      (error) => {
        getLog().error('Reloading the document failed.', error);
        void this.notify('warning', this.toUserMessage(error));
      },
    ));

    panel.webview.html = this.getHtmlForWebview(panel.webview);
  }

  /** The document in the focused viewer, for commands invoked without a target. */
  public getActiveDocumentUri(): vscode.Uri | undefined {
    return this.getActiveEntry()?.document.uri;
  }

  /**
   * The focused viewer's document, or the most recently visible viewer when
   * focus is in a side panel such as Chat. Hidden or closed tabs are ignored.
   */
  public getLastVisibleDocumentUri(): vscode.Uri | undefined {
    return this.getLastVisibleEntry()?.document.uri;
  }

  public sendToActivePanel(type: SimpleHostCommandType): boolean;
  public sendToActivePanel(
    type: 'search',
    payload?: { readonly query?: string; readonly index?: number },
  ): boolean;
  public sendToActivePanel(
    type: SimpleHostCommandType | 'search',
    payload?: { readonly query?: string; readonly index?: number },
  ): boolean {
    const entry = this.getActiveEntry();
    if (!entry) {
      return false;
    }
    const message: HostToWebviewMessage = type === 'search'
      ? { type, ...payload }
      : { type };
    this.deliverOrQueue(entry, message);
    return true;
  }

  /**
   * Opens in-document search on the targeted document (or the focused viewer)
   * and reveals the requested occurrence once its webview is ready.
   */
  public revealSearchHit(query?: string, target?: SearchRevealTarget): boolean {
    const reveal: PendingReveal = {
      query,
      matchIndex: target?.matchIndex,
      line: target?.line,
    };
    const entry = target?.uri
      ? this.findEntryByUri(target.uri)
      : this.getActiveEntry();
    if (!entry) {
      if (target?.uri) {
        this.pendingRevealsByUri.set(target.uri.toString(), reveal);
        return true;
      }
      return false;
    }
    if (this.canDeliverToWebview(entry)) {
      entry.pendingReveal = undefined;
      void this.postReveal(entry, reveal);
    } else {
      // Single slot per panel: a newer reveal supersedes an older unsent one
      // and survives until the webview becomes ready and receives its document.
      entry.pendingReveal = reveal;
    }
    return true;
  }

  public broadcastSettings(): void {
    for (const entry of this.panels) {
      if (!entry.disposed) {
        // autoReload is resource-scoped: each document gets its own folder's value.
        const settings = this.getSettings(entry.document.uri);
        this.applyAutoReload(entry.document, settings.autoReload);
        if (this.canDeliverToWebview(entry)) {
          void this.postToPanel(entry, {
            type: 'settingsChanged',
            settings,
          });
        }
      }
    }
  }

  /**
   * Starts or stops watching a document that is already open, so the setting
   * means the same for it as for one opened after the change. Turned back on,
   * it catches up on whatever changed while it was off.
   */
  private applyAutoReload(document: DocxDocument, autoReload: boolean): void {
    if (autoReload && !document.watching) {
      document.startWatching();
      void document.reload({ onlyIfChanged: true });
    } else if (!autoReload && document.watching) {
      document.stopWatching();
    }
  }

  public dispose(): void {
    for (const entry of [...this.panels]) {
      this.markEntryDisposed(entry);
    }
    this.panels.clear();
    this.pendingRevealsByUri.clear();
    this.activeEntry = undefined;
    this.lastVisibleEntry = undefined;
    this.statusBar.dispose();
    this.renderedEmitter.dispose();
  }

  /** What the focused document says about itself, for the properties command. */
  public getActiveProperties(): DocumentProperties | undefined {
    return this.getActiveEntry()?.facts?.properties;
  }

  private refreshStatusBar(): void {
    const entry = this.getActiveEntry();
    const facts = entry?.facts;
    if (!entry || !facts || facts.words === undefined) {
      this.statusBar.hide();
      return;
    }
    const stats: DocumentStats = {
      words: facts.words,
      pages: pageCount(entry.renderedPages, facts.properties.pages),
    };
    this.statusBar.update(stats);
  }

  /**
   * Reads what the document says about itself, once per transfer. A failure
   * here is never a reason to stop showing the document, so it leaves the facts
   * unknown.
   *
   * Properties and structure are posted to the webview as soon as they finish
   * so Outline, Comments, and Properties panels never wait on full-text word
   * counting. Both tasks share one package and clear its cache once both settle.
   *
   * The result is tagged with the transfer it was read for. It can finish
   * before the document has arrived — a large one comes in chunks — or after a
   * newer version has been sent, and neither the webview nor this entry may
   * take it for the facts of a document they are not showing.
   */
  private async readFacts(entry: PanelEntry, transferId: number, docx: DocxPackage): Promise<void> {
    try {
      let resolvedDetails: { properties: DocumentProperties; structure: DocumentStructure } | undefined;
      let resolvedWords: number | undefined;

      const detailsTask = Promise.all([
        readDocumentProperties(docx),
        readDocumentStructure(docx),
      ]).then(([properties, structure]) => {
        if (!this.isTransferAlive(entry, transferId)) {
          return;
        }
        resolvedDetails = { properties, structure };
        entry.facts = { properties, structure, words: resolvedWords };
        this.refreshStatusBar();
        // Sent separately and ahead of full-text extraction so sidebars populate promptly.
        void this.postToPanel(entry, {
          type: 'documentDetails',
          transferId,
          properties,
          structure,
        });
      });

      // Counted the way Word counts: footnotes and endnotes in, headers and footers out.
      const wordsTask = extractSearchText(docx, { headersAndFooters: false }).then((text) => {
        if (!this.isTransferAlive(entry, transferId)) {
          return;
        }
        resolvedWords = countWords(text);
        if (resolvedDetails) {
          entry.facts = {
            properties: resolvedDetails.properties,
            structure: resolvedDetails.structure,
            words: resolvedWords,
          };
          this.refreshStatusBar();
        }
      });

      const results = await Promise.allSettled([detailsTask, wordsTask]);
      for (const result of results) {
        if (result.status === 'rejected') {
          getLog().warn(
            `Could not read the properties of ${path.basename(entry.document.uri.path)}.`,
            result.reason,
          );
        }
      }
    } finally {
      // The package stays cached for retries and exports; its decoded text
      // need not stay with it.
      docx.clearCache();
    }
  }

  private disposeEntry(entry: PanelEntry): void {
    for (const subscription of entry.subscriptions) {
      subscription.dispose();
    }
    entry.subscriptions.length = 0;
  }

  private markEntryDisposed(entry: PanelEntry): void {
    entry.disposed = true;
    entry.lifecycle = 'disposed';
    entry.transferId = 0;
    entry.pending.length = 0;
    entry.pendingReveal = undefined;
    this.disposeEntry(entry);
    this.panels.delete(entry);
    if (this.activeEntry === entry) {
      this.activeEntry = this.findActiveEntry();
    }
    if (this.lastVisibleEntry === entry) {
      this.lastVisibleEntry = this.findVisibleEntry();
    }
  }

  private syncPanelFocus(entry: PanelEntry): void {
    if (entry.disposed) {
      return;
    }
    if (entry.panel.active) {
      this.activeEntry = entry;
    }
    if (entry.panel.active || entry.panel.visible) {
      this.lastVisibleEntry = entry;
    }
  }

  private handleViewStateChange(entry: PanelEntry, webviewPanel: vscode.WebviewPanel): void {
    if (entry.disposed) {
      return;
    }
    if (!this.retainContextWhenHidden && !webviewPanel.visible) {
      // VS Code tears down the hidden webview context when retention is off.
      // Reset readiness and invalidate any in-flight transfer so background
      // reloads do not fail and commands queue until the next ready signal.
      entry.lifecycle = 'unready';
      entry.transferId = 0;
    }
    if (webviewPanel.active) {
      this.activeEntry = entry;
    } else if (this.activeEntry === entry) {
      this.activeEntry = this.findActiveEntry();
    }
    if (webviewPanel.active || webviewPanel.visible) {
      this.lastVisibleEntry = entry;
    } else if (this.lastVisibleEntry === entry) {
      this.lastVisibleEntry = this.findVisibleEntry();
    }
    this.refreshStatusBar();
  }

  private findActiveEntry(): PanelEntry | undefined {
    return [...this.panels].find((candidate) => !candidate.disposed && candidate.panel.active);
  }

  private findVisibleEntry(): PanelEntry | undefined {
    return [...this.panels].find((candidate) => !candidate.disposed && candidate.panel.visible);
  }

  private findEntryByUri(uri: vscode.Uri): PanelEntry | undefined {
    const target = uri.toString();
    return [...this.panels].find(
      (candidate) => !candidate.disposed && candidate.document.uri.toString() === target,
    );
  }

  private claimPendingReveal(uri: vscode.Uri): PendingReveal | undefined {
    const key = uri.toString();
    const reveal = this.pendingRevealsByUri.get(key);
    if (reveal) {
      this.pendingRevealsByUri.delete(key);
    }
    return reveal;
  }

  private isWebviewVisibleOrRetained(entry: PanelEntry): boolean {
    return this.retainContextWhenHidden || entry.panel.visible !== false;
  }

  private canDeliverToWebview(entry: PanelEntry): boolean {
    return !entry.disposed
      && entry.lifecycle === 'ready'
      && this.isWebviewVisibleOrRetained(entry);
  }

  private canReceiveDocument(entry: PanelEntry): boolean {
    return !entry.disposed
      && (entry.lifecycle === 'ready' || entry.lifecycle === 'loading')
      && this.isWebviewVisibleOrRetained(entry);
  }

  private isTransferAlive(entry: PanelEntry, transferId: number): boolean {
    if (entry.disposed || entry.transferId !== transferId) {
      return false;
    }
    if (entry.lifecycle === 'unready' || entry.lifecycle === 'disposed') {
      return false;
    }
    return this.isWebviewVisibleOrRetained(entry);
  }

  private deliverOrQueue(entry: PanelEntry, message: HostToWebviewMessage): void {
    if (entry.disposed) {
      return;
    }
    if (this.canDeliverToWebview(entry)) {
      void this.postToPanel(entry, message).then((delivered) => {
        if (!delivered && !entry.disposed) {
          if (!this.retainContextWhenHidden && !entry.panel.visible) {
            entry.lifecycle = 'unready';
            entry.transferId = 0;
          }
          entry.pending.push(message);
        }
      });
    } else {
      // A command can reach a viewer that is still loading or rebuilding after
      // being hidden. Holding the message ensures it is delivered once ready.
      entry.pending.push(message);
    }
  }

  /**
   * Every message to a panel's webview goes through here. A panel that has been
   * disposed has no webview left to post to; posting anyway throws in VS Code,
   * so it is reported as a message that was not delivered.
   */
  private async postToPanel(entry: PanelEntry, message: HostToWebviewMessage): Promise<boolean> {
    if (entry.disposed) {
      return false;
    }
    try {
      return await entry.panel.webview.postMessage(message);
    } catch (error: unknown) {
      if (!entry.disposed) {
        getLog().warn(`Posting to the viewer of ${path.basename(entry.document.uri.path)} failed.`, error);
      }
      return false;
    }
  }

  private async postReveal(entry: PanelEntry, reveal: PendingReveal): Promise<void> {
    const delivered = await this.postToPanel(entry, toSearchMessage(reveal));
    if (!delivered && !entry.disposed && entry.pendingReveal === undefined) {
      if (!this.retainContextWhenHidden && !entry.panel.visible) {
        entry.lifecycle = 'unready';
        entry.transferId = 0;
      }
      entry.pendingReveal = reveal;
    }
  }

  private async flushPending(entry: PanelEntry, transferId: number): Promise<void> {
    if (!this.canDeliverToWebview(entry) || entry.transferId !== transferId) {
      return;
    }
    const pending = entry.pending.splice(0);
    for (let index = 0; index < pending.length; index += 1) {
      const queued = pending[index];
      if (!queued) {
        continue;
      }
      if (!this.canDeliverToWebview(entry) || entry.transferId !== transferId) {
        entry.pending.unshift(...pending.slice(index));
        return;
      }
      const delivered = await this.postToPanel(entry, queued);
      if (!delivered) {
        if (!entry.disposed) {
          entry.pending.unshift(...pending.slice(index));
        }
        return;
      }
    }
    if (!this.canDeliverToWebview(entry) || entry.transferId !== transferId) {
      return;
    }
    const reveal = entry.pendingReveal;
    if (reveal) {
      // Clear before awaiting postMessage so concurrent flushes never send the
      // same reveal twice and a newer reveal arriving mid-await wins.
      entry.pendingReveal = undefined;
      await this.postReveal(entry, reveal);
    }
  }

  private getActiveEntry(): PanelEntry | undefined {
    if (this.activeEntry && !this.activeEntry.disposed && this.activeEntry.panel.active) {
      return this.activeEntry;
    }
    const active = this.findActiveEntry();
    this.activeEntry = active;
    return active;
  }

  private getLastVisibleEntry(): PanelEntry | undefined {
    const active = this.getActiveEntry();
    if (active) {
      return active;
    }
    if (
      this.lastVisibleEntry
      && !this.lastVisibleEntry.disposed
      && this.lastVisibleEntry.panel.visible
    ) {
      return this.lastVisibleEntry;
    }
    const visible = this.findVisibleEntry();
    this.lastVisibleEntry = visible;
    return visible;
  }

  private async onMessage(entry: PanelEntry, message: WebviewToHostMessage): Promise<void> {
    switch (message.type) {
      case 'ready': {
        if (entry.disposed || !this.isWebviewVisibleOrRetained(entry)) {
          return;
        }
        entry.lifecycle = 'loading';
        await this.deliverDocument(entry, false);
        break;
      }
      case 'retry':
        if (entry.disposed || !this.isWebviewVisibleOrRetained(entry)) {
          return;
        }
        if (entry.lifecycle === 'unready') {
          entry.lifecycle = 'loading';
        }
        await this.deliverDocument(entry, true);
        break;
      case 'exportHtml':
        await this.saveHtml(entry.document.uri, message.html);
        break;
      case 'exportMarkdown':
        await this.saveMarkdown(entry.document);
        break;
      case 'copyMarkdown':
        await this.copyToClipboard(entry.document, 'Markdown');
        break;
      case 'copyText':
        await this.copyToClipboard(entry.document, 'plain text');
        break;
      case 'exportPdf':
        await this.exportPdf(entry.document.uri, message.html);
        break;
      case 'documentStats':
        if (
          message.pages > 0
          && message.transferId === entry.transferId
        ) {
          entry.renderedPages = message.pages;
          this.refreshStatusBar();
          this.renderedEmitter.fire({ uri: entry.document.uri, pages: message.pages });
        }
        break;
      case 'copySelection':
        if (message.text !== '') {
          await vscode.env.clipboard.writeText(message.text);
          void vscode.window.setStatusBarMessage(copyStatusMessage(message.kind), 4000);
        }
        break;
      case 'searchWorkspaceFor':
        void vscode.commands.executeCommand('showDocx.searchWorkspace', message.text);
        break;
      case 'requestGoToPage':
        await this.askForPage(entry, message.pages ?? 0);
        break;
      case 'persistState':
        await this.documentState.set(entry.document.uri.toString(), message.state);
        break;
      case 'openExternal':
        await this.openExternal(message.href);
        break;
      case 'error':
        // Reported by the viewer for a failed render, transfer, export or
        // command. The preview may still be showing the document.
        getLog().error(
          `The viewer of ${path.basename(entry.document.uri.path)} reported a failure: ${message.message ?? 'unknown error'}`,
        );
        if (message.detail) {
          getLog().error(message.detail);
        }
        void this.notify(
          'error',
          message.message ?? 'ShowDocx failed to render the document.',
        );
        break;
    }
  }

  private async deliverDocument(entry: PanelEntry, reload: boolean): Promise<void> {
    const sentTransferId = await this.sendDocument(entry, reload);
    if (
      sentTransferId === undefined
      || entry.disposed
      || entry.transferId !== sentTransferId
      || !this.isWebviewVisibleOrRetained(entry)
    ) {
      return;
    }
    if (entry.lifecycle === 'loading') {
      entry.lifecycle = 'ready';
    }
    if (entry.lifecycle === 'ready') {
      await this.flushPending(entry, sentTransferId);
    }
  }

  private createTransferHost(): DocumentTransferHost<PanelEntry> {
    return {
      nextTransferId: () => ++this.transferSequence,
      isTransferAlive: (entry, transferId) => this.isTransferAlive(entry, transferId),
      isWebviewVisibleOrRetained: (entry) => this.isWebviewVisibleOrRetained(entry),
      getReloadedPackage: (data) => this.reloadedPackages.get(data),
      loadPackage: (data) => loadDocxPackage(data, zipValidationOptionsFor(this.maxFileSize)),
      prepareBytes: (data, zip) => makeVisibleDocxBytes(data, zip),
      getSettings: (entry) => this.getSettings(entry.document.uri),
      getSavedState: (entry) => this.documentState.get(entry.document.uri.toString()),
      startReadingFacts: (entry, transferId, zip) => {
        void this.readFacts(entry, transferId, zip);
      },
      postToPanel: (entry, message) => this.postToPanel(entry, message),
      notifyError: (message) => {
        void this.notify('error', message);
      },
      toUserMessage: (error) => this.toUserMessage(error),
      logError: (message, error) => {
        getLog().error(message, error);
      },
    };
  }

  private createExportHost(): DocumentExportHost {
    return {
      getExportLocation: (sourceUri) => this.getExportLocation(sourceUri),
      writeFile: (target, bytes) => vscode.workspace.fs.writeFile(target, bytes),
      exists: (target) => this.exists(target),
      showSaveDialog: (options) => vscode.window.showSaveDialog(options),
      showWarningMessage: (message, options, ...items) => (
        options
          ? vscode.window.showWarningMessage(message, options, ...items)
          : vscode.window.showWarningMessage(message, ...items)
      ),
      showInformationMessage: (message, ...items) => vscode.window.showInformationMessage(message, ...items),
      setStatusBarMessage: (message, hideAfterTimeout) => vscode.window.setStatusBarMessage(message, hideAfterTimeout),
      withProgress: (title, task) => vscode.window.withProgress(
        { location: vscode.ProgressLocation.Window, title },
        task,
      ),
      writeClipboard: (text) => vscode.env.clipboard.writeText(text),
      openExternal: (target) => vscode.env.openExternal(target),
      openFile: (target) => {
        void Promise.resolve(vscode.commands.executeCommand('vscode.open', target)).catch((error: unknown) => {
          getLog().warn(`Opening exported file ${path.basename(target.path)} failed.`, error);
        });
      },
      isUriContained: (target, folder) => isUriContained(target, folder),
      convertToMarkdown: (document) => this.toMarkdown(document),
      convertToPlainText: (document) => this.toPlainText(document),
      notify: (kind, message) => this.notify(kind, message),
      logWarn: (message) => {
        getLog().warn(message);
      },
      logError: (message, error) => {
        getLog().error(message, error);
      },
    };
  }

  private sendDocument(entry: PanelEntry, reload: boolean): Promise<number | undefined> {
    return sendDocumentTransfer(entry, reload, this.createTransferHost());
  }

  protected abortTransfer(entry: PanelEntry, transferId: number, fileName: string): Promise<void> {
    return abortPanelTransfer(entry, transferId, fileName, this.createTransferHost());
  }

  private saveHtml(sourceUri: vscode.Uri, html: string): Promise<void> {
    return saveHtmlExport(
      sourceUri,
      html,
      (uri, contents, options) => this.writeExport(uri, contents, options),
      this.createExportHost(),
    );
  }

  private saveMarkdown(document: DocxDocument): Promise<void> {
    return saveMarkdownExport(
      document,
      (uri, contents, options) => this.writeExport(uri, contents, options),
      this.createExportHost(),
    );
  }

  private writeExport(
    sourceUri: vscode.Uri,
    contents: string,
    options: ExportOptions,
  ): Promise<vscode.Uri | undefined> {
    return writeExportFile(sourceUri, contents, options, this.createExportHost());
  }

  private async exists(uri: vscode.Uri): Promise<boolean> {
    try {
      await vscode.workspace.fs.stat(uri);
      return true;
    } catch {
      return false;
    }
  }

  /**
   * Asks which page to go to. The input belongs to the editor rather than the
   * webview, so it looks and behaves like every other prompt in VS Code.
   */
  private async askForPage(entry: PanelEntry, total: number): Promise<void> {
    if (total <= 0) {
      return;
    }
    const answer = await vscode.window.showInputBox({
      title: 'Go to page',
      prompt: `This document has ${total} page${total === 1 ? '' : 's'}.`,
      validateInput: (value) => {
        const page = Number(value.trim());
        return Number.isInteger(page) && page >= 1 && page <= total
          ? undefined
          : `Enter a page number between 1 and ${total}.`;
      },
    });
    const page = Number((answer ?? '').trim());
    if (Number.isInteger(page) && page >= 1 && !entry.disposed) {
      this.deliverOrQueue(entry, { type: 'goToPage', page });
    }
  }

  private copyToClipboard(
    document: DocxDocument,
    format: 'Markdown' | 'plain text',
  ): Promise<void> {
    return copyDocumentToClipboard(document, format, this.createExportHost());
  }

  /**
   * The Markdown every caller gets: the export, the clipboard and the language
   * model tool all read the same converter, so one document is one answer.
   * Ordered lists are numbered for real here, unlike in a diff, because the
   * numbers are part of what a reader is copying.
   */
  private async toMarkdown(document: DocxDocument): Promise<string> {
    const { text, messages } = await this.withPackage(document, (docx) => convertDocxToText(docx, {
      stableOrderedNumbers: false,
    }));
    this.logConversion(document, messages);
    return text;
  }

  private async toPlainText(document: DocxDocument): Promise<string> {
    const { text, messages } = await this.withPackage(document, (docx) => convertDocxToPlainText(docx));
    this.logConversion(document, messages);
    return text;
  }

  /**
   * Runs `read` on the package a panel already validated for the document's
   * current bytes, or on a newly validated one when no panel has them.
   */
  private async withPackage<T>(document: DocxDocument, read: (docx: DocxPackage) => Promise<T>): Promise<T> {
    const data = document.data;
    const cached = [...this.panels].find((entry) =>
      entry.document === document && entry.validatedData === data && entry.validatedZip !== undefined);
    const docx = cached?.validatedZip ?? await loadDocxPackage(data, zipValidationOptionsFor(this.maxFileSize));
    try {
      return await read(docx);
    } finally {
      docx.clearCache();
    }
  }

  private logConversion(document: DocxDocument, messages: readonly string[]): void {
    const name = path.basename(document.uri.path);
    for (const message of messages) {
      getLog().warn(`${name}: ${message}`);
    }
  }

  private exportPdf(sourceUri: vscode.Uri, html: string): Promise<void> {
    return exportPdfDocument(
      sourceUri,
      html,
      (uri, contents, options) => this.writeExport(uri, contents, options),
      this.createExportHost(),
    );
  }

  private async openExternal(href: string): Promise<void> {
    let uri: vscode.Uri;
    try {
      uri = vscode.Uri.parse(href, true);
    } catch (error: unknown) {
      getLog().warn('Ignored a malformed link from a Word document.', error);
      void this.notify('warning', 'ShowDocx ignored a malformed link in the document.');
      return;
    }
    if (!['https', 'http', 'mailto'].includes(uri.scheme.toLowerCase())) {
      getLog().warn(`Ignored a document link with unsupported scheme "${uri.scheme}".`);
      return;
    }
    // This is the restriction behind the manifest's untrustedWorkspaces:
    // "limited". A document from an untrusted folder must not be able to send
    // the user to a destination it chose.
    if (!vscode.workspace.isTrusted) {
      getLog().warn(`Blocked a ${uri.scheme} link in a restricted workspace.`);
      void vscode.window.showWarningMessage(
        'ShowDocx does not open links from documents in a restricted workspace. Trust this workspace to enable them.',
      );
      return;
    }
    await vscode.env.openExternal(uri);
  }

  private createDocumentHost(): DocxDocumentHost {
    return {
      readFile: (uri) => this.readDocument(uri),
      watch: (uri, onChange) => watchFile(uri, onChange),
      // An editor saving the file can leave it half written for a moment: the
      // signature is there, the rest of the archive is not. Such bytes must not
      // replace the document that is showing, so a reload is only accepted
      // once the whole package has passed the same validation a render needs.
      validate: async (data) => {
        const zip = await loadDocxPackage(data, zipValidationOptionsFor(this.maxFileSize));
        this.reloadedPackages.set(data, zip);
      },
    };
  }

  /** Reads a DOCX under the viewer's own size and signature checks. */
  public readDocument(uri: vscode.Uri): Promise<Uint8Array> {
    return loadValidatedDocx(uri, this.maxFileSize, vscode.workspace.fs);
  }

  /** Resource-scoped, so each workspace folder can choose for its own documents. */
  private getExportLocation(sourceUri: vscode.Uri): ExportLocation {
    return vscode.workspace.getConfiguration('showDocx', sourceUri)
      .get<ExportLocation>('exportLocation', 'ask') === 'alongside'
      ? 'alongside'
      : 'ask';
  }

  public get maxFileSize(): number {
    return this.getSettings().maxFileSizeMb * 1024 * 1024;
  }

  /**
   * The viewer settings, read for `resource` when there is one: autoReload is
   * resource-scoped, the rest are window settings that read the same either way.
   */
  private getSettings(resource?: vscode.Uri): ViewerSettings {
    const configuration = vscode.workspace.getConfiguration('showDocx', resource);
    return {
      defaultMode: configuration.get<RenderMode>('defaultMode', 'visual'),
      defaultZoom: clamp(configuration.get<number>('defaultZoom', 100), 25, 400),
      defaultPageTheme: configuration.get<PageTheme>('defaultPageTheme', 'paper'),
      maxFileSizeMb: clamp(configuration.get<number>('maxFileSizeMb', 100), 1, 500),
      autoReload: configuration.get<boolean>('autoReload', true),
    };
  }

  private getHtmlForWebview(webview: vscode.Webview): string {
    const nonce = getNonce();
    const scriptUri = getWebviewUri(
      webview,
      this.context.extensionUri,
      'dist',
      'webview',
      'main.js',
    );
    const styleUri = getWebviewUri(
      webview,
      this.context.extensionUri,
      'dist',
      'webview',
      'main.css',
    );

    return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src ${webview.cspSource} 'unsafe-inline'; script-src 'nonce-${nonce}'; img-src ${webview.cspSource} data: blob:; font-src ${webview.cspSource} data:; form-action 'none'; base-uri 'none'; object-src 'none';">
  <link rel="stylesheet" href="${styleUri}">
  <title>ShowDocx</title>
</head>
<body>
  <div id="app" class="showdocx-app">
    <header class="showdocx-toolbar" role="toolbar" aria-label="Document viewer controls">
      <div class="toolbar-file">
        <span class="codicon codicon-file" aria-hidden="true"></span>
        <span id="file-name" class="file-name">DOCX document</span>
        <span id="file-size" class="file-size"></span>
      </div>
      <div class="toolbar-group mode-switcher" role="group" aria-label="Rendering mode">
        <button id="mode-visual" class="toolbar-button mode-button" type="button" title="Visual mode" aria-label="Visual" aria-pressed="true">
          <span class="codicon codicon-preview" aria-hidden="true"></span><span>Visual</span>
        </button>
        <button id="mode-text" class="toolbar-button mode-button" type="button" title="Text mode" aria-label="Text" aria-pressed="false">
          <span class="codicon codicon-list-tree" aria-hidden="true"></span><span>Text</span>
        </button>
      </div>
      <div class="toolbar-group view-toggles" role="group" aria-label="View panels">
        <button id="outline-toggle" class="toolbar-button icon-button" type="button" title="Document outline" aria-label="Toggle document outline" aria-expanded="false" aria-controls="outline-sidebar">
          <span class="codicon codicon-list-flat" aria-hidden="true"></span>
        </button>
        <button id="comments-toggle" class="toolbar-button icon-button" type="button" title="Comments and changes" aria-label="Toggle comments and changes" aria-expanded="false" aria-controls="comments-sidebar">
          <span class="codicon codicon-comment-discussion" aria-hidden="true"></span><span id="comment-count" class="badge hidden" aria-hidden="true"></span>
        </button>
        <button id="properties-toggle" class="toolbar-button icon-button" type="button" title="Document properties" aria-label="Toggle document properties" aria-expanded="false" aria-controls="properties-sidebar">
          <span class="codicon codicon-info" aria-hidden="true"></span>
        </button>
        <button id="search-toggle" class="toolbar-button icon-button" type="button" title="Find in document (Ctrl+F)" aria-label="Find in document" aria-expanded="false" aria-controls="search-bar">
          <span class="codicon codicon-search" aria-hidden="true"></span>
        </button>
      </div>
      <div class="toolbar-actions">
        <button id="warnings-button" class="toolbar-button icon-button hidden" type="button" title="Rendering warnings" aria-label="Show rendering warnings" aria-expanded="false" aria-controls="warnings-panel">
          <span class="codicon codicon-warning" aria-hidden="true"></span><span id="warning-count" aria-hidden="true"></span>
        </button>
        <div class="toolbar-group export-controls" role="group" aria-label="Export options">
          <button id="export-button" class="toolbar-button" type="button" title="Export semantic HTML" aria-label="Export HTML">
            <span class="codicon codicon-export" aria-hidden="true"></span><span>HTML</span>
          </button>
          <button id="export-md-button" class="toolbar-button" type="button" title="Export Markdown" aria-label="Export MD">
            <span class="codicon codicon-markdown" aria-hidden="true"></span><span>MD</span>
          </button>
          <button id="export-pdf-button" class="toolbar-button" type="button" title="Save printable HTML and open your browser's print dialog" aria-label="Print / PDF">
            <span class="codicon codicon-file-pdf" aria-hidden="true"></span><span>Print / PDF</span>
          </button>
          <button id="copy-md-button" class="toolbar-button icon-button" type="button" title="Copy the document to the clipboard as Markdown" aria-label="Copy as Markdown">
            <span class="codicon codicon-copy" aria-hidden="true"></span>
          </button>
          <button id="copy-text-button" class="toolbar-button icon-button" type="button" title="Copy the document to the clipboard as plain text" aria-label="Copy as plain text">
            <span class="codicon codicon-symbol-text" aria-hidden="true"></span>
          </button>
        </div>
        <div class="toolbar-right">
          <button id="page-theme-button" class="toolbar-button icon-button" type="button" title="Page theme" aria-label="Page theme">
            <span class="codicon codicon-color-mode" aria-hidden="true"></span>
          </button>
          <button id="page-indicator" class="toolbar-button page-indicator hidden" type="button" title="Go to a page" aria-label="Go to a page">1 / 1</button>
          <button id="fit-button" class="toolbar-button icon-button" type="button" title="Fit the page to the panel" aria-label="Fit the page to the panel">
            <span class="codicon codicon-screen-full" aria-hidden="true"></span>
          </button>
          <div class="toolbar-group zoom-controls" role="group" aria-label="Zoom controls">
            <button id="zoom-out" class="toolbar-button icon-button" type="button" title="Zoom out" aria-label="Zoom out">
              <span class="codicon codicon-zoom-out" aria-hidden="true"></span>
            </button>
            <button id="zoom-reset" class="zoom-value" type="button" title="Reset zoom" aria-label="Zoom 100%, reset zoom">100%</button>
            <button id="zoom-in" class="toolbar-button icon-button" type="button" title="Zoom in" aria-label="Zoom in">
              <span class="codicon codicon-zoom-in" aria-hidden="true"></span>
            </button>
          </div>
        </div>
      </div>
    </header>
    <aside id="warnings-panel" class="warnings-panel hidden" aria-live="polite" tabindex="-1"></aside>
    <div class="showdocx-main-area">
      <div id="search-bar" class="showdocx-search-bar hidden" role="search" aria-label="Find in document">
        <span class="codicon codicon-search search-icon" aria-hidden="true"></span>
        <input id="search-input" type="text" placeholder="Find in document..." aria-label="Find in document" />
        <button id="search-clear" class="toolbar-button icon-button hidden" type="button" title="Clear search" aria-label="Clear search">
          <span class="codicon codicon-clear-all" aria-hidden="true"></span>
        </button>
        <button id="search-case" class="toolbar-button icon-button" type="button" title="Match Case" aria-label="Match Case" aria-pressed="false">
          <span class="codicon codicon-case-sensitive" aria-hidden="true"></span>
        </button>
        <button id="search-whole-word" class="toolbar-button icon-button" type="button" title="Match Whole Word" aria-label="Match Whole Word" aria-pressed="false">
          <span class="codicon codicon-whole-word" aria-hidden="true"></span>
        </button>
        <span id="search-count" class="search-count" role="status" aria-live="polite" aria-atomic="true">0/0</span>
        <button id="search-prev" class="toolbar-button icon-button" type="button" title="Previous match (Shift+Enter / Shift+F3)" aria-label="Previous match">
          <span class="codicon codicon-arrow-up" aria-hidden="true"></span>
        </button>
        <button id="search-next" class="toolbar-button icon-button" type="button" title="Next match (Enter / F3)" aria-label="Next match">
          <span class="codicon codicon-arrow-down" aria-hidden="true"></span>
        </button>
        <button id="search-close" class="toolbar-button icon-button" type="button" title="Close search (Escape)" aria-label="Close search">
          <span class="codicon codicon-close" aria-hidden="true"></span>
        </button>
      </div>
      <aside id="outline-sidebar" class="showdocx-sidebar showdocx-outline hidden" aria-label="Document outline">
        <div class="sidebar-header">
          <span class="sidebar-title"><span class="codicon codicon-list-flat" aria-hidden="true"></span> Outline</span>
          <button id="outline-close" class="toolbar-button icon-button" type="button" title="Close outline" aria-label="Close outline">
            <span class="codicon codicon-close" aria-hidden="true"></span>
          </button>
        </div>
        <nav id="outline-list" class="sidebar-content outline-list" aria-label="Document headings"></nav>
      </aside>
      <aside id="comments-sidebar" class="showdocx-sidebar showdocx-comments hidden" aria-label="Comments and changes">
        <div class="sidebar-header">
          <span class="sidebar-title"><span class="codicon codicon-comment-discussion" aria-hidden="true"></span> Comments</span>
          <button id="comments-close" class="toolbar-button icon-button" type="button" title="Close comments" aria-label="Close comments">
            <span class="codicon codicon-close" aria-hidden="true"></span>
          </button>
        </div>
        <div id="comments-list" class="sidebar-content comments-list"></div>
      </aside>
      <aside id="properties-sidebar" class="showdocx-sidebar showdocx-properties hidden" aria-label="Document properties">
        <div class="sidebar-header">
          <span class="sidebar-title"><span class="codicon codicon-info" aria-hidden="true"></span> Properties</span>
          <button id="properties-close" class="toolbar-button icon-button" type="button" title="Close properties" aria-label="Close properties">
            <span class="codicon codicon-close" aria-hidden="true"></span>
          </button>
        </div>
        <div id="properties-list" class="sidebar-content properties-list"></div>
      </aside>
      <main id="viewport" class="showdocx-viewport" tabindex="-1">
        <div id="loading" class="showdocx-loading" role="status" aria-live="polite">
          <div class="spinner" aria-hidden="true"></div>
          <div id="loading-label">Waiting for document...</div>
          <div id="progress-track" class="progress-track" role="progressbar" aria-label="Loading progress" aria-valuemin="0" aria-valuemax="100" aria-valuenow="0"><div id="progress-bar" class="progress-bar"></div></div>
        </div>
        <section id="error-state" class="showdocx-error hidden" role="alert">
          <span class="codicon codicon-error error-icon" aria-hidden="true"></span>
          <h1>Unable to preview this document</h1>
          <p id="error-message"></p>
          <button id="retry-button" class="primary-button" type="button">Try again</button>
        </section>
        <div id="zoom-frame" class="zoom-frame hidden">
          <div id="zoom-surface" class="zoom-surface">
            <div id="visual-container" class="render-container visual-container"></div>
            <article id="text-container" class="render-container showdocx-text hidden"></article>
          </div>
        </div>
      </main>
    </div>
  </div>
  <div id="context-menu" class="showdocx-context-menu hidden" role="menu" aria-label="Document actions"></div>
  <script nonce="${nonce}" src="${scriptUri}"></script>
</body>
</html>`;
  }

  /**
   * Shows a short notification with a Show Log action. The detail behind it is
   * already in the log channel — never put it in the message itself.
   */
  private async notify(kind: 'error' | 'warning', message: string): Promise<void> {
    const text = `ShowDocx: ${message}`;
    const choice = kind === 'error'
      ? await vscode.window.showErrorMessage(text, 'Show Log')
      : await vscode.window.showWarningMessage(text, 'Show Log');
    if (choice === 'Show Log') {
      getLog().show();
    }
  }

  private toUserMessage(error: unknown): string {
    if (error instanceof DocxFileTooLargeError || error instanceof InvalidDocxError) {
      return error.message;
    }
    if (error instanceof vscode.FileSystemError) {
      return 'The document is unavailable or was removed. The last valid preview is still shown.';
    }
    return 'ShowDocx could not load or process this document. See the ShowDocx log for details.';
  }
}

function toSearchMessage(reveal: PendingReveal): SearchMessage {
  if (typeof reveal.matchIndex === 'number' && Number.isInteger(reveal.matchIndex) && reveal.matchIndex >= 0) {
    return {
      type: 'search',
      query: reveal.query,
      index: reveal.matchIndex,
    };
  }
  return {
    type: 'search',
    query: reveal.query,
  };
}
