import { strict as assert } from 'node:assert';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { runInNewContext } from 'node:vm';
import { describe, it } from 'mocha';
import * as documentTransfer from '../../src/editor/documentTransfer';
import * as protocol from '../../shared/protocol';

interface FakeUri {
  readonly scheme: string;
  readonly path: string;
  readonly fsPath: string;
  with(change: { path: string }): FakeUri;
  toString(): string;
}

interface FakeMessage {
  type: string;
  query?: string;
  index?: number;
  data?: Uint8Array;
  transferId?: number;
  message?: string;
  html?: string;
  text?: string;
  kind?: string;
}

type Listener<T> = (value: T) => void;

class Emitter<T> {
  private readonly listeners = new Set<Listener<T>>();
  public readonly event = (listener: Listener<T>) => {
    this.listeners.add(listener);
    return { dispose: () => { this.listeners.delete(listener); } };
  };
  public fire(value: T): void {
    for (const listener of [...this.listeners]) {
      listener(value);
    }
  }
  public dispose(): void {
    this.listeners.clear();
  }
}

interface FakePanelHarness {
  readonly panel: {
    active: boolean;
    visible: boolean;
    webview: {
      options: unknown;
      html: string;
      cspSource: string;
      asWebviewUri(uri: FakeUri): FakeUri;
      onDidReceiveMessage: (listener: Listener<FakeMessage>) => { dispose(): void };
      postMessage(message: FakeMessage): Promise<boolean>;
    };
    onDidChangeViewState: (listener: Listener<{ webviewPanel: FakePanelHarness['panel'] }>) => { dispose(): void };
    onDidDispose: (listener: Listener<void>) => { dispose(): void };
  };
  readonly sent: FakeMessage[];
  setPostResult(value: boolean): void;
  setViewState(next: { active: boolean; visible: boolean }): void;
  receiveMessage(message: FakeMessage): void;
  disposePanel(): void;
}

interface FakeDocumentHarness {
  readonly document: {
    uri: FakeUri;
    data: Uint8Array;
    watching: boolean;
    startWatching(): void;
    stopWatching(): void;
    reload(): Promise<void>;
    onDidChange: (listener: Listener<void>) => { dispose(): void };
    onDidError: (listener: Listener<Error>) => { dispose(): void };
  };
  fireChange(nextData?: Uint8Array): void;
}

interface ProviderInstance {
  resolveCustomEditor(
    document: FakeDocumentHarness['document'],
    panel: FakePanelHarness['panel'],
    token: unknown,
  ): Promise<void>;
  getActiveDocumentUri(): FakeUri | undefined;
  getLastVisibleDocumentUri(): FakeUri | undefined;
  sendToActivePanel(type: string, payload?: Record<string, unknown>): boolean;
  revealSearchHit(query?: string, target?: { uri?: FakeUri; matchIndex?: number; line?: number }): boolean;
  broadcastSettings(): void;
  dispose(): void;
}

function uri(filePath: string): FakeUri {
  return {
    scheme: 'file',
    path: filePath,
    fsPath: filePath,
    with: (change) => uri(change.path),
    toString: () => `file://${filePath}`,
  };
}

function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>((done) => { resolve = done; });
  return { promise, resolve };
}

async function flushMicrotasks(): Promise<void> {
  await new Promise<void>((resolve) => setTimeout(resolve, 0));
}

function makePanel(initial = { active: true, visible: true }): FakePanelHarness {
  const messageEmitter = new Emitter<FakeMessage>();
  const viewStateEmitter = new Emitter<{ webviewPanel: FakePanelHarness['panel'] }>();
  const disposeEmitter = new Emitter<void>();
  const sent: FakeMessage[] = [];
  let postResult = true;

  const panel: FakePanelHarness['panel'] = {
    active: initial.active,
    visible: initial.visible,
    webview: {
      options: undefined,
      html: '',
      cspSource: 'vscode-webview:',
      asWebviewUri: (value) => value,
      onDidReceiveMessage: messageEmitter.event,
      postMessage: async (message) => {
        sent.push(message);
        return postResult;
      },
    },
    onDidChangeViewState: viewStateEmitter.event,
    onDidDispose: disposeEmitter.event,
  };

  return {
    panel,
    sent,
    setPostResult(value: boolean) {
      postResult = value;
    },
    setViewState(next) {
      panel.active = next.active;
      panel.visible = next.visible;
      viewStateEmitter.fire({ webviewPanel: panel });
    },
    receiveMessage(message) {
      messageEmitter.fire(message);
    },
    disposePanel() {
      panel.active = false;
      panel.visible = false;
      disposeEmitter.fire();
    },
  };
}

function makeDocument(filePath: string, bytes = new Uint8Array([1, 2, 3])): FakeDocumentHarness {
  const changeEmitter = new Emitter<void>();
  const errorEmitter = new Emitter<Error>();
  const document: FakeDocumentHarness['document'] = {
    uri: uri(filePath),
    data: bytes,
    watching: true,
    startWatching() { this.watching = true; },
    stopWatching() { this.watching = false; },
    reload: async () => undefined,
    onDidChange: changeEmitter.event,
    onDidError: errorEmitter.event,
  };
  return {
    document,
    fireChange(nextData?: Uint8Array) {
      if (nextData) {
        document.data = nextData;
      }
      changeEmitter.fire();
    },
  };
}

function createProvider(options: {
  retainContextWhenHidden?: boolean;
  validate?: (data: Uint8Array) => Promise<object>;
  prepare?: (data: Uint8Array, zip: object) => Promise<Uint8Array>;
  extractSearchText?: () => Promise<string>;
  /** A setting's value for a resource, or undefined for its default. */
  setting?: (key: string, resource: FakeUri | undefined) => unknown;
  /** Whether documents are inside a workspace folder. */
  inWorkspace?: boolean;
  /** Whether writing a file stays inside a folder once its links are followed. */
  contained?: (target: FakeUri, folder: FakeUri) => boolean;
} = {}) {
  const errors: string[] = [];
  const warnings: string[] = [];
  const statusUpdates: unknown[] = [];
  const statusBarMessages: string[] = [];
  const clipboardWrites: string[] = [];
  const written: string[] = [];
  const progressTitles: string[] = [];
  const watches: Array<{ uri: FakeUri; onDelete?: () => void }> = [];
  const cancelledMirrors: string[] = [];
  let statusHidden = 0;

  const vscodeMock = {
    EventEmitter: Emitter,
    Uri: {
      joinPath: (base: FakeUri, ...parts: string[]) => uri(path.posix.join(base.path, ...parts)),
    },
    ProgressLocation: { Window: 10 },
    env: {
      clipboard: {
        writeText: async (value: string) => { clipboardWrites.push(value); },
      },
    },
    workspace: {
      getWorkspaceFolder: () => (options.inWorkspace === false ? undefined : { uri: uri('/workspace') }),
      getConfiguration: (_section: string, resource?: FakeUri) => ({
        get: <T>(key: string, fallback: T) => (options.setting?.(key, resource) as T | undefined) ?? fallback,
      }),
      fs: {
        stat: async () => { throw new Error('FileNotFound'); },
        writeFile: async (target: FakeUri) => { written.push(target.path); },
      },
    },
    window: {
      showErrorMessage: async () => undefined,
      showWarningMessage: async (message: string) => { warnings.push(message); return undefined; },
      showInformationMessage: async () => undefined,
      showSaveDialog: async () => undefined,
      setStatusBarMessage: (message: string) => { statusBarMessages.push(message); return { dispose: () => undefined }; },
      withProgress: async <T>(progress: { title: string }, task: () => Promise<T>) => {
        progressTitles.push(progress.title);
        return task();
      },
    },
  };

  const exports = {} as {
    DocxEditorProvider: new (
      context: { extensionUri: FakeUri; workspaceState: { get(): undefined; update(): Promise<void> } },
      retainContextWhenHidden?: boolean,
    ) => ProviderInstance;
  };
  const exporterExports = {} as Record<string, unknown>;
  const exporterDependencies: Record<string, unknown> = {
    'node:crypto': { createHash: () => ({ update: () => ({ digest: () => '' }) }) },
    'node:path': path.posix,
    '../utils/forNotification': { forNotification: (name: string) => name },
    '../../shared/documentExtensions': { stripDocumentExtension: (value: string) => value },
    '../../shared/exportDocument': { AUTO_PRINT_SCRIPT: '', addAutoPrintScript: (html: string) => html },
  };
  runInNewContext(readFileSync(path.resolve(__dirname, '..', '..', 'src', 'editor', 'documentExporter.js'), 'utf8'), {
    exports: exporterExports,
    require: (name: string) => exporterDependencies[name] ?? {},
    TextEncoder,
    Promise,
  });

  const dependencies: Record<string, unknown> = {
    'node:crypto': { createHash: () => ({ update: () => ({ digest: () => '' }) }) },
    'node:path': path.posix,
    vscode: vscodeMock,
    './docxLoader': {
      loadDocxPackage: async (data: Uint8Array) => Object.assign(
        await (options.validate ?? (async () => ({ data })))(data),
        { clearCache: () => undefined },
      ),
      zipValidationOptionsFor: () => ({}),
    },
    './documentState': {
      DocumentStateStore: class {
        public get() { return undefined; }
        public async set() { return undefined; }
      },
    },
    './log': {
      getLog: () => ({
        info: () => undefined,
        warn: () => undefined,
        error: (message: string) => { errors.push(message); },
        show: () => undefined,
      }),
    },
    './mirror/markdownMirror': {
      scheduleMirrorRefresh: () => undefined,
      cancelMirrorRefresh: (source: FakeUri) => { cancelledMirrors.push(source.path); },
    },
    './utils/uriContainment': {
      isUriContained: async (target: FakeUri, folder: FakeUri) => options.contained?.(target, folder) ?? true,
    },
    './utils/forNotification': { forNotification: (name: string) => name },
    './statusBar': {
      DocumentStatusBar: class {
        public update(stats: unknown) { statusUpdates.push(stats); }
        public hide() { statusHidden += 1; }
        public dispose() { return undefined; }
      },
    },
    './text/docxText': {
      makeVisibleDocxBytes: options.prepare ?? (async (data: Uint8Array) => data),
      convertDocxToText: async () => ({ text: '# Converted', messages: [] }),
    },
    './text/documentFacts': {
      countWords: () => 10,
      pageCount: (rendered?: number, declared?: number) => rendered ?? declared,
      readDocumentProperties: async () => ({}),
    },
    './text/documentStructure': {
      readDocumentStructure: async () => ({
        headingStyles: [], comments: [], commentOrder: [], revisions: [],
      }),
    },
    './text/searchText': { extractSearchText: options.extractSearchText ?? (async () => 'sample text') },
    '../shared/format': { clamp: (value: number, min: number, max: number) => Math.min(max, Math.max(min, value)) },
    '../shared/protocol': protocol,
    './editor/documentExporter': exporterExports,
    './editor/documentTransfer': documentTransfer,
    './utils/getNonce': { getNonce: () => 'nonce' },
    './utils/getWebviewUri': { getWebviewUri: (_w: unknown, base: FakeUri) => base },
    './watchFile': {
      watchFile: (target: FakeUri, _onChange: () => void, watchOptions?: { onDelete?: () => void }) => {
        watches.push({ uri: target, onDelete: watchOptions?.onDelete });
        return { dispose: () => undefined };
      },
    },
  };

  runInNewContext(readFileSync(path.resolve(__dirname, '..', '..', 'src', 'docxEditorProvider.js'), 'utf8'), {
    exports,
    require: (name: string) => dependencies[name] ?? {},
    Uint8Array,
    Promise,
    TextEncoder,
  });

  const provider = new exports.DocxEditorProvider(
    {
      extensionUri: uri('/ext'),
      workspaceState: { get: () => undefined, update: async () => undefined },
    },
    options.retainContextWhenHidden ?? false,
  );
  return {
    provider,
    errors,
    warnings,
    written,
    progressTitles,
    watches,
    cancelledMirrors,
    statusUpdates,
    statusBarMessages,
    clipboardWrites,
    getStatusHidden: () => statusHidden,
  };
}

/** The provider's private side, which a few of these tests reach into. */
interface ProviderInternals {
  readonly panels: Set<{ transferId: number; disposed: boolean }>;
  abortTransfer(entry: unknown, transferId: number, fileName: string): Promise<void>;
  createDocumentHost(): { validate(data: Uint8Array): Promise<void> };
}

function internals(provider: ProviderInstance): ProviderInternals {
  return provider as unknown as ProviderInternals;
}

describe('DocxEditorProvider webview lifecycle and reveal state', () => {
  it('resets readiness when hidden without retention, skips background reloads, and delivers pending reveal once when ready again', async () => {
    const { provider, errors } = createProvider({ retainContextWhenHidden: false });
    const doc = makeDocument('/workspace/spec.docx', new Uint8Array([1]));
    const harness = makePanel({ active: true, visible: true });

    await provider.resolveCustomEditor(doc.document, harness.panel, {});
    harness.receiveMessage({ type: 'ready' });
    await flushMicrotasks();
    assert.equal(harness.sent.filter((message) => message.type === 'document').length, 1);

    // Hide the tab (user switches to another editor).
    harness.setViewState({ active: false, visible: false });
    assert.equal(provider.getActiveDocumentUri(), undefined);
    assert.equal(provider.getLastVisibleDocumentUri(), undefined);

    // Background file change and settings broadcast must not post to the hidden webview.
    const sentBeforeHiddenChange = harness.sent.length;
    doc.fireChange(new Uint8Array([2]));
    provider.broadcastSettings();
    await flushMicrotasks();
    assert.equal(harness.sent.length, sentBeforeHiddenChange);
    assert.deepEqual(errors, []);

    // Workspace search re-opens this tab: view becomes visible/active, but the
    // recreated webview has not posted `ready` yet.
    harness.setViewState({ active: true, visible: true });
    assert.equal(
      provider.revealSearchHit('clause', { uri: doc.document.uri, matchIndex: 3, line: 14 }),
      true,
    );
    await flushMicrotasks();
    assert.equal(
      harness.sent.filter((message) => message.type === 'search').length,
      0,
      'must not post search before recreated webview signals ready',
    );

    // Recreated webview becomes ready: latest bytes first, then pending reveal once.
    harness.receiveMessage({ type: 'ready' });
    await flushMicrotasks();

    const docMessages = harness.sent.filter((message) => message.type === 'document');
    const searchMessages = harness.sent.filter((message) => message.type === 'search');
    assert.equal(docMessages.length, 2);
    assert.deepEqual([...(docMessages[1]?.data ?? [])], [2]);
    assert.deepEqual(
      searchMessages.map((message) => ({ type: message.type, query: message.query, index: message.index })),
      [{ type: 'search', query: 'clause', index: 3 }],
    );
    assert.ok(
      harness.sent.lastIndexOf(docMessages[1]!) < harness.sent.lastIndexOf(searchMessages[0]!),
      'document must arrive before queued search reveal',
    );

    // A later ready signal must not replay the already delivered reveal.
    harness.receiveMessage({ type: 'ready' });
    await flushMicrotasks();
    assert.equal(harness.sent.filter((message) => message.type === 'search').length, 1);
  });

  it('keeps hidden tabs ready when retainContextWhenHidden is enabled', async () => {
    const { provider } = createProvider({ retainContextWhenHidden: true });
    const doc = makeDocument('/workspace/retained.docx', new Uint8Array([1]));
    const harness = makePanel({ active: true, visible: true });

    await provider.resolveCustomEditor(doc.document, harness.panel, {});
    harness.receiveMessage({ type: 'ready' });
    await flushMicrotasks();

    harness.setViewState({ active: false, visible: false });
    doc.fireChange(new Uint8Array([2]));
    await flushMicrotasks();

    const docMessages = harness.sent.filter((message) => message.type === 'document');
    assert.equal(docMessages.length, 2);
    assert.deepEqual([...(docMessages[1]?.data ?? [])], [2]);
  });

  it('enforces panel.active for active queries while allowing last-visible fallback only for open visible panels', async () => {
    const { provider } = createProvider();
    const firstDoc = makeDocument('/workspace/first.docx');
    const secondDoc = makeDocument('/workspace/second.docx');
    const first = makePanel({ active: true, visible: true });
    const second = makePanel({ active: false, visible: true });

    await provider.resolveCustomEditor(firstDoc.document, first.panel, {});
    await provider.resolveCustomEditor(secondDoc.document, second.panel, {});

    assert.equal(provider.getActiveDocumentUri()?.path, '/workspace/first.docx');
    assert.equal(provider.getLastVisibleDocumentUri()?.path, '/workspace/first.docx');

    // Focus moves to a non-DOCX editor or Chat panel while the DOCX stays visible.
    first.setViewState({ active: false, visible: true });
    assert.equal(provider.getActiveDocumentUri(), undefined);
    assert.equal(provider.sendToActivePanel('zoomIn'), false);
    assert.equal(provider.getLastVisibleDocumentUri()?.path, '/workspace/first.docx');

    // Hiding the first panel falls back to the other still-visible DOCX panel.
    first.setViewState({ active: false, visible: false });
    assert.equal(provider.getLastVisibleDocumentUri()?.path, '/workspace/second.docx');

    // Disposing the remaining visible panel clears both active and last-visible.
    second.disposePanel();
    assert.equal(provider.getActiveDocumentUri(), undefined);
    assert.equal(provider.getLastVisibleDocumentUri(), undefined);
  });

  it('queues reveals arriving mid-transfer, keeps only the latest, and preserves pending reveal if hidden mid-transfer', async () => {
    const started = deferred<void>();
    let release = deferred<void>();
    let calls = 0;

    const { provider, errors } = createProvider({
      retainContextWhenHidden: false,
      validate: async (data) => {
        calls += 1;
        if (calls === 1) {
          started.resolve();
          await release.promise;
        }
        return { data };
      },
    });
    const doc = makeDocument('/workspace/slow.docx', new Uint8Array([9]));
    const harness = makePanel({ active: true, visible: true });

    await provider.resolveCustomEditor(doc.document, harness.panel, {});
    harness.receiveMessage({ type: 'ready' });
    await started.promise;

    // Two reveals arrive while the initial document transfer is still validating.
    provider.revealSearchHit('first', { uri: doc.document.uri, matchIndex: 0 });
    provider.revealSearchHit('second', { uri: doc.document.uri, matchIndex: 4 });
    await flushMicrotasks();
    assert.equal(harness.sent.filter((message) => message.type === 'search').length, 0);

    // Tab hides before validation finishes: transfer cancels cleanly without
    // logging a transfer error, and the pending reveal is preserved.
    harness.setViewState({ active: false, visible: false });
    release.resolve();
    await flushMicrotasks();
    assert.deepEqual(errors, []);
    assert.equal(harness.sent.filter((message) => message.type === 'hostError').length, 0);
    assert.equal(harness.sent.filter((message) => message.type === 'search').length, 0);

    // Tab becomes visible again and webview finishes booting.
    harness.setViewState({ active: true, visible: true });
    release = deferred<void>();
    harness.receiveMessage({ type: 'ready' });
    await flushMicrotasks();

    assert.deepEqual(
      harness.sent
        .filter((message) => message.type === 'search')
        .map((message) => ({ type: message.type, query: message.query, index: message.index })),
      [{ type: 'search', query: 'second', index: 4 }],
    );
  });

  it('claims a reveal queued before resolveCustomEditor and prevents duplicate delivery across concurrent ready messages', async () => {
    const firstStarted = deferred<void>();
    const releaseFirst = deferred<void>();
    let calls = 0;

    const { provider } = createProvider({
      retainContextWhenHidden: false,
      validate: async (data) => {
        calls += 1;
        if (calls === 1) {
          firstStarted.resolve();
          await releaseFirst.promise;
        }
        return { data };
      },
    });
    const doc = makeDocument('/workspace/early.docx', new Uint8Array([5]));
    const harness = makePanel({ active: true, visible: true });

    // Reveal arrives before resolveCustomEditor registers the entry.
    assert.equal(
      provider.revealSearchHit('target', { uri: doc.document.uri, matchIndex: 2, line: 8 }),
      true,
    );
    await provider.resolveCustomEditor(doc.document, harness.panel, {});

    // Two ready messages overlap: only the winning transfer may flush the reveal.
    harness.receiveMessage({ type: 'ready' });
    await firstStarted.promise;
    harness.receiveMessage({ type: 'ready' });
    await flushMicrotasks();
    releaseFirst.resolve();
    await flushMicrotasks();

    assert.deepEqual(
      harness.sent
        .filter((message) => message.type === 'search')
        .map((message) => ({ type: message.type, query: message.query, index: message.index })),
      [{ type: 'search', query: 'target', index: 2 }],
    );
  });

  it('posts nothing to a panel once it has been disposed', async () => {
    const started = deferred<void>();
    const release = deferred<void>();
    const { provider } = createProvider({
      validate: async (data) => {
        started.resolve();
        await release.promise;
        return { data };
      },
    });
    const doc = makeDocument('/workspace/closing.docx');
    const harness = makePanel();
    await provider.resolveCustomEditor(doc.document, harness.panel, {});
    harness.receiveMessage({ type: 'ready' });
    await started.promise;

    harness.disposePanel();
    const sentBeforeDispose = harness.sent.length;
    provider.revealSearchHit('late', { uri: doc.document.uri });
    provider.broadcastSettings();
    release.resolve();
    await flushMicrotasks();

    assert.equal(harness.sent.length, sentBeforeDispose);
  });

  it('does not let a failed delivery of an older transfer abort the current one', async () => {
    const { provider, errors } = createProvider();
    const doc = makeDocument('/workspace/current.docx');
    const harness = makePanel();
    await provider.resolveCustomEditor(doc.document, harness.panel, {});
    harness.receiveMessage({ type: 'ready' });
    await flushMicrotasks();
    const [entry] = internals(provider).panels;
    assert.ok(entry);
    const current = entry.transferId;
    assert.ok(current > 0);

    await internals(provider).abortTransfer(entry, current - 1, 'current.docx');

    assert.equal(entry.transferId, current);
    assert.equal(harness.sent.filter((message) => message.type === 'hostError').length, 0);
    assert.deepEqual(errors, []);
  });

  it('opens a reloaded package once: validating it before acceptance is the render\'s validation', async () => {
    let opened = 0;
    const { provider } = createProvider({
      validate: async (data) => {
        opened += 1;
        if (data[0] === 0) {
          throw new Error('end of central directory not found');
        }
        return { data };
      },
    });
    const doc = makeDocument('/workspace/reloaded.docx', new Uint8Array([1]));
    const harness = makePanel();
    await provider.resolveCustomEditor(doc.document, harness.panel, {});
    harness.receiveMessage({ type: 'ready' });
    await flushMicrotasks();
    assert.equal(opened, 1);

    const host = internals(provider).createDocumentHost();
    await assert.rejects(host.validate(new Uint8Array([0])), /central directory/);
    const next = new Uint8Array([2]);
    await host.validate(next);
    assert.equal(opened, 3);
    doc.fireChange(next);
    await flushMicrotasks();

    const documents = harness.sent.filter((message) => message.type === 'document');
    assert.deepEqual(documents.map((message) => [...(message.data ?? [])]), [[1], [2]]);
    assert.equal(opened, 3, 'the render reused the package the reload validated');
  });

  it('reads exportLocation for the document and refuses an alongside target that links out of its folder', async () => {
    for (const contained of [false, true]) {
      const { provider, written, warnings } = createProvider({
        setting: (key, resource) => (
          key === 'exportLocation' && resource?.path === '/workspace/linked.docx' ? 'alongside' : undefined
        ),
        contained: () => contained,
      });
      const doc = makeDocument('/workspace/linked.docx');
      const harness = makePanel();
      await provider.resolveCustomEditor(doc.document, harness.panel, {});

      harness.receiveMessage({ type: 'exportHtml', html: '<p>exported</p>' });
      await flushMicrotasks();

      if (contained) {
        assert.deepEqual(written, ['/workspace/linked.docx.html']);
        assert.deepEqual(warnings, []);
      } else {
        assert.deepEqual(written, []);
        assert.equal(warnings.length, 1);
        assert.match(warnings[0] ?? '', /leads outside its folder/);
      }
    }
  });

  it('shows progress while converting a document for a Markdown export', async () => {
    const { provider, progressTitles } = createProvider();
    const doc = makeDocument('/workspace/long.docx');
    const harness = makePanel();
    await provider.resolveCustomEditor(doc.document, harness.panel, {});

    harness.receiveMessage({ type: 'exportMarkdown' });
    await flushMicrotasks();

    assert.deepEqual(progressTitles, ['ShowDocx: converting long.docx to Markdown...']);
  });

  it('cancels a standalone document\'s mirror refresh when the document is deleted', async () => {
    const { provider, watches, cancelledMirrors } = createProvider({ inWorkspace: false });
    const doc = makeDocument('/elsewhere/standalone.docx');
    await provider.resolveCustomEditor(doc.document, makePanel().panel, {});

    assert.equal(watches.length, 1);
    assert.equal(watches[0]?.uri.path, '/elsewhere/standalone.docx');
    watches[0]?.onDelete?.();

    assert.deepEqual(cancelledMirrors, ['/elsewhere/standalone.docx']);
  });

  it('posts documentDetails without waiting for extractSearchText to finish (O47)', async () => {
    const releaseText = deferred<string>();
    const { provider, statusUpdates } = createProvider({
      extractSearchText: () => releaseText.promise,
    });
    const doc = makeDocument('/workspace/big.docx');
    const harness = makePanel();
    await provider.resolveCustomEditor(doc.document, harness.panel, {});

    harness.receiveMessage({ type: 'ready' });
    await flushMicrotasks();

    // Properties and structure arrive before slow full-text extraction resolves.
    assert.equal(harness.sent.filter((message) => message.type === 'documentDetails').length, 1);
    assert.equal(statusUpdates.length, 0);

    releaseText.resolve('word one two');
    await flushMicrotasks();
    assert.equal(statusUpdates.length, 1);
  });

  it('labels clipboard status messages accurately for selection, links, tables, and comments (O48)', async () => {
    const { provider, statusBarMessages, clipboardWrites } = createProvider();
    const doc = makeDocument('/workspace/report.docx');
    const harness = makePanel();
    await provider.resolveCustomEditor(doc.document, harness.panel, {});

    harness.receiveMessage({ type: 'copySelection', text: 'plain', kind: 'selection' });
    harness.receiveMessage({ type: 'copySelection', text: 'https://example.com', kind: 'link' });
    harness.receiveMessage({ type: 'copySelection', text: '| A |\n| --- |\n', kind: 'table-markdown' });
    harness.receiveMessage({ type: 'copySelection', text: 'A\tB\n', kind: 'table-tsv' });
    harness.receiveMessage({ type: 'copySelection', text: '- Comment', kind: 'comments' });
    harness.receiveMessage({ type: 'copySelection', text: 'fallback', kind: 'unexpected-custom' });
    await flushMicrotasks();

    assert.equal(clipboardWrites.length, 6);
    assert.deepEqual(statusBarMessages, [
      'ShowDocx copied the selection.',
      'ShowDocx copied the link address.',
      'ShowDocx copied the table as Markdown.',
      'ShowDocx copied the table as TSV.',
      'ShowDocx copied comments and changes as Markdown.',
      'ShowDocx copied the selection.',
    ]);
  });
});
