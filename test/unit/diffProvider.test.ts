import { strict as assert } from 'node:assert';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { runInNewContext } from 'node:vm';
import { describe, it } from 'mocha';
import { isDocumentPath } from '../../shared/documentExtensions';
import { disambiguateDiffLabels, isSameFilePath, sanitizeDiffUriLabel } from '../../src/diff/diffLabels';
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
  formatCommitQuickPick,
  gitAccessDenialMessage,
} from '../../src/diff/git';
import type { RepositoryLocation } from '../../src/diff/git';
import { DocxFileTooLargeError } from '../../src/errors';
import { forNotification } from '../../src/utils/forNotification';

interface FakeUri {
  readonly scheme: string;
  readonly path: string;
  readonly fsPath: string;
  readonly query: string;
  toString(): string;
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

interface FakeCancellationToken {
  isCancellationRequested: boolean;
  onCancellationRequested(listener: Listener<void>): { dispose(): void };
}

function makeToken(initiallyCancelled = false): {
  readonly token: FakeCancellationToken;
  cancel(): void;
} {
  const emitter = new Emitter<void>();
  const token: FakeCancellationToken = {
    isCancellationRequested: initiallyCancelled,
    onCancellationRequested: emitter.event,
  };
  return {
    token,
    cancel() {
      token.isCancellationRequested = true;
      emitter.fire();
    },
  };
}

class MockUri implements FakeUri {
  public readonly fsPath: string;
  public constructor(
    public readonly scheme: string,
    private readonly authority: string,
    public readonly path: string,
    public readonly query: string = '',
  ) {
    this.fsPath = path;
  }

  public toString(): string {
    const querySuffix = this.query ? `?${this.query}` : '';
    return `${this.scheme}:${this.authority}${this.path}${querySuffix}`;
  }

  public static file(filePath: string): MockUri {
    return new MockUri('file', '//', filePath, '');
  }

  public static from(components: {
    readonly scheme: string;
    readonly path?: string;
    readonly query?: string;
  }): MockUri {
    const authority = components.scheme === 'file' ? '//' : '';
    return new MockUri(components.scheme, authority, components.path ?? '', components.query ?? '');
  }

  public static parse(value: string, strict?: boolean): MockUri {
    const match = /^([a-z][a-z0-9+.-]*):(\/\/[^/?#]*)?([^?#]*)(?:\?([^#]*))?$/i.exec(value);
    if (!match) {
      if (strict) {
        throw new Error(`Invalid URI: ${value}`);
      }
      return new MockUri('file', '//', value, '');
    }
    return new MockUri(match[1] ?? '', match[2] ?? '', match[3] ?? '', match[4] ?? '');
  }
}

interface DiffProviderModule {
  DIFF_SCHEME: string;
  WORKING_TREE: string;
  isComparableDocx(uri: FakeUri | undefined): boolean;
  documentUriOf(argument: unknown): FakeUri | undefined;
  encodeDiffUri(
    source: FakeUri,
    ref: string | undefined,
    commitPath?: string,
    customLabel?: string,
  ): FakeUri;
  decodeDiffUri(uri: FakeUri): {
    readonly uri: FakeUri;
    readonly ref: string | undefined;
    readonly path?: string;
  } | undefined;
  DocxDiffContentProvider: new (host: {
    readWorkingTree(uri: FakeUri): Promise<Uint8Array>;
    checkWorkingTree?(uri: FakeUri): Promise<void>;
    readAtRef(
      uri: FakeUri,
      ref: string,
      commitPath?: string,
      signal?: AbortSignal,
      location?: RepositoryLocation,
    ): Promise<Uint8Array>;
    watch(uri: FakeUri, onChange: () => void): { dispose(): void };
    zipValidationOptions?(): Record<string, unknown>;
  }) => DiffProviderInstance;
}

interface DiffProviderInstance {
  preflightRevision(
    uri: FakeUri,
    signal?: AbortSignal,
    location?: RepositoryLocation,
  ): Promise<void>;
  preflightWorkingTree(uri: FakeUri): Promise<void>;
  clearPreflight(uri: FakeUri): void;
  provideTextDocumentContent(uri: FakeUri, token: FakeCancellationToken): Promise<string>;
  refresh(uri: FakeUri): void;
  dispose(): void;
}

interface CompareModule {
  HEAD: string;
  COMPARE_SELECTION_CONTEXT: string;
  CompareSelection: new () => {
    readonly current: FakeUri | undefined;
    select(target: FakeUri | undefined): Promise<void>;
    compareWith(target: FakeUri | undefined, provider: DiffProviderInstance): Promise<void>;
    clear(): void;
    dispose(): void;
  };
  readDocxAtRef(
    uri: FakeUri,
    ref: string,
    maxBytes?: number,
    commitPath?: string,
    signal?: AbortSignal,
    location?: RepositoryLocation,
  ): Promise<Uint8Array>;
  compareWithHead(target: FakeUri | undefined, provider: DiffProviderInstance): Promise<void>;
  compareDocuments(
    leftTarget: FakeUri,
    rightTarget: FakeUri,
    provider: DiffProviderInstance,
  ): Promise<void>;
}

function loadDiffHarness(options: {
  convertDocxToText?: (
    data: Uint8Array,
    textOptions?: Record<string, unknown>,
  ) => Promise<{ text: string; messages: string[] }>;
  locateInRepository?: (filePath: string) => Promise<RepositoryLocation>;
  refExists?: () => Promise<boolean>;
  findHeadPath?: () => Promise<string | undefined>;
  readFileAtRef?: (
    root: string,
    relativePath: string,
    ref: string,
    run: unknown,
    maxBytes?: number,
  ) => Promise<Uint8Array>;
  isTrusted?: boolean;
  workspaceFolderPath?: string;
} = {}) {
  const closeDocumentEmitter = new Emitter<{ readonly uri: FakeUri }>();
  const warnings: string[] = [];
  const executedCommands: Array<{ readonly command: string; readonly args: readonly unknown[] }> = [];
  let locateCalls = 0;

  const vscodeMock = {
    EventEmitter: Emitter,
    Uri: MockUri,
    workspace: {
      isTrusted: options.isTrusted ?? true,
      getWorkspaceFolder: () => (
        options.workspaceFolderPath !== undefined
          ? { uri: MockUri.file(options.workspaceFolderPath) }
          : { uri: MockUri.file('/workspace') }
      ),
      getConfiguration: () => ({
        inspect: () => undefined,
        get: () => undefined,
      }),
      onDidCloseTextDocument: closeDocumentEmitter.event,
    },
    extensions: {
      getExtension: () => undefined,
    },
    ProgressLocation: { Window: 10 },
    window: {
      showWarningMessage: async (message: string) => {
        warnings.push(message);
        return undefined;
      },
      withProgress: async <T>(_options: unknown, task: () => Promise<T>) => task(),
      setStatusBarMessage: () => ({ dispose: () => undefined }),
    },
    commands: {
      executeCommand: async (command: string, ...args: unknown[]) => {
        executedCommands.push({ command, args });
        return undefined;
      },
    },
  };

  const logStub = {
    getLog: () => ({
      info: () => undefined,
      warn: () => undefined,
      error: () => undefined,
      show: () => undefined,
    }),
  };

  const diffProviderExports = {} as DiffProviderModule;
  const diffProviderDeps: Record<string, unknown> = {
    'node:path': path.posix,
    vscode: vscodeMock,
    '../../shared/documentExtensions': { isDocumentPath },
    '../text/docxText': {
      convertDocxToText: options.convertDocxToText
        ?? (async () => ({ text: 'Converted text\n', messages: [] })),
    },
    '../log': logStub,
    './diffLabels': { sanitizeDiffUriLabel },
    './git': { GitAbortedError, GitAccessDeniedError },
  };

  runInNewContext(
    readFileSync(path.resolve(__dirname, '..', '..', 'src', 'diff', 'diffProvider.js'), 'utf8'),
    {
      exports: diffProviderExports,
      require: (name: string) => diffProviderDeps[name] ?? {},
      AbortController,
      Uint8Array,
      Promise,
      Map,
      Set,
      Error,
      decodeURIComponent,
      encodeURIComponent,
    },
  );

  const compareExports = {} as CompareModule;
  const compareDeps: Record<string, unknown> = {
    'node:path': path.posix,
    vscode: vscodeMock,
    './diffLabels': { disambiguateDiffLabels, isSameFilePath },
    './diffProvider': diffProviderExports,
    '../errors': { DocxFileTooLargeError },
    '../log': logStub,
    '../utils/forNotification': { forNotification },
    './git': {
      EmptyRepositoryError,
      GitAbortedError,
      GitAccessDeniedError,
      GitOutputTooLargeError,
      GitTimeoutError,
      GitUnavailableError,
      NotInRepositoryError,
      RevisionNotFoundError,
      checkGitAccess,
      formatCommitQuickPick,
      gitAccessDenialMessage,
      resolveGitExecutable: () => '/usr/bin/git',
      createGitRunner: () => async () => ({ code: 0, stdout: new Uint8Array(), stderr: '' }),
      locateInRepository: async (filePath: string) => {
        locateCalls += 1;
        if (options.locateInRepository) {
          return options.locateInRepository(filePath);
        }
        return { root: '/workspace', relativePath: path.posix.relative('/workspace', filePath) };
      },
      refExists: options.refExists ?? (async () => true),
      findHeadPath: options.findHeadPath ?? (async () => undefined),
      listFileCommits: async () => [],
      readFileAtRef: options.readFileAtRef ?? (async () => new Uint8Array([0x50, 0x4b, 0x03, 0x04])),
    },
  };

  runInNewContext(
    readFileSync(path.resolve(__dirname, '..', '..', 'src', 'diff', 'compareWithHead.js'), 'utf8'),
    {
      exports: compareExports,
      require: (name: string) => compareDeps[name] ?? {},
      AbortController,
      Uint8Array,
      Promise,
      Map,
      Set,
      Error,
      decodeURIComponent,
      encodeURIComponent,
    },
  );

  return {
    diffProvider: diffProviderExports,
    compare: compareExports,
    warnings,
    executedCommands,
    getLocateCalls: () => locateCalls,
    fireCloseDocument: (uri: FakeUri) => closeDocumentEmitter.fire({ uri }),
  };
}

describe('DiffProvider: URI encoding, decoding and validation', () => {
  it('returns undefined instead of throwing URIError on malformed percent-encoding', () => {
    const { diffProvider } = loadDiffHarness();
    const malformedSource = MockUri.from({
      scheme: diffProvider.DIFF_SCHEME,
      path: '/bad.md',
      query: 'ref=HEAD&source=%E0%A4%A',
    });
    const malformedRef = MockUri.from({
      scheme: diffProvider.DIFF_SCHEME,
      path: '/bad.md',
      query: 'ref=%ZZ&source=file%3A%2F%2F%2Fworkspace%2Fspec.docx',
    });

    assert.equal(diffProvider.decodeDiffUri(malformedSource), undefined);
    assert.equal(diffProvider.decodeDiffUri(malformedRef), undefined);
  });

  it('sanitizes slashes in labels and branch refs so virtual URIs keep a single path segment', () => {
    const { diffProvider } = loadDiffHarness();
    const doc = MockUri.file('/workspace/v1/docs/spec.docx');

    const custom = diffProvider.encodeDiffUri(doc, undefined, undefined, 'spec.docx (v1/docs)');
    const branch = diffProvider.encodeDiffUri(doc, 'origin/main');

    assert.equal(custom.path, '/spec.docx (v1›docs).md');
    assert.equal(branch.path, '/spec.docx (origin›main).md');
    assert.equal(diffProvider.decodeDiffUri(custom)?.uri.toString(), doc.toString());
    assert.equal(diffProvider.decodeDiffUri(branch)?.ref, 'origin/main');
  });

  it('refuses non-document extensions, self-referential diff URIs and non-file git schemes before calling the host', async () => {
    const { diffProvider } = loadDiffHarness();
    let workingReads = 0;
    let gitReads = 0;
    const provider = new diffProvider.DocxDiffContentProvider({
      readWorkingTree: async () => {
        workingReads += 1;
        return new Uint8Array();
      },
      readAtRef: async () => {
        gitReads += 1;
        return new Uint8Array();
      },
      watch: () => ({ dispose: () => undefined }),
    });

    const nonDocWorking = diffProvider.encodeDiffUri(MockUri.file('/workspace/secret.txt'), undefined);
    const nonDocGit = diffProvider.encodeDiffUri(MockUri.file('/workspace/secret.txt'), 'HEAD');
    const nestedDiff = diffProvider.encodeDiffUri(
      MockUri.from({ scheme: diffProvider.DIFF_SCHEME, path: '/fake.docx' }),
      undefined,
    );
    const nonFileGit = diffProvider.encodeDiffUri(
      MockUri.from({ scheme: 'untitled', path: '/spec.docx' }),
      'HEAD',
    );
    const { token } = makeToken();

    await assert.rejects(provider.provideTextDocumentContent(nonDocWorking, token), /Word documents/i);
    await assert.rejects(provider.provideTextDocumentContent(nonDocGit, token), /Word documents/i);
    await assert.rejects(provider.provideTextDocumentContent(nestedDiff, token), /Word documents/i);
    await assert.rejects(provider.provideTextDocumentContent(nonFileGit, token), GitAccessDeniedError);
    await assert.rejects(provider.preflightRevision(nonDocGit), /Word documents/i);
    await assert.rejects(provider.preflightRevision(nonFileGit), GitAccessDeniedError);

    assert.equal(workingReads, 0);
    assert.equal(gitReads, 0);
    provider.dispose();
  });

  it('finds the document behind a URI, an SCM resource state or a ShowDocx diff side', () => {
    const { diffProvider } = loadDiffHarness();
    const doc = MockUri.file('/workspace/spec.docx');

    assert.equal(diffProvider.documentUriOf(doc), doc);
    // The Source Control view passes a SourceControlResourceState, not a URI.
    assert.equal(diffProvider.documentUriOf({ resourceUri: doc }), doc);
    // A diff side, from the diff editor's title bar, stands for its document.
    const working = diffProvider.encodeDiffUri(doc, undefined);
    const committed = diffProvider.encodeDiffUri(doc, 'HEAD', 'old.docx');
    assert.equal(diffProvider.documentUriOf(working)?.toString(), doc.toString());
    assert.equal(diffProvider.documentUriOf(committed)?.toString(), doc.toString());
  });

  it('finds no document for anything that is not a Word document', () => {
    const { diffProvider } = loadDiffHarness();
    const text = MockUri.file('/workspace/notes.ts');

    assert.equal(diffProvider.documentUriOf(text), undefined);
    assert.equal(diffProvider.documentUriOf({ resourceUri: text }), undefined);
    assert.equal(diffProvider.documentUriOf({ resourceUri: '/workspace/spec.docx' }), undefined);
    assert.equal(diffProvider.documentUriOf('/workspace/spec.docx'), undefined);
    assert.equal(diffProvider.documentUriOf(null), undefined);
    assert.equal(diffProvider.documentUriOf(undefined), undefined);
    assert.equal(diffProvider.documentUriOf(diffProvider.encodeDiffUri(text, undefined)), undefined);
    assert.equal(
      diffProvider.documentUriOf(MockUri.from({ scheme: diffProvider.DIFF_SCHEME, path: '/x.md' })),
      undefined,
    );
    // A diff URI whose source is itself a diff URI does not unwrap twice.
    const nested = diffProvider.encodeDiffUri(
      MockUri.from({ scheme: diffProvider.DIFF_SCHEME, path: '/fake.docx' }),
      undefined,
    );
    assert.equal(diffProvider.documentUriOf(nested), undefined);
  });

  it('asks the converter for the diff-only text shape', async () => {
    const received: Array<Record<string, unknown> | undefined> = [];
    const { diffProvider } = loadDiffHarness({
      convertDocxToText: async (_data, textOptions) => {
        received.push(textOptions);
        return { text: 'Hello\n', messages: [] };
      },
    });
    const provider = new diffProvider.DocxDiffContentProvider({
      readWorkingTree: async () => new Uint8Array([0x50, 0x4b, 0x03, 0x04]),
      readAtRef: async () => new Uint8Array(),
      watch: () => ({ dispose: () => undefined }),
    });

    const uri = diffProvider.encodeDiffUri(MockUri.file('/workspace/spec.docx'), undefined);
    assert.equal(await provider.provideTextDocumentContent(uri, makeToken().token), 'Hello\n');
    assert.equal(received.length, 1);
    assert.equal(received[0]?.forDiff, true);
    provider.dispose();
  });
});

describe('DiffProvider: working-tree watcher lifecycle', () => {
  it('does not leak a watcher when readWorkingTree throws', async () => {
    const { diffProvider } = loadDiffHarness();
    let watches = 0;
    const provider = new diffProvider.DocxDiffContentProvider({
      readWorkingTree: async () => {
        throw new Error('disk failure');
      },
      readAtRef: async () => new Uint8Array(),
      watch: () => {
        watches += 1;
        return { dispose: () => undefined };
      },
    });

    const uri = diffProvider.encodeDiffUri(MockUri.file('/workspace/spec.docx'), undefined);
    await assert.rejects(provider.provideTextDocumentContent(uri, makeToken().token), /disk failure/);
    assert.equal(watches, 0);
    provider.dispose();
  });

  it('does not leak a watcher when convertDocxToText fails or the request is cancelled mid-flight', async () => {
    const { diffProvider } = loadDiffHarness({
      convertDocxToText: async () => {
        throw new Error('corrupt archive');
      },
    });
    let watches = 0;
    const provider = new diffProvider.DocxDiffContentProvider({
      readWorkingTree: async () => new Uint8Array([0x50, 0x4b, 0x03, 0x04]),
      readAtRef: async () => new Uint8Array(),
      watch: () => {
        watches += 1;
        return { dispose: () => undefined };
      },
    });

    const uri = diffProvider.encodeDiffUri(MockUri.file('/workspace/spec.docx'), undefined);
    await assert.rejects(provider.provideTextDocumentContent(uri, makeToken().token), /corrupt archive/);
    assert.equal(watches, 0);
    provider.dispose();

    const cancelHarness = loadDiffHarness({
      convertDocxToText: async () => ({ text: 'Hello\n', messages: [] }),
    });
    let cancelWatches = 0;
    const cancellation = makeToken();
    const cancelProvider = new cancelHarness.diffProvider.DocxDiffContentProvider({
      readWorkingTree: async () => {
        cancellation.cancel();
        return new Uint8Array([0x50, 0x4b, 0x03, 0x04]);
      },
      readAtRef: async () => new Uint8Array(),
      watch: () => {
        cancelWatches += 1;
        return { dispose: () => undefined };
      },
    });

    const result = await cancelProvider.provideTextDocumentContent(uri, cancellation.token);
    assert.equal(result, '');
    assert.equal(cancelWatches, 0);
    cancelProvider.dispose();
  });

  it('registers a watcher only after conversion succeeds and disposes it when the diff document closes', async () => {
    const { diffProvider, fireCloseDocument } = loadDiffHarness();
    let watches = 0;
    let disposed = 0;
    const provider = new diffProvider.DocxDiffContentProvider({
      readWorkingTree: async () => new Uint8Array([0x50, 0x4b, 0x03, 0x04]),
      readAtRef: async () => new Uint8Array(),
      watch: () => {
        watches += 1;
        return {
          dispose: () => {
            disposed += 1;
          },
        };
      },
    });

    const uri = diffProvider.encodeDiffUri(MockUri.file('/workspace/spec.docx'), undefined);
    const text = await provider.provideTextDocumentContent(uri, makeToken().token);

    assert.equal(text, 'Converted text\n');
    assert.equal(watches, 1);
    assert.equal(disposed, 0);

    fireCloseDocument(uri);
    assert.equal(disposed, 1);
    provider.dispose();
  });
});

describe('Compare commands: preflight, repository reuse and CompareSelection lifecycle', () => {
  it('preflights both files in compareDocuments so DocxFileTooLargeError warns instead of opening a broken diff', async () => {
    const { diffProvider, compare, warnings, executedCommands } = loadDiffHarness();
    const checked: string[] = [];
    const provider = new diffProvider.DocxDiffContentProvider({
      readWorkingTree: async () => new Uint8Array(),
      checkWorkingTree: async (uri) => {
        checked.push(uri.fsPath);
        if (uri.fsPath.endsWith('huge.docx')) {
          throw new DocxFileTooLargeError(200 * 1024 * 1024, 100 * 1024 * 1024);
        }
      },
      readAtRef: async () => new Uint8Array(),
      watch: () => ({ dispose: () => undefined }),
    });

    await compare.compareDocuments(
      MockUri.file('/workspace/small.docx'),
      MockUri.file('/workspace/huge.docx'),
      provider,
    );

    assert.deepEqual(checked, ['/workspace/small.docx', '/workspace/huge.docx']);
    assert.equal(executedCommands.filter((entry) => entry.command === 'vscode.diff').length, 0);
    assert.equal(warnings.length, 1);
    assert.match(warnings[0] ?? '', /maximum file size/i);
    provider.dispose();
  });

  it('reuses the already-resolved repository location in compareWithHead without calling locateInRepository twice', async () => {
    const { diffProvider, compare, getLocateCalls, executedCommands } = loadDiffHarness();
    let observedLocation: RepositoryLocation | undefined;
    const provider = new diffProvider.DocxDiffContentProvider({
      readWorkingTree: async () => new Uint8Array([0x50, 0x4b, 0x03, 0x04]),
      checkWorkingTree: async () => undefined,
      readAtRef: async (uri, ref, commitPath, signal, location) => {
        observedLocation = location;
        return compare.readDocxAtRef(uri, ref, undefined, commitPath, signal, location);
      },
      watch: () => ({ dispose: () => undefined }),
    });

    await compare.compareWithHead(MockUri.file('/workspace/docs/spec.docx'), provider);

    assert.equal(getLocateCalls(), 1);
    assert.deepEqual(observedLocation, { root: '/workspace', relativePath: 'docs/spec.docx' });
    assert.equal(executedCommands.filter((entry) => entry.command === 'vscode.diff').length, 1);
    provider.dispose();
  });

  it('forwards AbortSignal through preflightRevision to host.readAtRef', async () => {
    const { diffProvider } = loadDiffHarness();
    const controller = new AbortController();
    let observedSignal: AbortSignal | undefined;
    const provider = new diffProvider.DocxDiffContentProvider({
      readWorkingTree: async () => new Uint8Array(),
      readAtRef: async (_uri, _ref, _commitPath, signal) => {
        observedSignal = signal;
        return new Uint8Array([0x50, 0x4b, 0x03, 0x04]);
      },
      watch: () => ({ dispose: () => undefined }),
    });

    const uri = diffProvider.encodeDiffUri(MockUri.file('/workspace/spec.docx'), 'HEAD');
    await provider.preflightRevision(uri, controller.signal);

    assert.equal(observedSignal, controller.signal);
    provider.dispose();
  });

  it('isolates CompareSelection state per instance and clears both selection and context on dispose', async () => {
    const { diffProvider, compare, executedCommands } = loadDiffHarness();
    const first = MockUri.file('/workspace/first.docx');
    const second = MockUri.file('/workspace/second.docx');
    const provider = new diffProvider.DocxDiffContentProvider({
      readWorkingTree: async () => new Uint8Array([0x50, 0x4b, 0x03, 0x04]),
      checkWorkingTree: async () => undefined,
      readAtRef: async () => new Uint8Array(),
      watch: () => ({ dispose: () => undefined }),
    });

    const selectionA = new compare.CompareSelection();
    const selectionB = new compare.CompareSelection();

    await selectionA.select(first);
    assert.equal(selectionA.current?.fsPath, first.fsPath);
    assert.equal(selectionB.current, undefined);
    assert.deepEqual(executedCommands.at(-1), {
      command: 'setContext',
      args: [compare.COMPARE_SELECTION_CONTEXT, true],
    });

    await selectionA.compareWith(second, provider);
    assert.equal(executedCommands.filter((entry) => entry.command === 'vscode.diff').length, 1);

    selectionA.dispose();
    assert.equal(selectionA.current, undefined);
    assert.deepEqual(executedCommands.at(-1), {
      command: 'setContext',
      args: [compare.COMPARE_SELECTION_CONTEXT, false],
    });
    provider.dispose();
  });
});
