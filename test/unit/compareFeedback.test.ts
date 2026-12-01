import { strict as assert } from 'node:assert';
import { readFileSync } from 'node:fs';
import * as path from 'node:path';
import { runInNewContext } from 'node:vm';
import { describe, it } from 'mocha';
import * as diffLabels from '../../src/diff/diffLabels';
import { forNotification } from '../../src/utils/forNotification';

interface FakeUri {
  readonly scheme: string;
  readonly path: string;
  readonly fsPath: string;
  toString(): string;
}

function uri(filePath: string): FakeUri {
  return { scheme: 'file', path: filePath, fsPath: filePath, toString: () => `file://${filePath}` };
}

interface Provider {
  preflightRevision(): Promise<void>;
  preflightWorkingTree(): Promise<void>;
  refresh(): void;
  clearPreflight(): void;
}

interface CompareModule {
  CompareSelection: new () => { select(target: FakeUri): Promise<void> };
  compareWithHead(target: FakeUri, provider: Provider): Promise<void>;
  compareDocuments(left: FakeUri, right: FakeUri, provider: Provider): Promise<void>;
}

class Failure extends Error {}

/**
 * Loads the compiled comparison commands against a fake editor that records,
 * in order, what the user would see: progress starting and ending, status bar
 * messages, the diff opening, and the work done in between.
 */
function load(): { module: CompareModule; events: string[]; provider: Provider } {
  const events: string[] = [];
  const vscodeMock = {
    ProgressLocation: { Window: 10 },
    Uri: { parse: (value: string) => value },
    workspace: {
      isTrusted: true,
      getWorkspaceFolder: () => ({ uri: uri('/repo') }),
      getConfiguration: () => ({ get: () => undefined, inspect: () => undefined }),
    },
    extensions: { getExtension: () => undefined },
    window: {
      withProgress: async <T>(options: { title: string }, task: () => Promise<T>) => {
        events.push(`progress: ${options.title}`);
        try {
          return await task();
        } finally {
          events.push('progress done');
        }
      },
      setStatusBarMessage: (message: string) => {
        events.push(`status: ${message}`);
        return { dispose: () => undefined };
      },
      showWarningMessage: async (message: string) => {
        events.push(`warning: ${message}`);
        return undefined;
      },
    },
    commands: {
      executeCommand: async (command: string, ...args: unknown[]) => {
        events.push(command === 'setContext' ? `context: ${String(args[1])}` : `command: ${command}`);
      },
    },
  };
  const git = {
    checkGitAccess: () => ({ allowed: true, workspaceFolder: '/repo' }),
    createGitRunner: () => () => undefined,
    resolveGitExecutable: () => '/usr/bin/git',
    locateInRepository: async () => {
      events.push('locate');
      return { root: '/repo', relativePath: 'spec.docx' };
    },
    refExists: async () => true,
    findHeadPath: async () => 'spec.docx',
    gitAccessDenialMessage: () => 'denied',
    EmptyRepositoryError: Failure,
    GitAbortedError: Failure,
    GitAccessDeniedError: Failure,
    GitOutputTooLargeError: Failure,
    GitTimeoutError: Failure,
    GitUnavailableError: Failure,
    NotInRepositoryError: Failure,
    RevisionNotFoundError: Failure,
  };
  const dependencies: Record<string, unknown> = {
    'node:path': path.posix,
    vscode: vscodeMock,
    './diffLabels': diffLabels,
    './git': git,
    './diffProvider': {
      WORKING_TREE: 'Working Tree',
      encodeDiffUri: (target: FakeUri, ref?: string) => `${target.path}@${ref ?? 'working'}`,
      isComparableDocx: (target?: FakeUri) => target?.path.endsWith('.docx') === true,
    },
    '../errors': { DocxFileTooLargeError: Failure },
    '../log': { getLog: () => ({ info: () => undefined, error: () => undefined }) },
    '../utils/forNotification': { forNotification },
  };
  const exports: Record<string, unknown> = {};
  runInNewContext(readFileSync(path.resolve(__dirname, '..', '..', 'src', 'diff', 'compareWithHead.js'), 'utf8'), {
    exports,
    require: (name: string) => {
      if (!(name in dependencies)) {
        throw new Error(`Unexpected require in compare test: ${name}`);
      }
      return dependencies[name];
    },
    Promise,
    Error,
  });
  const provider: Provider = {
    preflightRevision: async () => { events.push('read revision'); },
    preflightWorkingTree: async () => { events.push('read working tree'); },
    refresh: () => undefined,
    clearPreflight: () => undefined,
  };
  return { module: exports as unknown as CompareModule, events, provider };
}

describe('Feedback while comparing documents', () => {
  it('confirms Select for Compare in the status bar, naming the document safely', async () => {
    const { module, events } = load();

    await new module.CompareSelection().select(uri('/repo/[spec](command:x).docx'));

    assert.deepEqual(events, [
      'context: true',
      'status: $(diff) ShowDocx: (spec)(command:x).docx selected for comparison. Run "Compare with Selected" on another document.',
    ]);
  });

  it('shows progress while reading a revision and the working tree, until the diff opens', async () => {
    const { module, events, provider } = load();

    await module.compareWithHead(uri('/repo/spec.docx'), provider);

    assert.deepEqual(events, [
      'progress: ShowDocx: comparing spec.docx with HEAD...',
      'locate',
      'read revision',
      'read working tree',
      'command: vscode.diff',
      'progress done',
    ]);
  });

  it('shows progress while reading two documents on disk', async () => {
    const { module, events, provider } = load();

    await module.compareDocuments(uri('/repo/a.docx'), uri('/repo/b.docx'), provider);

    assert.deepEqual(events, [
      'progress: ShowDocx: comparing a.docx with b.docx...',
      'read working tree',
      'read working tree',
      'command: vscode.diff',
      'progress done',
    ]);
  });
});
