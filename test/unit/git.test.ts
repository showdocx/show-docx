import { strict as assert } from 'node:assert';
import * as path from 'node:path';
import { describe, it } from 'mocha';
import { disambiguateDiffLabels, isSameFilePath, sanitizeDiffUriLabel } from '../../src/diff/diffLabels';
import {
  DEFAULT_GIT_TIMEOUT_MS,
  EmptyRepositoryError,
  GitAbortedError,
  GitAccessDeniedError,
  GitExecutionError,
  GitOutputTooLargeError,
  GitTimeoutError,
  GitUnavailableError,
  NotInRepositoryError,
  RevisionNotFoundError,
  UnsafeRepositoryPathError,
  UnsafeRevisionError,
  buildSafeGitArgs,
  buildSafeGitEnv,
  checkGitAccess,
  createGitRunner,
  findHeadPath,
  findRepositoryRoot,
  formatCommitQuickPick,
  isAbsoluteExecutablePath,
  isPathWithinDirectory,
  isSafeRepositoryPath,
  isSafeRevision,
  listFileCommits,
  locateInRepository,
  parseGitLog,
  parseStagedRenamePath,
  readFileAtRef,
  refExists,
  resolveGitExecutable,
  toRepositoryRelativePath,
} from '../../src/diff/git';
import type { GitExecOptions, GitResult, GitRunner } from '../../src/diff/git';

interface Invocation {
  readonly args: readonly string[];
  readonly cwd: string;
}

/** Records what git would have been asked, and answers with a canned result. */
function fakeGit(
  reply: (args: readonly string[]) => Partial<GitResult>,
): { run: GitRunner; calls: Invocation[] } {
  const calls: Invocation[] = [];
  const run: GitRunner = async (args, cwd) => {
    calls.push({ args, cwd });
    const result = reply(args);
    return {
      code: result.code ?? 0,
      stdout: result.stdout ?? new Uint8Array(),
      stderr: result.stderr ?? '',
    };
  };
  return { run, calls };
}

function bytes(value: string): Uint8Array {
  return new TextEncoder().encode(value);
}

describe('Git: locating the repository', () => {
  it('asks git from the file directory, so a submodule resolves to itself', async () => {
    const { run, calls } = fakeGit(() => ({ stdout: bytes('/repo/module\n') }));

    const root = await findRepositoryRoot('/repo/module/docs', run);

    assert.equal(root, path.normalize('/repo/module'));
    assert.deepEqual(calls[0]?.args, ['rev-parse', '--show-toplevel']);
    assert.equal(calls[0]?.cwd, '/repo/module/docs');
  });

  it('reports no repository rather than failing', async () => {
    const { run } = fakeGit(() => ({ code: 128, stderr: 'fatal: not a git repository' }));
    assert.equal(await findRepositoryRoot('/tmp', run), undefined);
  });

  it('reports no repository when git answers with nothing', async () => {
    const { run } = fakeGit(() => ({ stdout: bytes('  \n') }));
    assert.equal(await findRepositoryRoot('/tmp', run), undefined);
  });
});

describe('Git: the path git knows a file by', () => {
  it('is relative to the repository root, with forward slashes', () => {
    assert.equal(
      toRepositoryRelativePath(path.join('/repo'), path.join('/repo', 'docs', 'spec.docx')),
      'docs/spec.docx',
    );
  });

  it('handles a file at the repository root', () => {
    assert.equal(
      toRepositoryRelativePath(path.join('/repo'), path.join('/repo', 'spec.docx')),
      'spec.docx',
    );
  });

  it('refuses a file outside the repository', () => {
    assert.equal(
      toRepositoryRelativePath(path.join('/repo'), path.join('/elsewhere', 'spec.docx')),
      undefined,
    );
  });

  it('refuses the repository root itself', () => {
    assert.equal(toRepositoryRelativePath(path.join('/repo'), path.join('/repo')), undefined);
  });

  it('refuses the parent directory of the repository root', () => {
    assert.equal(
      toRepositoryRelativePath(path.join('/repo', 'sub'), path.join('/repo')),
      undefined,
    );
  });
});

describe('Git: placing a file in its repository', () => {
  const resolveToReal = async (value: string) => value.replace('/var/', '/private/var/');

  it('resolves the file through symlinks before comparing it with the root', async () => {
    // git reports a repository under its real path. On macOS /var is a link to
    // /private/var, so an unresolved path looks as though it sat outside the
    // repository git just named.
    const { run } = fakeGit(() => ({ stdout: bytes('/private/var/repo\n') }));

    const location = await locateInRepository('/var/repo/spec.docx', run, resolveToReal);

    assert.equal(location.root, path.normalize('/private/var/repo'));
    assert.equal(location.relativePath, 'spec.docx');
  });

  it('reports a file that belongs to no repository', async () => {
    const { run } = fakeGit(() => ({ code: 128 }));

    await assert.rejects(
      locateInRepository('/tmp/spec.docx', run, async (value) => value),
      (error: unknown) => error instanceof NotInRepositoryError,
    );
  });

  it('reports a file that sits outside the repository git named', async () => {
    const { run } = fakeGit(() => ({ stdout: bytes('/repo\n') }));

    await assert.rejects(
      locateInRepository('/elsewhere/spec.docx', run, async (value) => value),
      (error: unknown) => error instanceof NotInRepositoryError,
    );
  });
});

describe('Git: reading a revision', () => {
  it('returns the bytes git wrote, unchanged', async () => {
    const content = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0xff, 0x00]);
    const { run, calls } = fakeGit(() => ({ stdout: content }));

    const data = await readFileAtRef('/repo', 'docs/spec.docx', 'HEAD', run);

    assert.deepEqual([...data], [...content]);
    assert.deepEqual(calls[0]?.args, ['--no-optional-locks', 'show', 'HEAD:docs/spec.docx']);
    assert.equal(calls[0]?.cwd, '/repo');
  });

  it('reports a file that is not in the revision', async () => {
    const { run } = fakeGit(() => ({
      code: 128,
      stderr: "fatal: path 'docs/spec.docx' does not exist in 'HEAD'",
    }));

    await assert.rejects(
      readFileAtRef('/repo', 'docs/spec.docx', 'HEAD', run),
      (error: unknown) => error instanceof RevisionNotFoundError,
    );
  });

  it('tells an unborn HEAD apart from a missing file', async () => {
    // A repository with no commits fails the same call for a different reason,
    // and the two need different advice.
    const { run } = fakeGit(() => ({
      code: 128,
      stderr: "fatal: ambiguous argument 'HEAD': unknown revision or path not in the working tree.",
    }));

    await assert.rejects(
      readFileAtRef('/repo', 'spec.docx', 'HEAD', run),
      (error: unknown) => error instanceof EmptyRepositoryError,
    );
  });

  it('reports a missing non-HEAD commit or branch as RevisionNotFoundError, not EmptyRepositoryError', async () => {
    const { run } = fakeGit(() => ({
      code: 128,
      stderr: "fatal: ambiguous argument 'deadbeef:spec.docx': unknown revision or path not in the working tree.",
    }));

    await assert.rejects(
      readFileAtRef('/repo', 'spec.docx', 'deadbeef', run),
      (error: unknown) => error instanceof RevisionNotFoundError && error.ref === 'deadbeef',
    );
    await assert.rejects(
      readFileAtRef('/repo', 'spec.docx', 'HEAD~1', run),
      (error: unknown) => error instanceof RevisionNotFoundError && error.ref === 'HEAD~1',
    );
  });
});

describe('Git: checking a revision exists', () => {
  it('asks for the commit the ref resolves to', async () => {
    const { run, calls } = fakeGit(() => ({ code: 0 }));

    assert.equal(await refExists('/repo', 'HEAD', run), true);
    assert.deepEqual(
      calls[0]?.args,
      ['rev-parse', '--verify', '--quiet', 'HEAD^{commit}'],
    );
  });

  it('is false in a repository with no commits', async () => {
    const { run } = fakeGit(() => ({ code: 1 }));
    assert.equal(await refExists('/repo', 'HEAD', run), false);
  });
});

describe('Git: detecting staged renames and copies', () => {
  it('returns undefined for normal modified files or empty diff-index output', () => {
    assert.equal(parseStagedRenamePath('', 'spec.docx'), undefined);
    assert.equal(parseStagedRenamePath('M\0spec.docx\0', 'spec.docx'), undefined);
    assert.equal(parseStagedRenamePath('A\0spec.docx\0D\0old.docx\0', 'spec.docx'), undefined);
  });

  it('extracts the original path for staged renames and copies in diff-index -z output', () => {
    const diffOutput = [
      'M\0docs/unchanged.docx\0',
      'R100\0old.docx\0new.docx\0',
      'C095\0source.docx\0copied.docx\0',
      'R082\0taslak/  eski sözleşme v1 .docx\0belgeler/yeni sözleşme.docx\0',
    ].join('');

    assert.equal(parseStagedRenamePath(diffOutput, 'new.docx'), 'old.docx');
    assert.equal(parseStagedRenamePath(diffOutput, 'copied.docx'), 'source.docx');
    assert.equal(
      parseStagedRenamePath(diffOutput, 'belgeler/yeni sözleşme.docx'),
      'taslak/  eski sözleşme v1 .docx',
    );
    assert.equal(parseStagedRenamePath(diffOutput, 'docs/unchanged.docx'), undefined);
  });

  it('rejects unsafe original paths in diff-index output', () => {
    assert.equal(parseStagedRenamePath('R100\0../outside.docx\0new.docx\0', 'new.docx'), undefined);
    assert.equal(parseStagedRenamePath('R100\0/abs/outside.docx\0new.docx\0', 'new.docx'), undefined);
  });

  it('queries git diff-index --cached instead of git status and disables fsmonitor, ext-diff and textconv', async () => {
    const { run, calls } = fakeGit(() => ({
      stdout: bytes('R100\0spec.docx\0renamed.docx\0'),
    }));

    const headPath = await findHeadPath('/repo', 'renamed.docx', run);

    assert.equal(headPath, 'spec.docx');
    assert.deepEqual(calls[0]?.args, [
      '-c',
      'core.fsmonitor=false',
      '--no-optional-locks',
      'diff-index',
      '--cached',
      '--name-status',
      '-z',
      '-M',
      '--no-ext-diff',
      '--no-textconv',
      'HEAD',
    ]);
    assert.ok(!calls[0]?.args.includes('status'), 'must not run git status');
    assert.equal(calls[0]?.cwd, '/repo');
  });
});

describe('Git: resolving an absolute git executable without cwd hijacking', () => {
  it('accepts only local absolute paths per platform', () => {
    assert.equal(isAbsoluteExecutablePath('C:\\Program Files\\Git\\cmd\\git.exe', 'win32'), true);
    assert.equal(isAbsoluteExecutablePath('C:/Program Files/Git/cmd/git.exe', 'win32'), true);
    for (const bad of ['', 'git', 'git.exe', '.\\git.exe', '..\\git.exe', '/git.exe', '\\git.exe', 'C:git.exe', '\\\\server\\share\\git.exe']) {
      assert.equal(isAbsoluteExecutablePath(bad, 'win32'), false, `win32 should reject ${bad}`);
    }

    assert.equal(isAbsoluteExecutablePath('/usr/bin/git', 'linux'), true);
    for (const bad of ['', 'git', './git', '../git', 'bin/git', '/usr/bin/git\0']) {
      assert.equal(isAbsoluteExecutablePath(bad, 'linux'), false, `linux should reject ${bad}`);
    }
  });

  it('never picks git.exe or git.com from cwd or excluded document folders on Windows', () => {
    const cwd = 'C:\\Users\\alice\\untrusted-repo';
    const docDir = 'C:\\Users\\alice\\untrusted-repo\\docs';
    const realGit = 'C:\\Program Files\\Git\\cmd\\git.exe';
    const existing = new Set([
      `${cwd}\\git.exe`,
      `${cwd}\\git.com`,
      `${docDir}\\git.exe`,
      `${docDir}\\git.com`,
      realGit,
    ].map((item) => item.toLowerCase()));

    const resolved = resolveGitExecutable({
      platform: 'win32',
      cwd,
      excludedDirectories: [docDir],
      env: {
        Path: `;.;relative\\bin;${cwd};"${docDir}\\";"${path.win32.dirname(realGit)}"`,
      },
      isExecutableFile: (candidate) => existing.has(candidate.toLowerCase()),
    });

    assert.equal(resolved, realGit);
  });

  it('throws GitUnavailableError when only cwd contains a git binary', () => {
    const cwd = 'C:\\repo';
    const existing = new Set(['c:\\repo\\git.exe', 'c:\\repo\\git.com']);

    assert.throws(
      () => resolveGitExecutable({
        platform: 'win32',
        cwd,
        env: { PATH: `${cwd};.` },
        isExecutableFile: (candidate) => existing.has(candidate.toLowerCase()),
      }),
      GitUnavailableError,
    );
  });

  it('rejects relative git.path configuration instead of passing it to execFile', () => {
    for (const configuredPath of ['git', './git', '.\\git.exe', '..\\evil\\git.exe', '/git.exe']) {
      assert.throws(
        () => resolveGitExecutable({
          platform: 'win32',
          configuredPath,
          env: { PATH: 'C:\\Program Files\\Git\\cmd' },
          isExecutableFile: () => true,
        }),
        GitUnavailableError,
        `expected relative git.path "${configuredPath}" to be rejected`,
      );
    }
  });

  it('selects the matching platform absolute path from a synced git.path array', () => {
    const winGit = 'C:\\Program Files\\Git\\cmd\\git.exe';
    const resolved = resolveGitExecutable({
      platform: 'win32',
      configuredPath: ['/usr/local/bin/git', winGit],
      isExecutableFile: (candidate) => candidate === winGit,
    });

    assert.equal(resolved, winGit);
  });

  it('skips missing candidates on the same platform in a git.path array and selects the first existing executable', () => {
    const existingGit = '/opt/homebrew/bin/git';
    const resolved = resolveGitExecutable({
      platform: 'darwin',
      configuredPath: ['/usr/local/bin/git', existingGit, '/usr/bin/git'],
      isExecutableFile: (candidate) => candidate === existingGit || candidate === '/usr/bin/git',
    });

    assert.equal(resolved, existingGit);
  });

  it('prefers an absolute path from the vscode.git extension API and ignores relative ones', () => {
    const extensionGit = 'C:\\Program Files\\Git\\cmd\\git.exe';
    assert.equal(
      resolveGitExecutable({
        platform: 'win32',
        cwd: 'C:\\repo',
        extensionGitPath: extensionGit,
        env: { PATH: '' },
        isExecutableFile: (candidate) => candidate === extensionGit,
      }),
      extensionGit,
    );

    // A relative extension path must never be trusted; fall back to safe PATH scan.
    assert.equal(
      resolveGitExecutable({
        platform: 'linux',
        cwd: '/repo',
        extensionGitPath: 'git',
        env: { PATH: ':/repo:.:/usr/bin' },
        isExecutableFile: (candidate) => candidate === '/usr/bin/git' || candidate === '/repo/git',
      }),
      '/usr/bin/git',
    );
  });

  it('refuses bare or relative git paths directly in createGitRunner', () => {
    let called = false;
    const spyExec = () => {
      called = true;
    };

    assert.throws(() => createGitRunner('git', 'win32', spyExec), GitUnavailableError);
    assert.throws(() => createGitRunner('.\\git.exe', 'win32', spyExec), GitUnavailableError);
    assert.throws(() => createGitRunner('git', 'linux', spyExec), GitUnavailableError);
    assert.equal(called, false);
  });
});

describe('Git: workspace trust and workspace boundary gate', () => {
  it('requires a file target, trusted workspace, and an open workspace folder', () => {
    assert.deepEqual(
      checkGitAccess({ hasTarget: false, isTrusted: true, workspaceFolder: '/workspace' }),
      { allowed: false, reason: 'missing-target' },
    );
    assert.deepEqual(
      checkGitAccess({ hasTarget: true, scheme: 'untitled', isTrusted: true, workspaceFolder: '/workspace' }),
      { allowed: false, reason: 'non-file' },
    );
    assert.deepEqual(
      checkGitAccess({ hasTarget: true, scheme: 'file', isTrusted: false, workspaceFolder: '/workspace' }),
      { allowed: false, reason: 'untrusted' },
    );
    assert.deepEqual(
      checkGitAccess({ hasTarget: true, scheme: 'file', isTrusted: true, workspaceFolder: undefined }),
      { allowed: false, reason: 'outside-workspace' },
    );
    assert.deepEqual(
      checkGitAccess({ hasTarget: true, scheme: 'file', isTrusted: true, workspaceFolder: '/workspace' }),
      { allowed: true, workspaceFolder: '/workspace' },
    );
  });

  it('checks directory containment without sibling-prefix bypasses', () => {
    assert.equal(isPathWithinDirectory('/workspace/docs/spec.docx', '/workspace', 'linux'), true);
    assert.equal(isPathWithinDirectory('/workspace-evil/spec.docx', '/workspace', 'linux'), false);
    assert.equal(isPathWithinDirectory('C:\\Workspace\\docs\\spec.docx', 'c:\\workspace', 'win32'), true);
    assert.equal(isPathWithinDirectory('C:\\WorkspaceEvil\\spec.docx', 'C:\\Workspace', 'win32'), false);
    assert.equal(isPathWithinDirectory('D:\\Other\\spec.docx', 'C:\\Workspace', 'win32'), false);
  });

  it('refuses a file whose realpath escapes the workspace folder before invoking git', async () => {
    const { run, calls } = fakeGit(() => ({ stdout: bytes('/outside/repo\n') }));
    const resolveLink = async (value: string) => (
      value === '/workspace/link.docx' ? '/outside/repo/secret.docx' : value
    );

    await assert.rejects(
      locateInRepository('/workspace/link.docx', run, resolveLink, '/workspace', 'linux'),
      (error: unknown) => error instanceof GitAccessDeniedError && error.reason === 'outside-workspace',
    );
    assert.equal(calls.length, 0, 'git must not run when realpath escapes the workspace');
  });
});

describe('Git: suppressing repository command triggers in all invocations', () => {
  it('prepends fsmonitor, pager, protocol.ext and optional-locks guards without duplicates', () => {
    const hardened = buildSafeGitArgs(['rev-parse', '--show-toplevel']);
    assert.deepEqual(hardened, [
      '-c', 'core.fsmonitor=false',
      '-c', 'core.pager=cat',
      '-c', 'protocol.ext.allow=never',
      '--no-optional-locks',
      'rev-parse',
      '--show-toplevel',
    ]);

    const deduplicated = buildSafeGitArgs([
      '-c', 'core.fsmonitor=false',
      '--no-optional-locks',
      'show',
      'HEAD:spec.docx',
    ]);
    assert.equal(deduplicated.filter((arg) => arg === 'core.fsmonitor=false').length, 1);
    assert.equal(deduplicated.filter((arg) => arg === '--no-optional-locks').length, 1);
  });

  it('pins LC_ALL, LANG, GIT_OPTIONAL_LOCKS, GIT_NO_LAZY_FETCH, GIT_TERMINAL_PROMPT, GIT_PAGER and GIT_LITERAL_PATHSPECS in child env', () => {
    const env = buildSafeGitEnv({
      PATH: '/usr/bin',
      LC_ALL: 'tr_TR.UTF-8',
      LANG: 'tr_TR.UTF-8',
      GIT_OPTIONAL_LOCKS: '1',
      GIT_NO_LAZY_FETCH: '0',
      GIT_LITERAL_PATHSPECS: '0',
    });
    assert.equal(env.LC_ALL, 'C');
    assert.equal(env.LANG, 'C');
    assert.equal(env.GIT_OPTIONAL_LOCKS, '0');
    assert.equal(env.GIT_NO_LAZY_FETCH, '1');
    assert.equal(env.GIT_TERMINAL_PROMPT, '0');
    assert.equal(env.GIT_PAGER, 'cat');
    assert.equal(env.GIT_LITERAL_PATHSPECS, '1');
    assert.equal(env.PATH, '/usr/bin');
  });

  it('applies hardened args, locale env and default timeout inside createGitRunner for every git call', async () => {
    const recorded: Array<{ file: string; args: readonly string[]; options: GitExecOptions }> = [];
    const runner = createGitRunner(
      'C:\\Program Files\\Git\\cmd\\git.exe',
      'win32',
      (file, args, options, callback) => {
        recorded.push({ file, args, options });
        callback(null, bytes('/repo\n'), new Uint8Array());
      },
    );

    const result = await runner(['rev-parse', '--show-toplevel'], 'C:\\repo');

    assert.equal(result.code, 0);
    assert.equal(recorded.length, 1);
    assert.equal(recorded[0]?.file, 'C:\\Program Files\\Git\\cmd\\git.exe');
    assert.ok(recorded[0]?.args.includes('core.fsmonitor=false'));
    assert.ok(recorded[0]?.args.includes('--no-optional-locks'));
    assert.equal(recorded[0]?.options.timeout, DEFAULT_GIT_TIMEOUT_MS);
    assert.equal(recorded[0]?.options.env.LC_ALL, 'C');
    assert.equal(recorded[0]?.options.env.LANG, 'C');
    assert.equal(recorded[0]?.options.env.GIT_OPTIONAL_LOCKS, '0');
    assert.equal(recorded[0]?.options.env.GIT_NO_LAZY_FETCH, '1');
    assert.equal(recorded[0]?.options.env.GIT_TERMINAL_PROMPT, '0');
    assert.equal(recorded[0]?.options.env.GIT_PAGER, 'cat');
    assert.equal(recorded[0]?.options.env.GIT_LITERAL_PATHSPECS, '1');
  });

  it('classifies ENOENT/EACCES, maxBuffer overflow, signal termination, timeout and cancellation accurately', async () => {
    const makeRunner = (error: unknown, timeoutMs?: number) => createGitRunner(
      '/usr/bin/git',
      'linux',
      (_file, _args, _options, callback) => {
        callback(error, new Uint8Array(), new Uint8Array());
      },
      timeoutMs !== undefined ? { timeoutMs } : {},
    );

    await assert.rejects(
      makeRunner(Object.assign(new Error('spawn ENOENT'), { code: 'ENOENT' }))(['status'], '/repo'),
      GitUnavailableError,
    );
    await assert.rejects(
      makeRunner(Object.assign(new Error('spawn EACCES'), { code: 'EACCES' }))(['status'], '/repo'),
      GitUnavailableError,
    );
    await assert.rejects(
      makeRunner(Object.assign(new Error('stdout maxBuffer length exceeded'), {
        code: 'ERR_CHILD_PROCESS_STDIO_MAXBUFFER',
      }))(['show', 'HEAD:huge.docx'], '/repo'),
      (err: unknown) => err instanceof GitOutputTooLargeError && !(err instanceof GitUnavailableError),
    );
    await assert.rejects(
      makeRunner(Object.assign(new Error('Command failed'), {
        code: null,
        signal: 'SIGKILL',
        killed: false,
      }))(['log'], '/repo'),
      (err: unknown) => err instanceof GitExecutionError && err.signal === 'SIGKILL',
    );
    await assert.rejects(
      makeRunner(Object.assign(new Error('Command timed out'), {
        code: null,
        signal: 'SIGTERM',
        killed: true,
      }), 5_000)(['log'], '/repo'),
      (err: unknown) => err instanceof GitTimeoutError && err.timeoutMs === 5_000,
    );
    await assert.rejects(
      makeRunner(Object.assign(new Error('unexpected failure'), { code: null }))(['log'], '/repo'),
      Error,
    );

    const exited = await makeRunner(Object.assign(new Error('exit 128'), { code: 128 }))(['log'], '/repo');
    assert.equal(exited.code, 128);
  });

  it('propagates AbortSignal, short-circuits already aborted calls and forwards custom timeouts', async () => {
    let called = false;
    const preAborted = new AbortController();
    preAborted.abort();
    const runner = createGitRunner(
      '/usr/bin/git',
      'linux',
      (_file, _args, _options, callback) => {
        called = true;
        callback(null, new Uint8Array(), new Uint8Array());
      },
    );

    await assert.rejects(
      runner(['rev-parse', '--show-toplevel'], '/repo', { signal: preAborted.signal }),
      GitAbortedError,
    );
    assert.equal(called, false);

    const runnerController = new AbortController();
    const callController = new AbortController();
    let observedOptions: GitExecOptions | undefined;
    const abortingRunner = createGitRunner(
      '/usr/bin/git',
      'linux',
      (_file, _args, options, callback) => {
        observedOptions = options;
        options.signal?.addEventListener('abort', () => {
          callback(Object.assign(new Error('The operation was aborted'), {
            name: 'AbortError',
            code: 'ABORT_ERR',
          }), new Uint8Array(), new Uint8Array());
        }, { once: true });
      },
      { timeoutMs: 12_000, signal: runnerController.signal },
    );

    const pending = abortingRunner(['log'], '/repo', { timeoutMs: 4_000, signal: callController.signal });
    assert.equal(observedOptions?.timeout, 4_000);
    assert.ok(observedOptions?.signal);
    callController.abort();
    await assert.rejects(pending, GitAbortedError);
  });
});

describe('Git: refusing a revision that is not one', () => {
  it('accepts the names a revision is written with', () => {
    for (const ref of ['HEAD', 'HEAD~2', 'HEAD^', 'main', 'origin/main', 'v1.2.0', 'feature/a-b_c', '3f2a9c1']) {
      assert.ok(isSafeRevision(ref), ref);
    }
  });

  it('refuses anything git would read as an option, a range or nothing', () => {
    for (const ref of ['--output=/tmp/x', '-p', '', 'main..evil', 'a b', 'HEAD:../x', '@{u}']) {
      assert.ok(!isSafeRevision(ref), ref);
    }
  });

  it('never runs git with a refused revision', async () => {
    const { run, calls } = fakeGit(() => ({ code: 0 }));

    await assert.rejects(readFileAtRef('/repo', 'doc.docx', '--output=/tmp/pwned', run), UnsafeRevisionError);
    await assert.rejects(refExists('/repo', '--output=/tmp/pwned', run), UnsafeRevisionError);
    assert.equal(calls.length, 0);
  });

  it('refuses unsafe repository paths without invoking git', async () => {
    for (const valid of ['spec.docx', 'docs/spec.docx', 'belgeler/sözleşme.docx', 'drafts/  spec v1 .docx']) {
      assert.ok(isSafeRepositoryPath(valid), valid);
    }
    for (const unsafe of ['', '/abs/spec.docx', '../spec.docx', 'docs/../spec.docx', './spec.docx', 'docs//spec.docx', 'docs\\spec.docx', 'spec\0.docx', 'spec\n.docx']) {
      assert.ok(!isSafeRepositoryPath(unsafe), unsafe);
    }

    const { run, calls } = fakeGit(() => ({ code: 0 }));
    for (const unsafe of ['', '/etc/passwd', '../secret.docx', 'docs/../secret.docx', 'docs\\spec.docx']) {
      await assert.rejects(readFileAtRef('/repo', unsafe, 'HEAD', run), UnsafeRepositoryPathError);
    }
    assert.equal(calls.length, 0);
  });
});

describe('Git: listing and parsing file commits', () => {
  it('returns an empty list for empty or whitespace-only output', () => {
    assert.deepEqual(parseGitLog(''), []);
    assert.deepEqual(parseGitLog('   \r\n  \n'), []);
  });

  it('keeps subjects containing separator-like text intact', () => {
    const line = [
      '0123456789abcdef0123456789abcdef01234567',
      '0123456',
      'Ada Lovelace',
      '2026-10-20',
      'Clause 4 | Section 2 :: %x1f \x1f and --format=raw',
    ].join('\x1f');

    const commits = parseGitLog(`${line}\0\ndocs/spec.docx\0`);

    assert.deepEqual(commits, [
      {
        hash: '0123456789abcdef0123456789abcdef01234567',
        shortHash: '0123456',
        author: 'Ada Lovelace',
        date: '2026-10-20',
        subject: 'Clause 4 | Section 2 :: %x1f \x1f and --format=raw',
        path: 'docs/spec.docx',
      },
    ]);
  });

  it('preserves unicode in author names and commit subjects across NUL-delimited records', () => {
    const first = [
      'aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa',
      'aaaaaaa',
      'Aşır Can Aslan',
      '2026-10-19',
      'Özellik: sözleşme taslağı güncellendi 📄',
    ].join('\x1f');
    const second = [
      'bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb',
      'bbbbbbb',
      '山田太郎',
      '2026-10-18',
      '仕様書の初版を追加 — résumé & naïve',
    ].join('\x1f');

    const commits = parseGitLog(`${first}\0\r\ndocs/spec.docx\0${second}\0\ndocs/spec.docx\0`);

    assert.equal(commits.length, 2);
    assert.equal(commits[0]?.author, 'Aşır Can Aslan');
    assert.equal(commits[0]?.subject, 'Özellik: sözleşme taslağı güncellendi 📄');
    assert.equal(commits[1]?.author, '山田太郎');
    assert.equal(commits[1]?.subject, '仕様書の初版を追加 — résumé & naïve');
  });

  it('records raw unquoted paths across renames, including Turkish paths, spaces, brackets, globs and quotes', () => {
    const renamed = [
      'aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa',
      'aaaaaaa',
      'Ada Lovelace',
      '2026-10-20',
      'Move specification into final folder',
    ].join('\x1f');
    const quoted = [
      'cccccccccccccccccccccccccccccccccccccccc',
      'ccccccc',
      'Ada Lovelace',
      '2026-10-19',
      'Keep special characters in filename',
    ].join('\x1f');
    const original = [
      'bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb',
      'bbbbbbb',
      'Ada Lovelace',
      '2026-10-18',
      'Add initial draft',
    ].join('\x1f');

    const commits = parseGitLog(
      `${renamed}\0\nbelgeler/sözleşme.docx\0`
      + `${quoted}\0\ndocs/report [v2] "final" *.docx\0`
      + `${original}\0\ndrafts/  spec v1 .docx\0`,
    );

    assert.deepEqual(
      commits.map((c) => c.path),
      [
        'belgeler/sözleşme.docx',
        'docs/report [v2] "final" *.docx',
        'drafts/  spec v1 .docx',
      ],
    );
  });

  it('skips malformed headers or unsafe revision hashes without corrupting paths', () => {
    const unsafe = ['--output=/tmp/x', 'bad', 'Author', '2026-10-20', 'Evil'].join('\x1f');
    const valid = ['3f2a9c1000000000000000000000000000000000', '3f2a9c1', 'Author', '2026-10-20', 'Good'].join('\x1f');

    const commits = parseGitLog(
      `incomplete\x1fline\0\nwrong/path.docx\0${unsafe}\0\nevil.docx\0${valid}\0\ndocs/good.docx\0`,
    );

    assert.equal(commits.length, 1);
    assert.equal(commits[0]?.shortHash, '3f2a9c1');
    assert.equal(commits[0]?.path, 'docs/good.docx');
  });

  it('ignores unsafe path tokens in git log output and falls back to the safe path', () => {
    const first = ['aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa', 'aaaaaaa', 'Author', '2026-10-20', 'Traversal'].join('\x1f');
    const second = ['bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb', 'bbbbbbb', 'Author', '2026-10-19', 'Absolute'].join('\x1f');

    const commits = parseGitLog(
      `${first}\0\n../outside.docx\0${second}\0\n/etc/passwd\0`,
      'docs/spec.docx',
    );

    assert.deepEqual(
      commits.map((c) => c.path),
      ['docs/spec.docx', 'docs/spec.docx'],
    );
    assert.equal(parseGitLog(`${first}\0\n../outside.docx\0`, '../bad.docx')[0]?.path, '');
  });

  it('refuses unsafe repository paths in listFileCommits without invoking git', async () => {
    const { run, calls } = fakeGit(() => ({ stdout: new Uint8Array() }));

    for (const unsafe of ['', '/etc/passwd', '../secret.docx', 'docs/../secret.docx', 'docs\\spec.docx']) {
      await assert.rejects(listFileCommits('/repo', unsafe, run), UnsafeRepositoryPathError);
    }
    assert.equal(calls.length, 0);
  });

  it('passes --literal-pathspecs, --diff-filter=d, --name-only, -z and -- path separator to git log', async () => {
    const specialName = 'docs/report [v2] "final" *.docx';
    const raw = [
      '3f2a9c1000000000000000000000000000000000',
      '3f2a9c1',
      'Aşır Can Aslan',
      '2026-10-20',
      'Revise specification',
    ].join('\x1f') + `\0\n${specialName}\0`;
    const { run, calls } = fakeGit(() => ({ stdout: bytes(raw) }));

    const commits = await listFileCommits('/repo', specialName, run);

    assert.equal(commits.length, 1);
    assert.equal(commits[0]?.path, specialName);
    assert.deepEqual(calls[0]?.args, [
      '--literal-pathspecs',
      'log',
      '--no-show-signature',
      '--follow',
      '--diff-filter=d',
      '--name-only',
      '-z',
      '--format=%H%x1f%h%x1f%an%x1f%ad%x1f%s',
      '--date=short',
      '-n',
      '100',
      '--',
      specialName,
    ]);
    assert.equal(calls[0]?.cwd, '/repo');
  });

  it('reports an unborn repository when git log says there are no commits yet', async () => {
    const { run } = fakeGit(() => ({
      code: 128,
      stderr: "fatal: your current branch 'main' does not have any commits yet",
    }));

    await assert.rejects(
      listFileCommits('/repo', 'spec.docx', run),
      (error: unknown) => error instanceof EmptyRepositoryError,
    );
  });

  it('formats a commit for the QuickPick and shows old path detail when renamed', () => {
    const unchanged = formatCommitQuickPick(
      {
        hash: '3f2a9c1000000000000000000000000000000000',
        shortHash: '3f2a9c1',
        author: 'Ada Lovelace',
        date: '2026-10-20',
        subject: 'Initial draft',
        path: 'docs/spec.docx',
      },
      'docs/spec.docx',
    );
    const renamed = formatCommitQuickPick(
      {
        hash: '3f2a9c1000000000000000000000000000000000',
        shortHash: '3f2a9c1',
        author: 'Ada Lovelace',
        date: '2026-10-20',
        subject: 'Initial draft',
        path: 'docs/old.docx',
      },
      'docs/spec.docx',
    );

    assert.deepEqual(unchanged, {
      label: '3f2a9c1 Initial draft',
      description: 'Ada Lovelace · 2026-10-20',
    });
    assert.deepEqual(renamed, {
      label: '3f2a9c1 Initial draft',
      description: 'Ada Lovelace · 2026-10-20',
      detail: 'renamed from docs/old.docx',
    });
  });
});

describe('Diff: disambiguating document labels', () => {
  it('uses each document basename when the file names differ', () => {
    assert.deepEqual(
      disambiguateDiffLabels('/repo/docs/draft.docx', '/repo/docs/final.docx'),
      ['draft.docx', 'final.docx'],
    );
  });

  it('disambiguates identical basenames with their parent folder names', () => {
    assert.deepEqual(
      disambiguateDiffLabels('/repo/v1/spec.docx', '/repo/v2/spec.docx'),
      ['spec.docx (v1)', 'spec.docx (v2)'],
    );
  });

  it('walks further up the path when immediate parent folders also share a name', () => {
    assert.deepEqual(
      disambiguateDiffLabels('/repo/v1/docs/spec.docx', '/repo/v2/docs/spec.docx'),
      ['spec.docx (v1/docs)', 'spec.docx (v2/docs)'],
    );
  });

  it('normalizes Windows path separators when disambiguating folders', () => {
    assert.deepEqual(
      disambiguateDiffLabels('C:\\repo\\before\\spec.docx', 'C:\\repo\\after\\spec.docx'),
      ['spec.docx (before)', 'spec.docx (after)'],
    );
  });

  it('keeps labels distinct even when comparing the exact same path', () => {
    const [left, right] = disambiguateDiffLabels('/repo/docs/spec.docx', '/repo/docs/spec.docx');
    assert.notEqual(left, right);
    assert.deepEqual([left, right], ['spec.docx (1)', 'spec.docx (2)']);
  });

  it('detects when two file paths refer to the same file on disk', () => {
    assert.equal(isSameFilePath('/repo/docs/../docs/spec.docx', '/repo/docs/spec.docx', 'linux'), true);
    assert.equal(isSameFilePath('C:\\Repo\\Spec.DOCX', 'c:\\repo\\spec.docx', 'win32'), true);
    assert.equal(isSameFilePath('/repo/Spec.docx', '/repo/spec.docx', 'linux'), false);
  });

  it('replaces path separators in diff URI labels so the virtual URI stays a single segment', () => {
    assert.equal(sanitizeDiffUriLabel('spec.docx (v1/docs)'), 'spec.docx (v1›docs)');
    assert.equal(sanitizeDiffUriLabel('spec.docx (origin/main)'), 'spec.docx (origin›main)');
    assert.equal(sanitizeDiffUriLabel('spec.docx (/)'), 'spec.docx (›)');
    assert.equal(sanitizeDiffUriLabel('spec.docx (v1\\docs)'), 'spec.docx (v1›docs)');
  });
});
