import { execFile } from 'node:child_process';
import { accessSync, constants as fsConstants, statSync } from 'node:fs';
import { realpath } from 'node:fs/promises';
import * as path from 'node:path';
import { DocxFileTooLargeError } from '../errors';

/**
 * The slice of git ShowDocx needs: which repository a file belongs to, and what
 * that file looked like at a revision. Everything runs through an injectable
 * runner so the unit tests exercise the real argument building and error
 * mapping without a repository on disk.
 */

export interface GitResult {
  readonly code: number;
  readonly stdout: Uint8Array;
  readonly stderr: string;
}

export interface GitRunOptions {
  readonly timeoutMs?: number;
  readonly signal?: AbortSignal;
}

export type GitRunner = (
  args: readonly string[],
  cwd: string,
  options?: GitRunOptions,
) => Promise<GitResult>;

/** git could not be started at all — not installed, or a bad `git.path`. */
export class GitUnavailableError extends Error {
  public constructor(gitPath: string) {
    super(`ShowDocx could not run git ("${gitPath}"). Install git or set the "git.path" setting.`);
    this.name = 'GitUnavailableError';
  }
}

/** git did not finish within the configured timeout and was terminated. */
export class GitTimeoutError extends Error {
  public constructor(public readonly timeoutMs: number) {
    super(`Git did not finish within ${Math.ceil(timeoutMs / 1000)} seconds.`);
    this.name = 'GitTimeoutError';
  }
}

/** A git invocation was cancelled before it completed. */
export class GitAbortedError extends Error {
  public constructor() {
    super('Git operation was cancelled.');
    this.name = 'GitAbortedError';
  }
}

/** git wrote more stdout/stderr than the runner's maxBuffer limit allows. */
export class GitOutputTooLargeError extends Error {
  public constructor(public readonly maxBytes: number) {
    super(`Git output exceeded the maximum buffer size (${maxBytes} bytes).`);
    this.name = 'GitOutputTooLargeError';
  }
}

/** git terminated abnormally (for example, killed by an OS signal). */
export class GitExecutionError extends Error {
  public constructor(
    message: string,
    public readonly signal?: string,
    public readonly code?: string,
  ) {
    super(message);
    this.name = 'GitExecutionError';
  }
}

export class NotInRepositoryError extends Error {
  public constructor() {
    super('This document is not inside a git repository.');
    this.name = 'NotInRepositoryError';
  }
}

export class RevisionNotFoundError extends Error {
  public constructor(
    public readonly ref: string,
    public readonly relativePath: string,
  ) {
    super(`"${relativePath}" does not exist in ${ref}.`);
    this.name = 'RevisionNotFoundError';
  }
}

export class EmptyRepositoryError extends Error {
  public constructor(public readonly ref: string) {
    super(`This repository has no commit to compare against yet (${ref} is unborn).`);
    this.name = 'EmptyRepositoryError';
  }
}

/** A DOCX far past the viewer's own limit should not be buffered from git either. */
const MAX_OUTPUT_BYTES = 500 * 1024 * 1024;

/** Upper bound on a single git invocation so a hung process cannot lock the extension. */
export const DEFAULT_GIT_TIMEOUT_MS = 30_000;

export type GitAccessDenialReason =
  | 'missing-target'
  | 'non-file'
  | 'untrusted'
  | 'outside-workspace';

export interface GitAccessInput {
  readonly hasTarget: boolean;
  readonly scheme?: string;
  readonly isTrusted: boolean;
  readonly workspaceFolder?: string;
}

export type GitAccessDecision =
  | { readonly allowed: true; readonly workspaceFolder: string }
  | { readonly allowed: false; readonly reason: GitAccessDenialReason };

/** Running git was refused by the workspace trust or workspace boundary gate. */
export class GitAccessDeniedError extends Error {
  public constructor(public readonly reason: GitAccessDenialReason) {
    super(gitAccessDenialMessage(reason));
    this.name = 'GitAccessDeniedError';
  }
}

export function gitAccessDenialMessage(reason: GitAccessDenialReason): string {
  switch (reason) {
    case 'missing-target':
      return 'Open or select a .docx file to compare it with git.';
    case 'non-file':
      return 'ShowDocx can only compare documents stored on this machine.';
    case 'untrusted':
      return 'ShowDocx compares with git, which it does not run in a restricted workspace. Trust this workspace to compare.';
    case 'outside-workspace':
      return 'ShowDocx only runs git for documents inside an open trusted workspace folder. Open the folder as a workspace and trust it to compare.';
  }
}

/**
 * Decides whether git may be invoked for a document. Git reads configuration
 * from the repository on disk, so both workspace trust and membership in an
 * open workspace folder are required.
 */
export function checkGitAccess(input: GitAccessInput): GitAccessDecision {
  if (!input.hasTarget) {
    return { allowed: false, reason: 'missing-target' };
  }
  if (input.scheme !== 'file') {
    return { allowed: false, reason: 'non-file' };
  }
  if (!input.isTrusted) {
    return { allowed: false, reason: 'untrusted' };
  }
  if (!input.workspaceFolder || input.workspaceFolder.trim() === '') {
    return { allowed: false, reason: 'outside-workspace' };
  }
  return { allowed: true, workspaceFolder: input.workspaceFolder };
}

/**
 * Whether `filePath` sits strictly inside `directory`. Compares case-insensitively
 * on Windows so drive-letter casing differences do not cause false rejections.
 */
export function isPathWithinDirectory(
  filePath: string,
  directory: string,
  platform: string = process.platform,
): boolean {
  const pathApi = platform === 'win32' ? path.win32 : path.posix;
  const normalizedFile = pathApi.normalize(filePath);
  const normalizedDir = pathApi.normalize(directory);
  const compareFile = platform === 'win32' ? normalizedFile.toLowerCase() : normalizedFile;
  const compareDir = platform === 'win32' ? normalizedDir.toLowerCase() : normalizedDir;
  const relative = pathApi.relative(compareDir, compareFile);
  return relative !== ''
    && relative !== '..'
    && !relative.startsWith(`..${pathApi.sep}`)
    && !pathApi.isAbsolute(relative);
}

/**
 * Whether `candidate` is a local absolute path to an executable.
 * On Windows, drive-relative paths (`\git.exe`, `/git.exe`, `C:git.exe`),
 * bare names (`git`), relative paths (`.\git.exe`) and UNC paths are refused
 * so Windows never resolves an executable from the repository working directory.
 */
export function isAbsoluteExecutablePath(
  candidate: string,
  platform: string = process.platform,
): boolean {
  if (candidate === '' || /[\0\r\n]/.test(candidate)) {
    return false;
  }
  if (platform === 'win32') {
    return /^[A-Za-z]:[\\/]/.test(candidate);
  }
  return path.posix.isAbsolute(candidate);
}

export interface ResolveGitOptions {
  /** Explicit path reported by the built-in `vscode.git` extension API. */
  readonly extensionGitPath?: string;
  /** Value(s) from the user's `git.path` setting (never workspace-scoped). */
  readonly configuredPath?: string | readonly string[];
  /** Process environment (defaults to `process.env`). */
  readonly env?: Record<string, string | undefined>;
  /** Target platform (defaults to `process.platform`). */
  readonly platform?: string;
  /** Current working directory to exclude from PATH lookup. */
  readonly cwd?: string;
  /** Additional directories (e.g. document or workspace folders) to exclude. */
  readonly excludedDirectories?: readonly string[];
  /** Checks whether a candidate path is an existing executable file. */
  readonly isExecutableFile?: (filePath: string) => boolean;
}

/**
 * Resolves `git` to an absolute executable path without ever selecting a binary
 * from `cwd`, the document folder, or a relative `git.path` setting.
 */
export function resolveGitExecutable(options: ResolveGitOptions = {}): string {
  const platform = options.platform ?? process.platform;
  const pathApi = platform === 'win32' ? path.win32 : path.posix;
  const env = options.env ?? process.env;
  const checkExecutable = options.isExecutableFile
    ?? ((candidate: string) => defaultIsExecutableFile(candidate, platform));

  const excludedKeys = new Set<string>();
  const currentCwd = options.cwd ?? safeCwd();
  if (currentCwd) {
    excludedKeys.add(normalizeDirectoryKey(currentCwd, platform));
  }
  for (const directory of options.excludedDirectories ?? []) {
    if (directory.trim() !== '') {
      excludedKeys.add(normalizeDirectoryKey(directory, platform));
    }
  }

  if (options.configuredPath !== undefined) {
    const entries = (Array.isArray(options.configuredPath)
      ? options.configuredPath
      : [options.configuredPath]
    )
      .filter((entry): entry is string => typeof entry === 'string')
      .map((entry) => entry.trim())
      .filter((entry) => entry !== '');

    if (entries.length > 0) {
      for (const entry of entries) {
        if (isAbsoluteExecutablePath(entry, platform) && checkExecutable(entry)) {
          return pathApi.normalize(entry);
        }
      }
      throw new GitUnavailableError(entries[0] ?? 'git');
    }
  }

  if (typeof options.extensionGitPath === 'string') {
    const trimmed = options.extensionGitPath.trim();
    if (
      trimmed !== ''
      && isAbsoluteExecutablePath(trimmed, platform)
      && !excludedKeys.has(normalizeDirectoryKey(pathApi.dirname(trimmed), platform))
      && checkExecutable(trimmed)
    ) {
      return pathApi.normalize(trimmed);
    }
  }

  const pathValue = readPathEnv(env, platform);
  if (pathValue) {
    const delimiter = platform === 'win32' ? ';' : ':';
    const names = platform === 'win32' ? ['git.exe'] : ['git'];
    for (const rawEntry of pathValue.split(delimiter)) {
      const entry = sanitizePathEntry(rawEntry, platform);
      if (entry === '' || !isAbsoluteExecutablePath(entry, platform)) {
        continue;
      }
      if (excludedKeys.has(normalizeDirectoryKey(entry, platform))) {
        continue;
      }
      for (const name of names) {
        const candidate = pathApi.join(entry, name);
        if (checkExecutable(candidate)) {
          return candidate;
        }
      }
    }
  }

  throw new GitUnavailableError('git');
}

function safeCwd(): string | undefined {
  try {
    return process.cwd();
  } catch {
    return undefined;
  }
}

function readPathEnv(
  env: Record<string, string | undefined>,
  platform: string,
): string | undefined {
  if (platform !== 'win32') {
    return env.PATH;
  }
  if (env.PATH !== undefined) {
    return env.PATH;
  }
  if (env.Path !== undefined) {
    return env.Path;
  }
  for (const [key, value] of Object.entries(env)) {
    if (key.toLowerCase() === 'path' && value !== undefined) {
      return value;
    }
  }
  return undefined;
}

function sanitizePathEntry(entry: string, platform: string): string {
  const trimmed = entry.trim();
  if (
    platform === 'win32'
    && trimmed.length >= 2
    && trimmed.startsWith('"')
    && trimmed.endsWith('"')
  ) {
    return trimmed.slice(1, -1).trim();
  }
  return trimmed;
}

function normalizeDirectoryKey(directory: string, platform: string): string {
  const pathApi = platform === 'win32' ? path.win32 : path.posix;
  let normalized = pathApi.normalize(directory);
  const root = pathApi.parse(normalized).root;
  while (normalized.length > root.length && (normalized.endsWith('/') || normalized.endsWith('\\'))) {
    normalized = normalized.slice(0, -1);
  }
  return platform === 'win32' ? normalized.toLowerCase() : normalized;
}

function defaultIsExecutableFile(filePath: string, platform: string): boolean {
  try {
    const stats = statSync(filePath);
    if (!stats.isFile()) {
      return false;
    }
    if (platform !== 'win32') {
      accessSync(filePath, fsConstants.X_OK);
    }
    return true;
  } catch {
    return false;
  }
}

const SAFE_GIT_CONFIG_OVERRIDES: readonly string[] = [
  'core.fsmonitor=false',
  'core.pager=cat',
  'protocol.ext.allow=never',
];

/**
 * Prepends global git flags that suppress repository-configured command
 * triggers (`core.fsmonitor`, pagers, `ext::` helpers) and optional index locks.
 */
export function buildSafeGitArgs(args: readonly string[]): string[] {
  const prefix: string[] = [];
  const hasExactConfig = (entry: string): boolean => {
    for (let i = 0; i < args.length - 1; i += 1) {
      if (args[i] === '-c' && args[i + 1] === entry) {
        return true;
      }
    }
    return false;
  };
  for (const entry of SAFE_GIT_CONFIG_OVERRIDES) {
    if (!hasExactConfig(entry)) {
      prefix.push('-c', entry);
    }
  }
  if (!args.includes('--no-optional-locks')) {
    prefix.push('--no-optional-locks');
  }
  return [...prefix, ...args];
}

/**
 * Builds the environment for git child processes so read-only queries always
 * emit stable English diagnostics and never acquire optional locks, trigger
 * partial-clone lazy fetches, prompt, or page.
 */
export function buildSafeGitEnv(
  baseEnv: Record<string, string | undefined> = process.env,
): Record<string, string | undefined> {
  return {
    ...baseEnv,
    LC_ALL: 'C',
    LANG: 'C',
    GIT_OPTIONAL_LOCKS: '0',
    GIT_NO_LAZY_FETCH: '1',
    GIT_TERMINAL_PROMPT: '0',
    GIT_PAGER: 'cat',
    GIT_LITERAL_PATHSPECS: '1',
  };
}

export interface GitExecOptions {
  readonly cwd: string;
  readonly encoding: 'buffer';
  readonly maxBuffer: number;
  readonly timeout: number;
  readonly signal?: AbortSignal;
  readonly windowsHide: boolean;
  readonly env: Record<string, string | undefined>;
}

export type GitExecFile = (
  file: string,
  args: readonly string[],
  options: GitExecOptions,
  callback: (error: unknown, stdout: Uint8Array, stderr: Uint8Array) => void,
) => void;

const UNAVAILABLE_SPAWN_CODES = new Set([
  'ENOENT',
  'EACCES',
  'EPERM',
  'ENOEXEC',
  'ENOTDIR',
]);

interface ExecFileErrorLike {
  readonly code?: unknown;
  readonly signal?: unknown;
  readonly killed?: unknown;
  readonly name?: unknown;
  readonly message?: unknown;
}

const defaultExecFile: GitExecFile = (file, args, options, callback) => {
  execFile(file, [...args], options, (error, stdout, stderr) => {
    callback(error, stdout, stderr);
  });
};

function bindAbortSignals(
  first?: AbortSignal,
  second?: AbortSignal,
): { readonly signal?: AbortSignal; readonly cleanup: () => void } {
  if (!first && !second) {
    return { signal: undefined, cleanup: () => undefined };
  }
  if (!first) {
    return { signal: second, cleanup: () => undefined };
  }
  if (!second || first === second) {
    return { signal: first, cleanup: () => undefined };
  }
  const controller = new AbortController();
  if (first.aborted || second.aborted) {
    controller.abort();
    return { signal: controller.signal, cleanup: () => undefined };
  }
  const onAbort = (): void => {
    controller.abort();
  };
  first.addEventListener('abort', onAbort, { once: true });
  second.addEventListener('abort', onAbort, { once: true });
  return {
    signal: controller.signal,
    cleanup: () => {
      first.removeEventListener('abort', onAbort);
      second.removeEventListener('abort', onAbort);
    },
  };
}

export function createGitRunner(
  gitPath: string,
  platform: string = process.platform,
  exec: GitExecFile = defaultExecFile,
  defaults: GitRunOptions = {},
): GitRunner {
  if (!isAbsoluteExecutablePath(gitPath, platform)) {
    throw new GitUnavailableError(gitPath);
  }
  return (args, cwd, callOptions) => new Promise<GitResult>((resolve, reject) => {
    const rawTimeout = callOptions?.timeoutMs ?? defaults.timeoutMs ?? DEFAULT_GIT_TIMEOUT_MS;
    const timeout = Number.isFinite(rawTimeout) && rawTimeout > 0
      ? rawTimeout
      : DEFAULT_GIT_TIMEOUT_MS;
    const { signal, cleanup } = bindAbortSignals(defaults.signal, callOptions?.signal);
    if (signal?.aborted) {
      cleanup();
      reject(new GitAbortedError());
      return;
    }

    const execOptions: GitExecOptions = {
      cwd,
      encoding: 'buffer',
      maxBuffer: MAX_OUTPUT_BYTES,
      timeout,
      ...(signal ? { signal } : {}),
      windowsHide: true,
      // Reading a revision must never write to the repository, refresh the
      // index, invoke fsmonitor hooks, or trigger partial-clone fetches.
      env: buildSafeGitEnv(process.env),
    };

    try {
      exec(
        gitPath,
        buildSafeGitArgs(args),
        execOptions,
        (error, stdout, stderr) => {
          cleanup();
          const safeStdout = stdout ?? new Uint8Array();
          const safeStderr = stderr ? decodeText(stderr) : '';

          if (error === null || error === undefined) {
            resolve({
              code: 0,
              stdout: safeStdout,
              stderr: safeStderr,
            });
            return;
          }

          const execError = error as ExecFileErrorLike;
          const errCode = execError.code;
          const errSignal = typeof execError.signal === 'string' && execError.signal !== ''
            ? execError.signal
            : undefined;

          if (signal?.aborted || errCode === 'ABORT_ERR' || execError.name === 'AbortError') {
            reject(new GitAbortedError());
            return;
          }

          if (errCode === 'ERR_CHILD_PROCESS_STDIO_MAXBUFFER') {
            reject(new GitOutputTooLargeError(MAX_OUTPUT_BYTES));
            return;
          }

          if (typeof errCode === 'string' && UNAVAILABLE_SPAWN_CODES.has(errCode)) {
            reject(new GitUnavailableError(gitPath));
            return;
          }

          if (execError.killed === true && typeof errCode !== 'number') {
            reject(new GitTimeoutError(timeout));
            return;
          }

          if (errSignal !== undefined) {
            reject(new GitExecutionError(`git terminated by signal ${errSignal}.`, errSignal));
            return;
          }

          if (typeof errCode === 'number') {
            resolve({
              code: errCode,
              stdout: safeStdout,
              stderr: safeStderr,
            });
            return;
          }

          if (typeof errCode === 'string') {
            reject(new GitExecutionError(
              typeof execError.message === 'string' && execError.message !== ''
                ? execError.message
                : `git failed to start (${errCode}).`,
              undefined,
              errCode,
            ));
            return;
          }

          reject(error instanceof Error ? error : new GitExecutionError(String(error)));
        },
      );
    } catch (syncError: unknown) {
      cleanup();
      reject(syncError);
    }
  });
}

/**
 * The repository a directory belongs to, or undefined when it belongs to none.
 * Run from the file's own directory, so a file inside a submodule resolves to
 * that submodule rather than to its parent repository.
 */
export async function findRepositoryRoot(
  directory: string,
  run: GitRunner,
): Promise<string | undefined> {
  const result = await run(['rev-parse', '--show-toplevel'], directory);
  if (result.code !== 0) {
    return undefined;
  }
  const root = decodeText(result.stdout).trim();
  return root === '' ? undefined : path.normalize(root);
}

/**
 * The path git knows a file by: relative to the repository root and always with
 * forward slashes, on every platform. Undefined when the file is outside.
 */
export function toRepositoryRelativePath(
  repositoryRoot: string,
  filePath: string,
): string | undefined {
  const relative = path.relative(repositoryRoot, filePath).replaceAll('\\', '/');
  if (relative === '' || relative === '..' || relative.startsWith('../') || path.isAbsolute(relative)) {
    return undefined;
  }
  return relative;
}

export interface RepositoryLocation {
  readonly root: string;
  readonly relativePath: string;
}

/**
 * Places a file inside its repository, or reports that it is in none.
 *
 * The path is resolved through symlinks first. git reports a repository under
 * its real path, so a directory reached through a link — macOS's /var, a linked
 * worktree, a symlinked project folder — would otherwise look as though it sat
 * outside the repository git just named.
 */
export async function locateInRepository(
  filePath: string,
  run: GitRunner,
  resolvePath: (value: string) => Promise<string> = toRealPath,
  workspaceFolder?: string,
  platform: string = process.platform,
): Promise<RepositoryLocation> {
  const resolved = await resolvePath(filePath);
  if (workspaceFolder !== undefined) {
    const resolvedWorkspace = await resolvePath(workspaceFolder);
    if (!isPathWithinDirectory(resolved, resolvedWorkspace, platform)) {
      throw new GitAccessDeniedError('outside-workspace');
    }
  }
  const root = await findRepositoryRoot(path.dirname(resolved), run);
  if (root === undefined) {
    throw new NotInRepositoryError();
  }
  const relativePath = toRepositoryRelativePath(root, resolved);
  if (relativePath === undefined) {
    throw new NotInRepositoryError();
  }
  return { root, relativePath };
}

async function toRealPath(value: string): Promise<string> {
  try {
    return await realpath(value);
  } catch {
    // A file that cannot be resolved is reported by the read that follows.
    return value;
  }
}

/** A revision name was refused before it reached git. */
export class UnsafeRevisionError extends Error {
  public constructor(public readonly ref: string) {
    super(`"${ref}" is not a revision ShowDocx will pass to git.`);
    this.name = 'UnsafeRevisionError';
  }
}

/**
 * Whether a revision name can be passed to git as one. A ref arrives from a
 * diff URI's query, and anything that opens a `showdocx-diff:` URI chooses it;
 * one beginning with "-" would be read as an option — `--output=<file>` writes
 * a file. Branch names, tags, hashes and `HEAD~2` are all letters, digits and
 * a little punctuation, starting with a letter or digit.
 */
export function isSafeRevision(ref: string): boolean {
  return /^[A-Za-z0-9][A-Za-z0-9_./~^-]*$/.test(ref) && !ref.includes('..');
}

function assertSafeRevision(ref: string): void {
  if (!isSafeRevision(ref)) {
    throw new UnsafeRevisionError(ref);
  }
}

/** A repository-relative path was refused before it reached git. */
export class UnsafeRepositoryPathError extends Error {
  public constructor(public readonly relativePath: string) {
    super(`"${relativePath}" is not a repository path ShowDocx will pass to git.`);
    this.name = 'UnsafeRepositoryPathError';
  }
}

/**
 * Whether a repository-relative path can be passed to `git show <ref>:<path>`.
 * Like `ref`, a historical path can arrive from a `showdocx-diff:` URI's query,
 * so empty segments, leading slashes, backslashes, control characters and `.` /
 * `..` segments are refused before git runs.
 */
export function isSafeRepositoryPath(relativePath: string): boolean {
  if (
    relativePath === ''
    || relativePath.startsWith('/')
    || relativePath.includes('\\')
    || /[\0\r\n]/.test(relativePath)
  ) {
    return false;
  }
  return !relativePath.split('/').some((seg) => seg === '' || seg === '.' || seg === '..');
}

function assertSafeRepositoryPath(relativePath: string): void {
  if (!isSafeRepositoryPath(relativePath)) {
    throw new UnsafeRepositoryPathError(relativePath);
  }
}

export async function readFileAtRef(
  repositoryRoot: string,
  relativePath: string,
  ref: string,
  run: GitRunner,
  maxBytes?: number,
): Promise<Uint8Array> {
  assertSafeRevision(ref);
  assertSafeRepositoryPath(relativePath);
  if (maxBytes !== undefined) {
    const sizeResult = await run(['cat-file', '-s', `${ref}:${relativePath}`], repositoryRoot);
    if (sizeResult.code !== 0) {
      throw toRevisionError(sizeResult.stderr, ref, relativePath);
    }
    const sizeText = decodeText(sizeResult.stdout).trim();
    const size = Number(sizeText);
    if (!Number.isSafeInteger(size) || size < 0) {
      throw new Error('Git returned an invalid document size.');
    }
    if (size > maxBytes) {
      throw new DocxFileTooLargeError(size, maxBytes);
    }
  }
  const result = await run(
    ['--no-optional-locks', 'show', `${ref}:${relativePath}`],
    repositoryRoot,
  );
  if (result.code === 0) {
    return result.stdout;
  }
  throw toRevisionError(result.stderr, ref, relativePath);
}

/** Whether a revision exists — false in a repository with no commits yet. */
export async function refExists(
  repositoryRoot: string,
  ref: string,
  run: GitRunner,
): Promise<boolean> {
  assertSafeRevision(ref);
  const result = await run(['rev-parse', '--verify', '--quiet', `${ref}^{commit}`], repositoryRoot);
  return result.code === 0;
}

/**
 * Finds the `HEAD` path of a file that has been staged as a rename or copy in
 * the index (`git mv`), or `undefined` when the file is not a staged rename.
 *
 * Uses the `diff-index --cached` plumbing command so git compares only `HEAD`
 * against the index without scanning the working tree, running `core.fsmonitor`,
 * invoking external diff drivers or textconv filters, or refreshing locks.
 */
export async function findHeadPath(
  repositoryRoot: string,
  relativePath: string,
  run: GitRunner,
): Promise<string | undefined> {
  assertSafeRepositoryPath(relativePath);
  const result = await run(
    [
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
    ],
    repositoryRoot,
  );
  if (result.code !== 0) {
    return undefined;
  }
  return parseStagedRenamePath(decodeText(result.stdout), relativePath);
}

/**
 * Parses `git diff-index --cached --name-status -z -M` output for a staged
 * rename or copy (`R<score>` or `C<score>`) targeting `relativePath`, returning
 * its original path in `HEAD` when safe.
 */
export function parseStagedRenamePath(
  diffOutput: string,
  relativePath: string,
): string | undefined {
  if (diffOutput === '' || !isSafeRepositoryPath(relativePath)) {
    return undefined;
  }
  const tokens = diffOutput.split('\0');
  let index = 0;
  while (index < tokens.length) {
    const status = tokens[index];
    index += 1;
    if (!status) {
      continue;
    }
    if (/^[RC]\d*$/.test(status)) {
      const originalPath = tokens[index];
      const currentPath = tokens[index + 1];
      index += 2;
      if (
        currentPath === relativePath
        && originalPath !== undefined
        && originalPath !== relativePath
        && isSafeRepositoryPath(originalPath)
      ) {
        return originalPath;
      }
      continue;
    }
    // Any other status code (A, D, M, T, U, X, B) is followed by a single path token.
    index += 1;
  }
  return undefined;
}

export interface FileCommit {
  readonly hash: string;
  readonly shortHash: string;
  readonly author: string;
  readonly date: string;
  readonly subject: string;
  readonly path: string;
}

export const DEFAULT_COMMIT_LIMIT = 100;

const LOG_FIELD_SEPARATOR = '\x1f';
const LOG_FORMAT = '%H%x1f%h%x1f%an%x1f%ad%x1f%s';

/**
 * Lists the commits that touched a file, newest first, following renames and
 * recording the path the file had at each commit so pre-rename commits can be
 * read under their historical name.
 */
export async function listFileCommits(
  repositoryRoot: string,
  relativePath: string,
  run: GitRunner,
  limit: number = DEFAULT_COMMIT_LIMIT,
): Promise<FileCommit[]> {
  assertSafeRepositoryPath(relativePath);
  const result = await run(
    [
      '--literal-pathspecs',
      'log',
      '--no-show-signature',
      '--follow',
      '--diff-filter=d',
      '--name-only',
      '-z',
      `--format=${LOG_FORMAT}`,
      '--date=short',
      '-n',
      String(limit),
      '--',
      relativePath,
    ],
    repositoryRoot,
  );
  if (result.code === 0) {
    return parseGitLog(decodeText(result.stdout), relativePath);
  }
  if (/does not have any commits yet|unknown revision|bad default revision|ambiguous argument/i.test(result.stderr)) {
    throw new EmptyRepositoryError('HEAD');
  }
  throw new Error(result.stderr.trim() || 'git log failed.');
}

/**
 * Parses the NUL-delimited (`-z`) unit-separator format and `--name-only`
 * paths requested by `listFileCommits`. The subject is the last field on the
 * header token so any separator-like text inside a commit message is kept
 * whole; the path token that follows each header (prefixed by git's newline
 * separator) records the file's raw repository-relative path without C-quoting.
 */
export function parseGitLog(output: string, fallbackPath: string = ''): FileCommit[] {
  if (output === '' || (!output.includes('\0') && output.trim() === '')) {
    return [];
  }
  const safeFallback = isSafeRepositoryPath(fallbackPath) ? fallbackPath : '';
  const commits: Array<{
    hash: string;
    shortHash: string;
    author: string;
    date: string;
    subject: string;
    path: string;
  }> = [];
  let awaitingPathFor: (typeof commits)[number] | undefined;

  for (const rawToken of output.split('\0')) {
    if (rawToken === '') {
      continue;
    }
    // `git log --name-only -z --format=...` terminates the formatted header
    // with NUL, then writes `\n<path>\0` before the first filename.
    const isPrefixedPath = rawToken.startsWith('\n') || rawToken.startsWith('\r\n');
    const token = isPrefixedPath ? rawToken.replace(/^\r?\n/, '') : rawToken;
    if (token === '') {
      continue;
    }
    if (!isPrefixedPath && token.includes(LOG_FIELD_SEPARATOR)) {
      awaitingPathFor = undefined;
      const parts = token.split(LOG_FIELD_SEPARATOR);
      if (parts.length < 5) {
        continue;
      }
      const [hash, shortHash, author, date, ...subjectParts] = parts;
      if (!hash || !shortHash || author === undefined || date === undefined || !isSafeRevision(hash)) {
        continue;
      }
      const entry = {
        hash,
        shortHash,
        author,
        date,
        subject: subjectParts.join(LOG_FIELD_SEPARATOR),
        path: safeFallback,
      };
      commits.push(entry);
      awaitingPathFor = entry;
      continue;
    }
    if (awaitingPathFor) {
      if (isSafeRepositoryPath(token)) {
        awaitingPathFor.path = token;
      }
      awaitingPathFor = undefined;
    }
  }
  return commits;
}

/**
 * Formats a commit for a QuickPick row: `shortHash + subject`, `author · date`,
 * and a `renamed from <old path>` detail when the commit predates a rename.
 */
export function formatCommitQuickPick(
  commit: FileCommit,
  currentPath?: string,
): {
  readonly label: string;
  readonly description: string;
  readonly detail?: string;
} {
  const renamed = commit.path !== '' && currentPath !== undefined && commit.path !== currentPath;
  return {
    label: commit.subject ? `${commit.shortHash} ${commit.subject}` : commit.shortHash,
    description: `${commit.author} · ${commit.date}`,
    ...(renamed ? { detail: `renamed from ${commit.path}` } : {}),
  };
}

function toRevisionError(stderr: string, ref: string, relativePath: string): Error {
  // git says "unknown revision" for an unborn HEAD and "does not exist"/"exists
  // on disk, but not in" when the file itself was never committed. Only treat
  // an unresolved HEAD as an unborn repository; any other missing commit or
  // branch is reported as a missing revision.
  if (
    ref === 'HEAD'
    && /unknown revision|bad revision|ambiguous argument|invalid object name 'HEAD'/i.test(stderr)
  ) {
    return new EmptyRepositoryError(ref);
  }
  return new RevisionNotFoundError(ref, relativePath);
}

function decodeText(bytes: Uint8Array): string {
  return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString('utf8');
}
