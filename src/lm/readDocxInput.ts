import * as path from 'node:path';
import { DOCUMENT_EXTENSIONS, isDocumentPath } from '../../shared/documentExtensions';

/**
 * Reading and bounding the arguments a model produced. Kept free of the VS Code
 * API so the unit tests exercise the real functions rather than copies of them.
 *
 * Nothing here trusts its input. A model's arguments can be steered by whatever
 * it has read — an instruction planted in a README, an issue, or a document —
 * so a path is a request, not a permission.
 */

/**
 * How much text one call returns by default. Roughly 15k tokens: enough for most
 * specifications, small enough not to fill an agent's context with one file.
 */
export const DEFAULT_MAX_CHARACTERS = 60_000;

const MAX_CHARACTERS_LIMIT = 1_000_000;

export class ToolInputError extends Error {
  public constructor(message: string) {
    super(message);
    this.name = 'ToolInputError';
  }
}

export interface ReadDocxRequest {
  readonly filePath: string;
  readonly maxCharacters: number;
  readonly includeAnnotations?: boolean;
}

export function parseReadDocxInput(input: unknown): ReadDocxRequest {
  const raw = (input ?? {}) as Record<string, unknown>;
  const filePath = raw.filePath;
  if (typeof filePath !== 'string' || filePath.trim() === '') {
    throw new ToolInputError(
      `Provide "filePath": the path of the Word document (${DOCUMENT_EXTENSIONS.join(', ')}) to read.`,
    );
  }
  const trimmed = filePath.trim();
  if (!isDocumentPath(trimmed)) {
    throw new ToolInputError(
      `ShowDocx reads Word documents (${DOCUMENT_EXTENSIONS.join(', ')}). "${trimmed}" is not one.`,
    );
  }

  const requested = raw.maxCharacters;
  const maxCharacters = typeof requested === 'number' && Number.isFinite(requested)
    ? Math.min(Math.max(Math.floor(requested), 1), MAX_CHARACTERS_LIMIT)
    : DEFAULT_MAX_CHARACTERS;
  const includeAnnotations = raw.includeAnnotations !== false;

  return { filePath: trimmed, maxCharacters, includeAnnotations };
}

/**
 * The absolute paths a request could mean, in priority order. Only paths inside
 * an open workspace folder are returned, so the tool cannot become a way to
 * reach documents elsewhere on the machine.
 */
export function resolveDocxCandidates(
  filePath: string,
  workspaceFolders: readonly string[],
): string[] {
  const candidates = path.isAbsolute(filePath)
    ? [path.normalize(filePath)]
    : workspaceFolders.map((folder) => path.resolve(folder, filePath));
  return candidates.filter((candidate) => isInsideAnyFolder(candidate, workspaceFolders));
}

export type RealPath = (value: string) => Promise<string>;

/**
 * The candidates that are still inside a workspace folder once every link is
 * followed, as the paths they really are.
 *
 * The check above is on the path as written. A symlink inside the workspace
 * that points outside it passes that check, and reading it reads the target —
 * so a repository could pair a link to a private document with an instruction
 * to read it. Both the candidate and the folders are resolved first, so a
 * workspace opened through a link of its own still contains its files. A
 * candidate that cannot be resolved does not exist, and is left out.
 */
export async function containedCandidates(
  candidates: readonly string[],
  workspaceFolders: readonly string[],
  realpath: RealPath,
): Promise<string[]> {
  const folders: string[] = [];
  for (const folder of workspaceFolders) {
    try {
      folders.push(await realpath(folder));
    } catch {
      // A folder that cannot be resolved contains nothing that can be read.
    }
  }

  const contained: string[] = [];
  for (const candidate of candidates) {
    let real: string;
    try {
      real = await realpath(candidate);
    } catch {
      continue;
    }
    if (isDocumentPath(real) && isInsideAnyFolder(real, folders)) {
      contained.push(real);
    }
  }
  return contained;
}

export function isInsideAnyFolder(
  candidate: string,
  workspaceFolders: readonly string[],
): boolean {
  return workspaceFolders.some((folder) => {
    const relative = path.relative(folder, candidate);
    return relative !== ''
      && relative !== '..'
      && !relative.startsWith(`..${path.sep}`)
      && !path.isAbsolute(relative);
  });
}

export type TruncationNoticeStyle = 'tool' | 'chat';

export interface TruncateOptions {
  /** Whether a truncation notice may advise calling the tool again with a larger `maxCharacters`. Defaults to `'tool'`. */
  readonly noticeStyle?: TruncationNoticeStyle;
  /** When true, return the truncation notice separately so callers can place it outside untrusted delimiters. */
  readonly externalNotice?: boolean;
}

export interface TruncatedText {
  readonly text: string;
  readonly truncated: boolean;
  readonly notice: string;
}

/** Builds a ShowDocx truncation notice string, or an empty string when the budget is too small. */
export function buildTruncationNotice(
  keptLength: number,
  originalLength: number,
  maxCharacters: number,
  noticeStyle: TruncationNoticeStyle = 'tool',
): string {
  if (maxCharacters < 60) {
    return '';
  }
  if (noticeStyle === 'tool' && maxCharacters >= 140) {
    return `[ShowDocx: showing the first ${keptLength} of ${originalLength} characters. `
      + 'Call this tool again with a larger "maxCharacters" to read more.]';
  }
  return `[ShowDocx: showing the first ${keptLength} of ${originalLength} characters.]`;
}

/** Cuts text strictly within maxCharacters, preferring a line boundary without appending a notice. */
export function cutAtLineBoundary(text: string, maxCharacters: number): string {
  if (text.length <= maxCharacters) {
    return text;
  }
  if (maxCharacters <= 0) {
    return '';
  }
  const head = text.slice(0, maxCharacters);
  const lastBreak = head.lastIndexOf('\n');
  return lastBreak > maxCharacters / 2 ? head.slice(0, lastBreak) : head;
}

/** Cuts content strictly within maxCharacters, preferring a line boundary and adding a notice when possible. */
export function truncateForModel(
  text: string,
  maxCharacters: number,
  options?: TruncateOptions,
): string {
  return truncateStrict(text, maxCharacters, options);
}

/** Cuts content strictly within maxCharacters budget, returning status and optional external notice. */
export function truncateStrictWithStatus(
  text: string,
  maxCharacters: number,
  options?: TruncateOptions,
): TruncatedText {
  if (text.length <= maxCharacters) {
    return { text, truncated: false, notice: '' };
  }
  if (maxCharacters < 60) {
    return { text: text.slice(0, maxCharacters), truncated: true, notice: '' };
  }

  const style = options?.noticeStyle ?? 'tool';
  const external = options?.externalNotice === true;
  const formatInline = (keptLength: number): string => (
    `\n\n${buildTruncationNotice(keptLength, text.length, maxCharacters, style)}\n`
  );

  const sampleNotice = external
    ? buildTruncationNotice(maxCharacters, text.length, maxCharacters, style)
    : formatInline(maxCharacters);
  const available = Math.max(0, maxCharacters - sampleNotice.length);
  let kept = cutAtLineBoundary(text, available);

  if (external) {
    let notice = buildTruncationNotice(kept.length, text.length, maxCharacters, style);
    if (kept.length + notice.length > maxCharacters) {
      const diff = kept.length + notice.length - maxCharacters;
      kept = kept.slice(0, Math.max(0, kept.length - diff));
      notice = buildTruncationNotice(kept.length, text.length, maxCharacters, style);
    }
    return { text: kept, truncated: true, notice };
  }

  let notice = formatInline(kept.length);
  let totalLength = kept.length + notice.length;

  if (totalLength > maxCharacters) {
    const diff = totalLength - maxCharacters;
    kept = kept.slice(0, Math.max(0, kept.length - diff));
    notice = formatInline(kept.length);
    totalLength = kept.length + notice.length;
  }

  const combined = `${kept}${notice}`;
  return {
    text: combined.length <= maxCharacters ? combined : combined.slice(0, maxCharacters),
    truncated: true,
    notice: '',
  };
}

/** Cuts content strictly within maxCharacters budget, appending a formatted notice when possible. */
export function truncateStrict(
  text: string,
  maxCharacters: number,
  options?: TruncateOptions,
): string {
  return truncateStrictWithStatus(text, maxCharacters, options).text;
}
