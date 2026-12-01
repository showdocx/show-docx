import { realpath } from 'node:fs/promises';
import * as path from 'node:path';
import * as vscode from 'vscode';
import { DOCUMENT_EXTENSIONS } from '../../shared/documentExtensions';
import { DocxFileTooLargeError, InvalidDocxError } from '../errors';
import { convertDocxToText } from '../text/docxText';
import { readDocumentStructure } from '../text/documentStructure';
import { appendAnnotationsWithStatus } from './chatPrompt';
import type { BoundedDocumentText } from './chatPrompt';
import { formatToolDocumentResult, sanitizeDocumentName } from './lmBoundary';
import {
  ToolInputError,
  containedCandidates,
  parseReadDocxInput,
  resolveDocxCandidates,
  truncateStrictWithStatus,
} from './readDocxInput';
import type { RealPath } from './readDocxInput';
import { getLog } from '../log';
import { loadDocxPackage } from '../docxLoader';
import type { ZipValidationOptions } from '../docxLoader';

/**
 * Lets an AI agent already running in the user's editor read a Word document
 * (`.docx`, `.docm`, `.dotx`, `.dotm`). Without it an agent opens a Word
 * document, sees a ZIP, and gives up.
 *
 * ShowDocx calls no model and sends nothing anywhere: the user's own agent asks
 * this extension for text it already knows how to produce. The privacy claim in
 * the README is unaffected.
 *
 * The API landed in VS Code 1.95 and `engines` is deliberately pinned at 1.85
 * (see #6, where raising it hid a release from everyone below), so both the
 * types and the registration are handled by feature detection at runtime.
 */

export const READ_DOCX_TOOL = 'showdocx_readDocx';

/* --------------------------------------------------------------------------
 * The slice of the VS Code 1.95+ API this uses, declared locally because the
 * pinned @types/vscode does not describe it.
 * ----------------------------------------------------------------------- */

interface ToolInvocationOptions {
  readonly input?: unknown;
}

interface LanguageModelApi {
  readonly lm?: {
    registerTool?(name: string, tool: unknown): vscode.Disposable;
  };
  readonly LanguageModelToolResult?: new (content: unknown[]) => unknown;
  readonly LanguageModelTextPart?: new (value: string) => unknown;
}

export interface ReadDocxHost {
  /** The folders a document may be read from. */
  workspaceFolders(): readonly string[];
  read(uri: vscode.Uri): Promise<Uint8Array>;
  zipValidationOptions?(): ZipValidationOptions;
  /** Resolves links; the real file system unless a test stands in for it. */
  realpath?: RealPath;
}

interface ResolvedToolApi {
  readonly registerTool: (name: string, tool: unknown) => vscode.Disposable;
  readonly Result: new (content: unknown[]) => unknown;
  readonly TextPart: new (value: string) => unknown;
}

/**
 * The tool API, if this VS Code has all of it. Undefined on 1.85 through 1.94,
 * which is a supported version rather than a failure — the viewer is unaffected.
 * Every piece is checked: a partial API would fail at invocation instead, where
 * the user would see it as the tool being broken.
 */
export function resolveToolApi(candidate: unknown): ResolvedToolApi | undefined {
  const api = candidate as LanguageModelApi | undefined;
  const registerTool = api?.lm?.registerTool;
  const Result = api?.LanguageModelToolResult;
  const TextPart = api?.LanguageModelTextPart;
  if (
    typeof registerTool !== 'function'
    || typeof Result !== 'function'
    || typeof TextPart !== 'function'
  ) {
    return undefined;
  }
  return { registerTool: registerTool.bind(api?.lm), Result, TextPart };
}

function throwIfCancelled(token?: vscode.CancellationToken): void {
  if (!token?.isCancellationRequested) {
    return;
  }
  const Ctor = (vscode as unknown as { CancellationError?: new () => Error }).CancellationError;
  if (typeof Ctor === 'function') {
    throw new Ctor();
  }
  const error = new Error('Canceled');
  error.name = 'CancellationError';
  throw error;
}

function isCancellationError(error: unknown): boolean {
  if (!error || typeof error !== 'object') {
    return false;
  }
  const Ctor = (vscode as unknown as { CancellationError?: new () => Error }).CancellationError;
  if (typeof Ctor === 'function' && error instanceof Ctor) {
    return true;
  }
  return (error as { name?: unknown }).name === 'CancellationError';
}

function isPermissionError(error: unknown): boolean {
  if (!error || typeof error !== 'object') {
    return false;
  }
  const code = (error as { code?: unknown }).code;
  return code === 'EACCES' || code === 'EPERM' || code === 'NoPermissions';
}

export async function readDocxForModel(
  input: unknown,
  host: ReadDocxHost,
  token?: vscode.CancellationToken,
): Promise<string> {
  throwIfCancelled(token);
  const request = parseReadDocxInput(input);
  const folders = host.workspaceFolders();
  if (folders.length === 0) {
    throw new ToolInputError('ShowDocx reads documents from an open workspace, and none is open.');
  }

  const requested = resolveDocxCandidates(request.filePath, folders);
  if (requested.length === 0) {
    throw new ToolInputError(
      `"${request.filePath}" is outside this workspace. ShowDocx only reads documents inside it.`,
    );
  }
  // Links followed: a path inside the workspace may lead outside it.
  const candidates = await containedCandidates(requested, folders, host.realpath ?? realpath);
  throwIfCancelled(token);

  let lastPermissionError: unknown;
  for (const candidate of candidates) {
    throwIfCancelled(token);
    const uri = vscode.Uri.file(candidate);
    let data: Uint8Array;
    try {
      data = await host.read(uri);
    } catch (error: unknown) {
      if (error instanceof DocxFileTooLargeError || error instanceof InvalidDocxError) {
        getLog().warn(`Could not read ${path.basename(candidate)} for the language model: ${error.message}`);
        throw new ToolInputError(`ShowDocx could not read "${request.filePath}": ${error.message}`);
      }
      getLog().warn(`Reading ${path.basename(candidate)} for the language model failed.`, error);
      if (isPermissionError(error)) {
        lastPermissionError = error;
      }
      continue;
    }
    throwIfCancelled(token);

    // One validated package serves both the text and the annotations, under
    // the same limits, rather than the archive being opened once for each.
    const docx = await loadDocxPackage(data, host.zipValidationOptions?.());
    throwIfCancelled(token);
    const { text: bodyText, messages } = await convertDocxToText(docx, { stableOrderedNumbers: false });
    throwIfCancelled(token);

    for (const message of messages) {
      getLog().warn(`${path.basename(candidate)}: ${message}`);
    }

    let bounded: BoundedDocumentText;
    if (request.includeAnnotations !== false) {
      try {
        const structure = await readDocumentStructure(docx);
        throwIfCancelled(token);
        bounded = appendAnnotationsWithStatus(bodyText, structure, request.maxCharacters, {
          noticeStyle: 'tool',
          externalNotice: true,
        });
      } catch (error: unknown) {
        if (isCancellationError(error) || token?.isCancellationRequested) {
          throw error;
        }
        getLog().warn(`Reading annotations from ${path.basename(candidate)} failed.`, error);
        bounded = truncateStrictWithStatus(bodyText, request.maxCharacters, {
          noticeStyle: 'tool',
          externalNotice: true,
        });
      }
    } else {
      bounded = truncateStrictWithStatus(bodyText, request.maxCharacters, {
        noticeStyle: 'tool',
        externalNotice: true,
      });
    }

    return formatToolDocumentResult(path.basename(candidate), bounded);
  }

  if (lastPermissionError !== undefined) {
    throw new ToolInputError(
      `ShowDocx could not read "${request.filePath}" due to a permission error. Check file permissions and the ShowDocx log.`,
    );
  }

  throw new ToolInputError(
    `ShowDocx could not read "${request.filePath}". Check the path is a Word document (${DOCUMENT_EXTENSIONS.join(', ')}) in this workspace.`,
  );
}

/**
 * Registers the tool when the running VS Code has the API, and reports that it
 * did not when it does not. An older VS Code simply keeps the viewer it has.
 */
export function registerReadDocxTool(host: ReadDocxHost): vscode.Disposable | undefined {
  const api = resolveToolApi(vscode);
  if (!api) {
    getLog().info(
      'This version of VS Code has no language model tool API, so ShowDocx did not register one.',
    );
    return undefined;
  }
  const { Result, TextPart } = api;

  const tool = {
    invoke: async (options: ToolInvocationOptions, token?: vscode.CancellationToken) => {
      const text = await readDocxForModel(options.input, host, token);
      return new Result([new TextPart(text)]);
    },
    prepareInvocation: (options: ToolInvocationOptions, _token?: vscode.CancellationToken) => {
      const raw = (options.input ?? {}) as { filePath?: unknown };
      const rawName = typeof raw.filePath === 'string' ? path.basename(raw.filePath) : '';
      const name = sanitizeDocumentName(rawName) || 'a document';
      return { invocationMessage: `Reading ${name}` };
    },
  };

  try {
    const registration = api.registerTool(READ_DOCX_TOOL, tool);
    getLog().info(`Registered the ${READ_DOCX_TOOL} language model tool.`);
    return registration;
  } catch (error: unknown) {
    // Registration also fails when the manifest contribution is unknown to this
    // VS Code. That is not a reason to fail activation of the viewer.
    getLog().warn(`Registering the ${READ_DOCX_TOOL} tool failed.`, error);
    return undefined;
  }
}
