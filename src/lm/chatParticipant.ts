import * as path from 'node:path';
import * as vscode from 'vscode';
import {
  MAX_DOCUMENT_CHARACTERS,
  buildPrompt,
  formatDocumentAnnotations,
  toMessageTexts,
} from './chatPrompt';
import {
  createChatMarkdownSanitizer,
  escapeMarkdownInline,
  sanitizeDocumentName,
} from './lmBoundary';
import { convertDocxToText } from '../text/docxText';
import { readDocumentStructure } from '../text/documentStructure';
import type { DocumentStructure } from '../text/documentStructure';
import { getLog } from '../log';
import { loadDocxPackage } from '../docxLoader';
import type { ZipValidationOptions } from '../docxLoader';

/**
 * An `@docx` chat participant: ask questions about the Word document you have
 * open, in the chat panel the editor already has.
 *
 * The reason to read a long document is usually to summarize it or pull one
 * thing out of it. ShowDocx does not call a model — it hands the document to
 * the model the user's own chat is already using, so this costs the project
 * nothing and sends nothing anywhere ShowDocx chose.
 *
 * Like the language model tool, the API is newer than the `engines` floor, so
 * everything here is feature-detected and simply absent on an older editor.
 */

export const CHAT_PARTICIPANT = 'showdocx.docx';

export interface ChatDocumentHost {
  /** The document in the focused viewer, if one is open. */
  activeDocument(): vscode.Uri | undefined;
  read(uri: vscode.Uri): Promise<Uint8Array>;
  zipValidationOptions?(): ZipValidationOptions;
}

/* --------------------------------------------------------------------------
 * The slice of the chat API this uses, declared locally because the pinned
 * @types/vscode does not describe it.
 * ----------------------------------------------------------------------- */

interface ChatRequest {
  readonly prompt: string;
  readonly model?: ChatModel;
}

interface ChatModel {
  sendRequest(
    messages: unknown[],
    options: unknown,
    token: vscode.CancellationToken,
  ): Promise<{ text: AsyncIterable<string> }>;
}

interface ChatResponseStream {
  markdown(value: string): void;
  reference?(value: vscode.Uri): void;
  progress?(value: string): void;
}

interface ChatParticipant {
  iconPath?: vscode.Uri;
}

interface ChatApi {
  readonly chat?: {
    createChatParticipant?(
      id: string,
      handler: (
        request: ChatRequest,
        context: unknown,
        stream: ChatResponseStream,
        token: vscode.CancellationToken,
      ) => Promise<void>,
    ): ChatParticipant & vscode.Disposable;
  };
  readonly lm?: {
    selectChatModels?(selector?: unknown): PromiseLike<ChatModel[]>;
  };
  readonly LanguageModelChatMessage?: {
    User(content: string): unknown;
  };
}

interface ResolvedChatApi {
  readonly create: NonNullable<NonNullable<ChatApi['chat']>['createChatParticipant']>;
  readonly selectModels: NonNullable<NonNullable<ChatApi['lm']>['selectChatModels']>;
  readonly userMessage: (content: string) => unknown;
}

/**
 * The chat API, if this VS Code has all of it. Every piece is checked: half an
 * API would fail when someone asked a question, which reads as the feature
 * being broken rather than unavailable.
 */
export function resolveChatApi(candidate: unknown): ResolvedChatApi | undefined {
  const api = candidate as ChatApi | undefined;
  const create = api?.chat?.createChatParticipant;
  const selectModels = api?.lm?.selectChatModels;
  const message = api?.LanguageModelChatMessage;
  if (
    typeof create !== 'function'
    || typeof selectModels !== 'function'
    || typeof message?.User !== 'function'
  ) {
    return undefined;
  }
  return {
    create: create.bind(api?.chat),
    selectModels: selectModels.bind(api?.lm),
    userMessage: (content: string) => message.User(content),
  };
}

export function registerChatParticipant(
  context: vscode.ExtensionContext,
  host: ChatDocumentHost,
): vscode.Disposable | undefined {
  const api = resolveChatApi(vscode);
  if (!api) {
    getLog().info('This version of VS Code has no chat API, so ShowDocx registered no participant.');
    return undefined;
  }

  try {
    const participant = api.create(CHAT_PARTICIPANT, async (request, _context, stream, token) => {
      await answer(request, stream, token, host, api);
    });
    participant.iconPath = vscode.Uri.joinPath(context.extensionUri, 'media', 'icon.png');
    getLog().info(`Registered the @docx chat participant (${CHAT_PARTICIPANT}).`);
    return participant;
  } catch (error: unknown) {
    getLog().warn('Registering the @docx chat participant failed.', error);
    return undefined;
  }
}

async function answer(
  request: ChatRequest,
  stream: ChatResponseStream,
  token: vscode.CancellationToken,
  host: ChatDocumentHost,
  api: ResolvedChatApi,
): Promise<void> {
  const uri = host.activeDocument();
  if (!uri) {
    stream.markdown('Open a Word document in ShowDocx first, then ask me about it.');
    return;
  }

  const name = sanitizeDocumentName(path.basename(uri.path)) || 'document';
  const safeMarkdownName = escapeMarkdownInline(name);
  stream.reference?.(uri);
  stream.progress?.(`Reading ${name}...`);

  let converted: string;
  let structure: DocumentStructure | undefined;
  try {
    if (token.isCancellationRequested) {
      return;
    }
    const data = await host.read(uri);
    if (token.isCancellationRequested) {
      return;
    }
    // One validated package serves both the text and the annotations, under
    // the same limits, rather than the archive being opened once for each.
    const docx = await loadDocxPackage(data, host.zipValidationOptions?.());
    if (token.isCancellationRequested) {
      return;
    }
    ({ text: converted } = await convertDocxToText(docx, {
      stableOrderedNumbers: false,
    }));
    if (token.isCancellationRequested) {
      return;
    }
    try {
      structure = await readDocumentStructure(docx);
    } catch (error: unknown) {
      getLog().warn(`Reading annotations from ${name} for the chat participant failed.`, error);
    }
  } catch (error: unknown) {
    getLog().error(`Reading ${name} for the chat participant failed.`, error);
    stream.markdown(`I could not read **${safeMarkdownName}**. The ShowDocx log has the details.`);
    return;
  }

  if (token.isCancellationRequested) {
    return;
  }

  if (converted.trim() === '' && formatDocumentAnnotations(structure) === '') {
    stream.markdown(`**${safeMarkdownName}** has no readable text in it.`);
    return;
  }

  // The model is the one the user's chat is already using, or whatever their
  // own subscription offers. ShowDocx never picks a vendor for them.
  const model = request.model ?? (await api.selectModels())[0];
  if (!model) {
    stream.markdown('No language model is available in this editor, so I cannot answer.');
    return;
  }

  if (token.isCancellationRequested) {
    return;
  }

  const prompt = buildPrompt(name, converted, request.prompt, MAX_DOCUMENT_CHARACTERS, structure);
  if (prompt.truncated) {
    stream.markdown(`*${safeMarkdownName} is long, so I read the first part of it.*\n\n`);
  }

  try {
    const response = await model.sendRequest(
      toMessageTexts(prompt).map((content) => api.userMessage(content)),
      {},
      token,
    );
    const sanitizer = createChatMarkdownSanitizer();
    for await (const fragment of response.text) {
      if (token.isCancellationRequested) {
        return;
      }
      const safe = sanitizer.push(fragment);
      if (safe !== '') {
        stream.markdown(safe);
      }
    }
    if (!token.isCancellationRequested) {
      const tail = sanitizer.flush();
      if (tail !== '') {
        stream.markdown(tail);
      }
    }
  } catch (error: unknown) {
    getLog().error('The chat request failed.', error);
    stream.markdown('The language model could not answer that. The ShowDocx log has the details.');
  }
}
