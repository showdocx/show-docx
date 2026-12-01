import { isCopyKind } from './documentTypes';
import type {
  CopyKind,
  DocumentProperties,
  DocumentStructure,
  ViewerSettings,
  ViewerState,
} from './documentTypes';

/**
 * Typed message protocol between the extension host and the document webview.
 * Both sides import the same discriminated unions so message shapes cannot drift.
 */

export type SimpleHostCommandType =
  | 'zoomIn'
  | 'zoomOut'
  | 'zoomReset'
  | 'fitWidth'
  | 'fitPage'
  | 'toggleMode'
  | 'cyclePageTheme'
  | 'showProperties'
  | 'requestExportHtml'
  | 'requestExportMarkdown'
  | 'requestExportPdf'
  | 'requestCopyMarkdown'
  | 'requestCopyText';

export interface SimpleHostCommandMessage {
  readonly type: SimpleHostCommandType;
}

export interface DocumentMessage {
  readonly type: 'document';
  readonly transferId: number;
  readonly fileName: string;
  readonly fileSize: number;
  readonly settings: ViewerSettings;
  readonly reload?: boolean;
  readonly savedState?: ViewerState;
  /** The document bytes: binary from VS Code, base64 from an older host or a test. */
  readonly data: string | Uint8Array | ArrayBuffer;
}

export interface DocumentStartMessage {
  readonly type: 'documentStart';
  readonly transferId: number;
  readonly fileName: string;
  readonly fileSize: number;
  readonly settings: ViewerSettings;
  readonly reload?: boolean;
  readonly savedState?: ViewerState;
  readonly totalChunks: number;
}

export interface DocumentChunkMessage {
  readonly type: 'documentChunk';
  readonly transferId: number;
  readonly index: number;
  readonly data: string | Uint8Array | ArrayBuffer;
}

export interface DocumentEndMessage {
  readonly type: 'documentEnd';
  readonly transferId: number;
}

export interface HostErrorMessage {
  readonly type: 'hostError';
  readonly message?: string;
}

export interface SettingsChangedMessage {
  readonly type: 'settingsChanged';
  readonly settings: ViewerSettings;
}

export interface DocumentDetailsMessage {
  readonly type: 'documentDetails';
  readonly transferId?: number;
  readonly properties?: DocumentProperties;
  readonly structure?: DocumentStructure;
}

export interface GoToPageMessage {
  readonly type: 'goToPage';
  readonly page: number;
}

export interface SearchMessage {
  readonly type: 'search';
  readonly query?: string;
  readonly index?: number;
}

/** Messages posted from the extension host to the webview. */
export type HostToWebviewMessage =
  | DocumentMessage
  | DocumentStartMessage
  | DocumentChunkMessage
  | DocumentEndMessage
  | HostErrorMessage
  | SettingsChangedMessage
  | DocumentDetailsMessage
  | GoToPageMessage
  | SearchMessage
  | SimpleHostCommandMessage;

/** Messages posted from the webview to the extension host. */
export type WebviewToHostMessage =
  | { readonly type: 'ready' }
  | { readonly type: 'retry' }
  | { readonly type: 'exportHtml'; readonly html: string }
  | { readonly type: 'exportMarkdown' }
  | { readonly type: 'copyMarkdown' }
  | { readonly type: 'copyText' }
  | { readonly type: 'exportPdf'; readonly html: string }
  | {
    readonly type: 'documentStats';
    /** Pages the viewer rendered, which only Visual mode can know. */
    readonly pages: number;
    /** Which transfer a report is about, so one about an older render is ignored. */
    readonly transferId?: number;
  }
  | {
    readonly type: 'copySelection';
    /** Text the reader selected, for the actions offered on a selection. */
    readonly text: string;
    /** Categorizes a clipboard copy so the status bar labels what was copied. */
    readonly kind?: CopyKind;
  }
  | { readonly type: 'searchWorkspaceFor'; readonly text: string }
  | { readonly type: 'requestGoToPage'; readonly pages?: number }
  | {
    readonly type: 'persistState';
    /** Where the reader is in the document. Validated before it is stored. */
    readonly state: ViewerState;
  }
  | { readonly type: 'openExternal'; readonly href: string }
  | {
    readonly type: 'error';
    readonly message?: string;
    /** Raw diagnostic text for the log channel. Never shown to the user. */
    readonly detail?: string;
  };

/**
 * Validates and narrows an untrusted message received from the webview before
 * the host handles it. Returns undefined for unknown or malformed messages.
 */
export function parseWebviewMessage(raw: unknown): WebviewToHostMessage | undefined {
  if (typeof raw !== 'object' || raw === null) {
    return undefined;
  }
  const candidate = raw as Record<string, unknown>;
  const type = candidate.type;
  if (typeof type !== 'string') {
    return undefined;
  }

  switch (type) {
    case 'ready':
    case 'retry':
    case 'exportMarkdown':
    case 'copyMarkdown':
    case 'copyText':
      return { type };
    case 'exportHtml':
      return typeof candidate.html === 'string'
        ? { type, html: candidate.html }
        : undefined;
    case 'exportPdf':
      return typeof candidate.html === 'string'
        ? { type, html: candidate.html }
        : undefined;
    case 'documentStats':
      return typeof candidate.pages === 'number'
        ? {
          type,
          pages: candidate.pages,
          ...(typeof candidate.transferId === 'number' ? { transferId: candidate.transferId } : {}),
        }
        : undefined;
    case 'copySelection':
      return typeof candidate.text === 'string'
        ? {
          type,
          text: candidate.text,
          ...(isCopyKind(candidate.kind) ? { kind: candidate.kind } : {}),
        }
        : undefined;
    case 'searchWorkspaceFor':
      return typeof candidate.text === 'string'
        ? { type, text: candidate.text }
        : undefined;
    case 'requestGoToPage':
      return {
        type,
        ...(typeof candidate.pages === 'number' ? { pages: candidate.pages } : {}),
      };
    case 'persistState':
      return {
        type,
        // Validated and bounded by DocumentStateStore.set before persisting.
        state: candidate.state as ViewerState,
      };
    case 'openExternal':
      return typeof candidate.href === 'string'
        ? { type, href: candidate.href }
        : undefined;
    case 'error':
      return {
        type,
        ...(typeof candidate.message === 'string' ? { message: candidate.message } : {}),
        ...(typeof candidate.detail === 'string' ? { detail: candidate.detail } : {}),
      };
    default:
      return undefined;
  }
}
