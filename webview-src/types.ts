import type { HostToWebviewMessage, WebviewToHostMessage } from '../shared/protocol';

export {
  COPY_KINDS,
  FIT_MODE_LABELS,
  PAGE_THEMES,
  PAGE_THEME_LABELS,
  VISUAL_CLASS,
  isCopyKind,
} from '../shared/documentTypes';
export type {
  CopyKind,
  DocumentComment,
  DocumentDetails,
  DocumentMeta,
  DocumentProperties,
  DocumentRevision,
  DocumentStructure,
  FitMode,
  HeadingStyle,
  PageTheme,
  RenderMode,
  ViewerSettings,
  ViewerState,
} from '../shared/documentTypes';
export type {
  DocumentChunkMessage,
  DocumentDetailsMessage,
  DocumentEndMessage,
  DocumentMessage,
  DocumentStartMessage,
  GoToPageMessage,
  HostErrorMessage,
  HostToWebviewMessage,
  SearchMessage,
  SettingsChangedMessage,
  SimpleHostCommandMessage,
  SimpleHostCommandType,
  WebviewToHostMessage,
} from '../shared/protocol';

export type IncomingMessage = HostToWebviewMessage;
export type OutgoingMessage = WebviewToHostMessage;

export interface VsCodeApi<T> {
  getState(): T | undefined;
  setState(state: T): void;
  postMessage(message: OutgoingMessage): void;
}

declare global {
  function acquireVsCodeApi<T>(): VsCodeApi<T>;
}
