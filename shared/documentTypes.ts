/**
 * Pure document, viewer, and setting types shared by the extension host and the
 * webview. Kept free of DOM and VS Code dependencies.
 */

export type RenderMode = 'visual' | 'text';

/** Describes what was copied through the host clipboard bridge so status feedback names it accurately. */
export type CopyKind = 'selection' | 'link' | 'table-markdown' | 'table-tsv' | 'comments';

export const COPY_KINDS: readonly CopyKind[] = [
  'selection',
  'link',
  'table-markdown',
  'table-tsv',
  'comments',
];

export function isCopyKind(value: unknown): value is CopyKind {
  return typeof value === 'string' && (COPY_KINDS as readonly string[]).includes(value);
}

/** The class docx-preview is configured with; every rendered name derives from it. */
export const VISUAL_CLASS = 'showdocx-visual';

/** A paragraph style the document declares as a heading. */
export interface HeadingStyle {
  /** The style id, which is what docx-preview turns into a class name. */
  readonly styleId: string;
  readonly name: string;
  /** 1 to 9, as a reader would number them. */
  readonly level: number;
}

/** A comment the document records, read from its own comments part. */
export interface DocumentComment {
  readonly id: string;
  readonly author: string;
  readonly initials?: string;
  readonly date?: string;
  readonly text: string;
  /** The visible body text the comment is anchored on. */
  readonly anchorText?: string;
  /** Marked done in Word. Only documents that record it say so. */
  readonly resolved?: boolean;
  /** The comment this one replies to, where the document records a thread. */
  readonly replyTo?: string;
}

/** A tracked insertion or deletion the document records. */
export interface DocumentRevision {
  readonly type: 'insertion' | 'deletion';
  /** The revision's `w:id`, which docx-preview writes onto its element. */
  readonly id?: string;
  readonly author: string;
  readonly date?: string;
  readonly text: string;
}

export interface DocumentStructure {
  readonly headingStyles: HeadingStyle[];
  readonly comments: DocumentComment[];
  /** Comment ids in the order they are anchored in the body. */
  readonly commentOrder: string[];
  readonly revisions: DocumentRevision[];
}

/** The ground the page is drawn on in Visual mode. */
export type PageTheme = 'paper' | 'sepia' | 'dark';

export const PAGE_THEMES: readonly PageTheme[] = ['paper', 'sepia', 'dark'];

export const PAGE_THEME_LABELS: Record<PageTheme, string> = {
  paper: 'Paper',
  sepia: 'Sepia',
  dark: 'Dark',
};

/** A zoom that is maintained against the panel size rather than a fixed level. */
export type FitMode = 'none' | 'width' | 'page';

export const FIT_MODE_LABELS: Record<FitMode, string> = {
  none: '100%',
  width: 'Fit width',
  page: 'Fit page',
};

/** What a document's package states about itself. Every field is optional. */
export interface DocumentProperties {
  readonly title?: string;
  readonly subject?: string;
  readonly creator?: string;
  readonly lastModifiedBy?: string;
  readonly created?: string;
  readonly modified?: string;
  readonly revision?: string;
  readonly keywords?: string;
  readonly description?: string;
  readonly category?: string;
  readonly application?: string;
  readonly template?: string;
  readonly company?: string;
  /**
   * The page count Word recorded when it last saved. Absent from documents
   * written by anything else, and stale the moment another tool edits them —
   * which is why it is weighed against the pages the viewer rendered.
   */
  readonly pages?: number;
}

/** What the host read out of the package for one transfer. */
export interface DocumentDetails {
  /** The transfer it was read for; absent from a host that does not say. */
  readonly transferId?: number;
  readonly properties?: DocumentProperties;
  readonly structure?: DocumentStructure;
}

export interface ViewerSettings {
  readonly defaultMode: RenderMode;
  readonly defaultZoom: number;
  readonly defaultPageTheme: PageTheme;
  readonly maxFileSizeMb: number;
  readonly autoReload: boolean;
}

export interface ViewerState {
  readonly mode: RenderMode;
  readonly zoom: number;
  readonly scrollTop: number;
  readonly pageTheme: PageTheme;
  readonly fitMode: FitMode;
}

export interface DocumentMeta {
  readonly transferId: number;
  readonly fileName: string;
  readonly fileSize: number;
  readonly settings: ViewerSettings;
  readonly reload: boolean;
  /** Where this document was last left, from a previous session. */
  readonly savedState?: ViewerState;
  readonly query?: string;
  readonly properties?: DocumentProperties;
  readonly page?: number;
  readonly structure?: DocumentStructure;
}
