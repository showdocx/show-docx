import '@vscode/codicons/dist/codicon.css';
import { renderAsync } from 'docx-preview';
import DOMPurify from 'dompurify';
import JSZip from 'jszip';
import * as mammoth from 'mammoth';
import './styles.css';
import { CommentsController, clearVisualCommentHighlights } from './comments';
import { getButton, getElement, getScrollRatio, scrollTopFromRatio } from './dom';
import { createExportDocument, createPrintDocument } from '../shared/exportDocument';
import { composeTextRenderWarnings } from '../shared/renderWarnings';
import { ContextMenu, readSelection } from './contextMenu';
import { OutlineController, buildTextStyleMap, parseHeadingStylesXml } from './outline';
import { PageIndicator } from './pages';
import { PropertiesController } from './properties';
import { VisualRenderGuard } from './renderGuard';
import {
  createPurifyConfig,
  isExternalLink,
  linkTarget,
  neutralizeLinks,
  sanitizeVmlStyle,
  withoutExternalCssUrls,
} from './sanitize';
import { SearchController } from './search';
import { StateManager } from './stateManager';
import { Toolbar } from './toolbar';
import { VISUAL_CLASS } from './types';
import type {
  DocumentChunkMessage,
  DocumentDetails,
  DocumentMessage,
  DocumentMeta,
  DocumentStartMessage,
  HeadingStyle,
  IncomingMessage,
  PageTheme,
  RenderMode,
  ViewerSettings,
  ViewerState,
} from './types';
import { ZoomController } from './zoom';

const vscode = acquireVsCodeApi<ViewerState>();
const state = new StateManager(vscode);
const viewport = getElement('viewport');
viewport.tabIndex = -1;
const loading = getElement('loading');
const loadingLabel = getElement('loading-label');
const progressTrack = document.getElementById('progress-track');
const progressBar = getElement('progress-bar');
const errorState = getElement('error-state');
const errorMessage = getElement('error-message');
const zoomFrame = getElement('zoom-frame');
const zoomSurface = getElement('zoom-surface');
const visualContainer = getElement('visual-container');
const textContainer = getElement('text-container');

const app = getElement('app');

let settings: ViewerSettings = {
  defaultMode: 'visual',
  defaultZoom: 100,
  defaultPageTheme: 'paper',
  maxFileSizeMb: 100,
  autoReload: true,
};
/**
 * The document bytes, shared by every renderer and exporter. Neither docx-preview
 * nor mammoth detaches or mutates what it is given — the "renders repeatedly from
 * one buffer" test holds them to that — so passing it directly avoids a full copy
 * per render and per export.
 */
let currentBuffer: ArrayBuffer | undefined;
let currentMeta: DocumentMeta | undefined;
let renderGeneration = 0;
let visualRendered = false;
/** Set once Visual mode has failed, so an export does not retry a render that cannot work. */
let visualFailed = false;
let textRendered = false;
let exportedTextHtml = '';
let renderWarnings: string[] = [];
let currentHeadingStyles: HeadingStyle[] = [];
let detailsReceived = false;
let textRenderedStyleMapKey = '';
let chunkTransfer: {
  meta: DocumentMeta;
  totalChunks: number;
  chunks: Array<Uint8Array | undefined>;
} | undefined;
let scrollTimer: number | undefined;
let scrollSpyFrame: number | undefined;
let pendingScrollRestoreFrame: number | undefined;
let pendingModeSwitchScrollRatio: number | undefined;
let transferWatchdog: number | undefined;
/**
 * What the host read out of the package, held until the document it belongs to
 * has arrived. The host reads it while the document is still being sent, so for
 * a large document it can land first — and accepting the document clears it.
 */
let pendingDetails: DocumentDetails | undefined;
/**
 * The tail of the render queue. docx-preview clears the container it renders
 * into and fills it later, so two renders at once — a reload while one is still
 * running, an export while switching mode — could leave the slower, older one
 * on screen. Every render waits for the one before it.
 */
let renderQueue: Promise<unknown> = Promise.resolve();

/** A chunked transfer that makes no progress for this long is treated as failed. */
const TRANSFER_TIMEOUT_MS = 30_000;

const VISUAL_FALLBACK_WARNING = 'Visual mode could not render this document. Showing text view instead.';

const TRACKED_CHANGES_WARNING = 'This document contains tracked changes. The text view and the HTML and Markdown exports show them as accepted.';

const getActiveContainer = (): HTMLElement => (state.value.mode === 'visual' ? visualContainer : textContainer);

const search = new SearchController(getActiveContainer);
const outline = new OutlineController(getActiveContainer, (isOpen) => {
  if (isOpen) {
    comments.close();
    properties.close();
  }
});
const comments = new CommentsController(
  getActiveContainer,
  (isOpen) => {
    if (isOpen) {
      outline.close();
      properties.close();
    }
  },
  (markdown) => vscode.postMessage({ type: 'copySelection', text: markdown, kind: 'comments' }),
);
const properties = new PropertiesController((isOpen) => {
  if (isOpen) {
    outline.close();
    comments.close();
  }
});

const toolbar = new Toolbar({
  onModeChange: (mode) => {
    void switchMode(mode);
  },
  onZoomIn: () => zoom.zoomIn(),
  onZoomOut: () => zoom.zoomOut(),
  onZoomReset: () => zoom.reset(),
  onExport: () => {
    void exportHtml();
  },
  onExportMarkdown: () => {
    askHostFor('exportMarkdown');
  },
  onCopyMarkdown: () => {
    askHostFor('copyMarkdown');
  },
  onCopyText: () => {
    askHostFor('copyText');
  },
  onExportPdf: () => {
    void exportPdf();
  },
  onSearchToggle: () => {
    search.toggle();
  },
  onCyclePageTheme: () => {
    applyPageTheme(state.nextPageTheme());
  },
  onCycleFit: () => {
    zoom.setFitMode(zoom.nextFitMode());
  },
});

const pages = new PageIndicator(visualContainer, viewport, () => {
  vscode.postMessage({ type: 'requestGoToPage', pages: pages.count });
});

const contextMenu = new ContextMenu(viewport, {
  copySelection: (text, kind) => vscode.postMessage({ type: 'copySelection', text, kind }),
  findInDocument: (text) => {
    cancelScrollRestore();
    search.open(text);
  },
  searchWorkspace: (text) => vscode.postMessage({ type: 'searchWorkspaceFor', text }),
  copyDocumentAsMarkdown: () => askHostFor('copyMarkdown'),
});

const zoom = new ZoomController(
  viewport,
  zoomSurface,
  state,
  (value, fit) => {
    toolbar.updateZoom(value, fit);
    outline.invalidateLayout();
    pages.invalidateLayout();
  },
);

// A fit is a mode, not a one-shot action: dragging the panel narrower keeps the
// page fitted rather than leaving it at the width the panel used to be.
new ResizeObserver(() => {
  zoom.refit();
  outline.invalidateLayout();
  pages.invalidateLayout();
}).observe(viewport);

viewport.addEventListener('wheel', (event) => {
  zoom.handleWheel(event);
  // passive: false, because a passive listener may not call preventDefault and
  // the editor would zoom underneath the document instead.
}, { passive: false });

// Keep visual comment popovers from clipping off the bottom edge of a page.
visualContainer.addEventListener('mouseover', (event) => {
  const ref = (event.target as Element | null)?.closest?.(`.${VISUAL_CLASS}-comment-ref`);
  if (!ref) {
    return;
  }
  const popover = ref.nextElementSibling;
  const section = ref.closest<HTMLElement>(`section.${VISUAL_CLASS}`);
  if (!(popover instanceof HTMLElement) || !popover.classList.contains(`${VISUAL_CLASS}-comment-popover`) || !section) {
    return;
  }
  popover.classList.remove('popover-above');
  const sectionRect = section.getBoundingClientRect();
  const popoverRect = popover.getBoundingClientRect();
  if (popoverRect.bottom > sectionRect.bottom - 4 && popoverRect.height < ref.getBoundingClientRect().top - sectionRect.top) {
    popover.classList.add('popover-above');
  }
});

toolbar.updateMode(state.value.mode);
applyPageTheme(state.value.pageTheme);
zoom.apply();

/** The messages that carry a document. Only their failure means there is none to show. */
const TRANSFER_MESSAGES: ReadonlySet<string> = new Set(['document', 'documentStart', 'documentChunk', 'documentEnd']);

window.addEventListener('message', (event: MessageEvent<IncomingMessage>) => {
  const type = event.data?.type;
  handleMessage(event.data).catch((error: unknown) => {
    console.error('ShowDocx could not process a host message:', error);
    if (TRANSFER_MESSAGES.has(type) || !isDocumentShown()) {
      abortTransfer(toRenderError(error), toErrorDetail(error));
      return;
    }
    // A command failed — a zoom, a search, a page to go to. The document on
    // screen is still good, so it stays; the host logs what went wrong.
    reportFailure(`ShowDocx could not complete "${type}".`, error);
  });
});

window.addEventListener('keydown', (event) => {
  if (event.isComposing) {
    return;
  }
  if (event.key === 'Escape' && !event.defaultPrevented && search.isOpen) {
    event.preventDefault();
    search.close(true);
    return;
  }
  if (isErrorShown()) {
    return;
  }
  if (event.key === 'F3' && !event.altKey && !event.ctrlKey && !event.metaKey) {
    if (!isDocumentShown()) {
      return;
    }
    event.preventDefault();
    if (search.isOpen) {
      if (event.shiftKey) {
        search.prev();
      } else {
        search.next();
      }
    } else {
      const selected = readSelection(viewport);
      search.open(selected || undefined);
    }
    return;
  }
  if (event.altKey || !(event.ctrlKey || event.metaKey)) {
    return;
  }
  if (event.key === '+' || (event.key === '=' && !event.shiftKey)) {
    event.preventDefault();
    zoom.zoomIn();
  } else if (event.key === '-' && !event.shiftKey) {
    event.preventDefault();
    zoom.zoomOut();
  } else if (event.key === '0' && !event.shiftKey) {
    event.preventDefault();
    zoom.reset();
  } else if ((event.key === 'f' || event.key === 'F') && !event.shiftKey) {
    event.preventDefault();
    const selected = readSelection(viewport);
    search.open(selected || undefined);
  }
  // Ctrl/Cmd+Shift+F is left alone for VS Code global search, and Ctrl/Cmd+P is
  // left alone for VS Code Quick Open. Printing is bound to showDocx.exportPdf.
});

viewport.addEventListener('scroll', () => {
  if (scrollSpyFrame === undefined) {
    scrollSpyFrame = window.requestAnimationFrame(() => {
      scrollSpyFrame = undefined;
      outline.updateActiveFromScroll(viewport);
      pages.syncFromScroll();
    });
  }
  if (scrollTimer !== undefined) {
    window.clearTimeout(scrollTimer);
  }
  scrollTimer = window.setTimeout(() => {
    state.setScrollTop(viewport.scrollTop);
  }, 120);
}, { passive: true });

/**
 * Every link click is decided here, and nowhere else.
 *
 * VS Code's own webview host listens for clicks on the window too, ignores
 * preventDefault, and opens http, https, mailto and vscode links itself —
 * without asking whether the workspace is trusted. So a click is stopped in
 * the capture phase, before it can reach that listener, and only then does
 * ShowDocx choose what to do with it: scroll to a fragment, ask the host to
 * open an external link, or nothing at all.
 */
window.addEventListener('click', (event) => {
  const anchor = findLink(event);
  if (!anchor) {
    return;
  }
  event.preventDefault();
  event.stopPropagation();

  const href = linkTarget(anchor);
  if (href.startsWith('#')) {
    scrollToFragment(href.slice(1));
  } else if (isExternalLink(href)) {
    vscode.postMessage({ type: 'openExternal', href });
  }
}, true);

getButton('retry-button').addEventListener('click', () => {
  showLoading('Reloading document...', 10);
  vscode.postMessage({ type: 'retry' });
});

vscode.postMessage({ type: 'ready' });

async function handleMessage(message: IncomingMessage): Promise<void> {
  switch (message.type) {
    case 'document':
      if (message.data) {
        const meta = readDocumentMeta(message);
        // A single-message document supersedes any transfer still in flight.
        clearTransfer();
        await acceptDocument(toBytes(message.data), meta);
      }
      break;
    case 'documentStart': {
      const meta = readDocumentMeta(message);
      const totalChunks = message.totalChunks ?? 0;
      chunkTransfer = {
        meta,
        totalChunks,
        chunks: new Array<Uint8Array | undefined>(totalChunks),
      };
      armTransferWatchdog();
      toolbar.updateDocument(meta.fileName, meta.fileSize);
      showLoading(
        meta.reload ? 'Reloading document...' : 'Receiving document...',
        5,
      );
      break;
    }
    case 'documentChunk':
      receiveChunk(message);
      break;
    case 'documentEnd':
      if (chunkTransfer && chunkTransfer.meta.transferId === message.transferId) {
        const pending = chunkTransfer;
        clearTransfer();
        const bytes = joinChunks(pending.chunks, pending.meta.fileSize);
        await acceptDocument(bytes, pending.meta);
      }
      break;
    case 'hostError':
      clearTransfer();
      showError(message.message ?? 'ShowDocx could not reload the document.');
      break;
    case 'settingsChanged':
      if (message.settings) {
        // defaultMode and defaultZoom are initial values: changing an unrelated
        // setting must not reset the mode and zoom the user is reading at.
        settings = message.settings;
      }
      break;
    case 'zoomIn':
      if (!isErrorShown()) {
        zoom.zoomIn();
      }
      break;
    case 'zoomOut':
      if (!isErrorShown()) {
        zoom.zoomOut();
      }
      break;
    case 'zoomReset':
      if (!isErrorShown()) {
        zoom.reset();
      }
      break;
    case 'fitWidth':
      if (!isErrorShown()) {
        await applyFitMode('width');
      }
      break;
    case 'fitPage':
      if (!isErrorShown()) {
        await applyFitMode('page');
      }
      break;
    case 'toggleMode':
      if (!isErrorShown()) {
        await switchMode(state.value.mode === 'visual' ? 'text' : 'visual');
      }
      break;
    case 'cyclePageTheme':
      if (!isErrorShown()) {
        applyPageTheme(state.nextPageTheme());
      }
      break;
    case 'documentDetails':
      receiveDetails({
        transferId: message.transferId,
        properties: message.properties,
        structure: message.structure,
      });
      break;
    case 'showProperties':
      if (!isErrorShown()) {
        properties.open();
      }
      break;
    case 'goToPage':
      if (!isErrorShown() && typeof message.page === 'number') {
        cancelScrollRestore();
        pages.goTo(message.page);
      }
      break;
    case 'search':
      if (!isErrorShown()) {
        cancelScrollRestore();
        search.open(message.query, {
          targetIndex: message.index,
          defer: !isActiveViewReady(),
        });
      }
      break;
    case 'requestExportHtml':
      if (!isErrorShown()) {
        await exportHtml();
      }
      break;
    case 'requestExportMarkdown':
      if (!isErrorShown()) {
        askHostFor('exportMarkdown');
      }
      break;
    case 'requestCopyMarkdown':
      if (!isErrorShown()) {
        askHostFor('copyMarkdown');
      }
      break;
    case 'requestCopyText':
      if (!isErrorShown()) {
        askHostFor('copyText');
      }
      break;
    case 'requestExportPdf':
      if (!isErrorShown()) {
        await exportPdf();
      }
      break;
    default:
      break;
  }
}

function receiveChunk(message: DocumentChunkMessage): void {
  if (
    !chunkTransfer
    || chunkTransfer.meta.transferId !== message.transferId
    || message.index === undefined
    || !message.data
  ) {
    return;
  }
  if (message.index < 0 || message.index >= chunkTransfer.totalChunks) {
    return;
  }

  chunkTransfer.chunks[message.index] = toBytes(message.data);
  armTransferWatchdog();
  const received = chunkTransfer.chunks.filter(Boolean).length;
  const percent = 5 + Math.round((received / chunkTransfer.totalChunks) * 45);
  showLoading(`Receiving document... ${received}/${chunkTransfer.totalChunks}`, percent);
}

/**
 * (Re)starts the stall timer for the in-flight chunked transfer. Called on every
 * chunk so a slow but healthy transfer is never cut short.
 */
function armTransferWatchdog(): void {
  clearTransferWatchdog();
  transferWatchdog = window.setTimeout(() => {
    transferWatchdog = undefined;
    if (chunkTransfer) {
      abortTransfer('The document transfer stopped responding. Try reloading the document.');
    }
  }, TRANSFER_TIMEOUT_MS);
}

function clearTransferWatchdog(): void {
  if (transferWatchdog !== undefined) {
    window.clearTimeout(transferWatchdog);
    transferWatchdog = undefined;
  }
}

/** Drops any in-flight chunked transfer and its timer. */
function clearTransfer(): void {
  clearTransferWatchdog();
  chunkTransfer = undefined;
}

/** Fails an in-flight transfer, showing the error state with its retry button. */
function abortTransfer(message: string, detail?: string): void {
  clearTransfer();
  showError(message);
  vscode.postMessage({ type: 'error', message, detail });
}

/** Whether a version of the document has been rendered and can stay on screen. */
function isDocumentShown(): boolean {
  return currentBuffer !== undefined && (visualRendered || textRendered);
}

/** Tells the host about a failure that leaves the document showing, so it is logged. */
function reportFailure(message: string, error: unknown): void {
  vscode.postMessage({ type: 'error', message, detail: toErrorDetail(error) });
}

/**
 * An export that failed. It is not the document that failed, so a preview that
 * is already showing stays where it is; the error page, with its retry button,
 * is only for a document there is nothing of to show.
 */
function failExport(error: unknown, generation: number): void {
  console.error('ShowDocx could not export the document:', error);
  if (generation !== renderGeneration) {
    // A newer version arrived meanwhile; its own render decides what is shown.
    return;
  }
  if (isDocumentShown()) {
    showContent();
    reportFailure('ShowDocx could not export this document.', error);
    return;
  }
  const message = toRenderError(error);
  showError(message);
  vscode.postMessage({ type: 'error', message, detail: toErrorDetail(error) });
}

/**
 * Tells the host how many pages were rendered. Only Visual mode knows: pages
 * are what docx-preview lays out, and Text mode has none.
 */
function reportPageCount(): void {
  if (!visualRendered) {
    return;
  }
  const pages = visualContainer.querySelectorAll('section').length;
  if (pages > 0) {
    vscode.postMessage({ type: 'documentStats', pages, transferId: currentMeta?.transferId });
  }
}

function receiveDetails(details: DocumentDetails): void {
  if (details.transferId === undefined || details.transferId === currentMeta?.transferId) {
    applyDetails(details);
    return;
  }
  // Transfers only ever count up: a later one is the document still on its
  // way, an earlier one belongs to a version this view no longer shows.
  if (details.transferId > (currentMeta?.transferId ?? 0)) {
    pendingDetails = details;
  }
}

function applyDetails(details: DocumentDetails): void {
  const nextHeadingStyles = details.structure?.headingStyles ?? [];
  currentHeadingStyles = nextHeadingStyles;
  detailsReceived = true;
  properties.update(details.properties);
  outline.setHeadingStyles(nextHeadingStyles, true);
  comments.setStructure(details.structure);
  if (textRendered) {
    const nextStyleMapKey = buildTextStyleMap(nextHeadingStyles).join('\n');
    if (nextStyleMapKey !== textRenderedStyleMapKey) {
      textRendered = false;
      if (state.value.mode === 'text' && currentBuffer) {
        void renderMode('text');
      }
    }
  }
}

/** Runs a task once every render queued before it has finished. */
function serialized<T>(task: () => Promise<T>): Promise<T> {
  const run = renderQueue.then(task, task);
  renderQueue = run.catch(() => undefined);
  return run;
}

function applyPageTheme(theme: PageTheme): void {
  state.setPageTheme(theme);
  app.dataset.pageTheme = theme;
  toolbar.updatePageTheme(theme, state.nextPageTheme());
}

async function acceptDocument(bytes: Uint8Array, meta: DocumentMeta): Promise<void> {
  settings = meta.settings;
  state.applyInitialState(settings, meta.savedState);
  applyPageTheme(state.value.pageTheme);
  currentMeta = meta;
  // toBytes and joinChunks normally hand over a Uint8Array that owns its whole
  // buffer, so the common path needs no copy at all. Copy only a partial view.
  currentBuffer = bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength
    ? bytes.buffer as ArrayBuffer
    : bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer;
  cancelScrollRestore();
  pendingModeSwitchScrollRatio = undefined;
  renderGeneration += 1;
  visualRenderGuard.reset();
  clearVisualCommentHighlights();
  zoomFrame.classList.remove('measuring');
  visualRendered = false;
  visualFailed = false;
  textRendered = false;
  exportedTextHtml = '';
  renderWarnings = [];
  currentHeadingStyles = [];
  detailsReceived = false;
  textRenderedStyleMapKey = '';
  visualContainer.replaceChildren();
  textContainer.replaceChildren();
  toolbar.setErrorState(false);
  toolbar.updateDocument(meta.fileName, meta.fileSize);
  toolbar.updateMode(state.value.mode);
  toolbar.updateWarnings([]);
  properties.update(undefined);
  outline.setHeadingStyles([], false);
  comments.setStructure(undefined);
  if (pendingDetails && pendingDetails.transferId === meta.transferId) {
    applyDetails(pendingDetails);
  }
  if (pendingDetails && (pendingDetails.transferId ?? 0) <= meta.transferId) {
    pendingDetails = undefined;
  }
  zoom.apply();
  showLoading(meta.reload ? 'Document changed. Rendering again...' : 'Rendering document...', 55);
  await renderMode(state.value.mode);
}

function cancelScrollRestore(): void {
  if (pendingScrollRestoreFrame !== undefined) {
    window.cancelAnimationFrame(pendingScrollRestoreFrame);
    pendingScrollRestoreFrame = undefined;
  }
}

function isActiveViewReady(): boolean {
  const rendered = state.value.mode === 'visual' ? visualRendered : textRendered;
  return currentBuffer !== undefined
    && rendered
    && !getActiveContainer().classList.contains('hidden')
    && !zoomFrame.classList.contains('hidden');
}

async function applyFitMode(mode: 'width' | 'page'): Promise<void> {
  if (state.value.mode !== 'visual') {
    if (visualFailed) {
      return;
    }
    await switchMode('visual');
  }
  if (state.value.mode === 'visual') {
    zoom.setFitMode(mode);
  }
}

async function switchMode(mode: RenderMode): Promise<void> {
  if (isErrorShown()) {
    return;
  }
  if (mode !== state.value.mode && isActiveViewReady()) {
    pendingModeSwitchScrollRatio = getScrollRatio(
      viewport.scrollTop,
      viewport.scrollHeight,
      viewport.clientHeight,
    );
  }
  state.setMode(mode);
  toolbar.updateMode(mode);
  if (currentBuffer) {
    await renderMode(mode);
  }
}

function renderMode(mode: RenderMode): Promise<void> {
  return serialized(() => renderModeNow(mode));
}

async function renderModeNow(mode: RenderMode): Promise<void> {
  if (!currentBuffer) {
    return;
  }
  const generation = renderGeneration;
  toolbar.setBusy(true);
  showLoading(mode === 'visual' ? 'Rendering page layout...' : 'Creating text view...', 65);

  try {
    if (mode === 'visual' && !visualRendered) {
      renderWarnings = renderWarnings.filter(
        (warning) => !warning.includes(VISUAL_FALLBACK_WARNING),
      );
      // docx-preview requires the container to be attached and laid out;
      // keep it invisible while measuring so half-drawn pages never flash.
      zoomFrame.classList.add('measuring');
      zoomFrame.classList.remove('hidden');
      loading.classList.remove('hidden');
      visualContainer.classList.remove('hidden');
      textContainer.classList.add('hidden');

      try {
        await renderVisual(currentBuffer);
      } catch (visualError: unknown) {
        // Visual rendering failed — fall back to text mode automatically
        console.warn('Visual mode failed, falling back to text mode:', visualError);
        visualFailed = true;
        renderWarnings.push(VISUAL_FALLBACK_WARNING);
        state.setMode('text', false);
        toolbar.updateMode('text');
        mode = 'text' as RenderMode;
        // continue to text rendering below
      } finally {
        if (generation === renderGeneration) {
          zoomFrame.classList.remove('measuring');
        }
      }

      if (generation !== renderGeneration) {
        return;
      }
      if (mode === 'visual') {
        visualRendered = true;
      }
    }
    if (mode === 'text' && !textRendered) {
      await renderText(currentBuffer);
      if (generation !== renderGeneration) {
        return;
      }
      textRendered = true;
    }
    if (state.value.mode !== mode) {
      // The reader switched while this rendered. The render for the mode they
      // chose is queued behind this one and will show it.
      return;
    }

    visualContainer.classList.toggle('hidden', mode !== 'visual');
    textContainer.classList.toggle('hidden', mode !== 'text');
    toolbar.updateWarnings(mode === 'text' ? renderWarnings : []);
    showContent();
    zoom.refit();
    pages.refresh(mode === 'visual');
    reportPageCount();
    outline.refresh();
    comments.refresh();

    cancelScrollRestore();
    const revealedMatch = search.refresh({ scrollToMatch: false });
    outline.updateActiveFromScroll(viewport);
    const savedScrollTop = state.value.scrollTop;
    const modeSwitchRatio = pendingModeSwitchScrollRatio;
    pendingModeSwitchScrollRatio = undefined;
    pendingScrollRestoreFrame = window.requestAnimationFrame(() => {
      pendingScrollRestoreFrame = undefined;
      if (generation !== renderGeneration || state.value.mode !== mode) {
        return;
      }
      // Do not clobber a match reveal with an older saved scroll position.
      if (!revealedMatch) {
        if (modeSwitchRatio !== undefined) {
          const nextScrollTop = scrollTopFromRatio(
            modeSwitchRatio,
            viewport.scrollHeight,
            viewport.clientHeight,
          );
          viewport.scrollTop = nextScrollTop;
          state.setScrollTop(nextScrollTop);
        } else {
          viewport.scrollTop = savedScrollTop;
        }
      }
      outline.updateActiveFromScroll(viewport);
      pages.syncFromScroll();
    });
  } catch (error: unknown) {
    if (generation !== renderGeneration) {
      return;
    }
    console.error('ShowDocx could not render the document:', error);
    const message = toRenderError(error);
    showError(message);
    vscode.postMessage({ type: 'error', message, detail: toErrorDetail(error) });
  } finally {
    toolbar.setBusy(false);
  }
}

async function renderVisual(arrayBuffer: ArrayBuffer): Promise<void> {
  visualContainer.replaceChildren();

  // Create a dedicated style container for docx-preview generated CSS
  let styleEl = document.getElementById('showdocx-docx-styles');
  if (!styleEl) {
    styleEl = document.createElement('div');
    styleEl.id = 'showdocx-docx-styles';
    document.head.appendChild(styleEl);
  }
  styleEl.replaceChildren();

  const options = {
    className: 'showdocx-visual',
    inWrapper: true,
    ignoreWidth: false,
    ignoreHeight: false,
    ignoreFonts: false,
    breakPages: true,
    renderHeaders: true,
    renderFooters: true,
    renderFootnotes: true,
    renderEndnotes: true,
    renderComments: true,
    renderChanges: true,
    useBase64URL: true,
    trimXmlDeclaration: true,
    experimental: true,
    // Follow the page breaks Word recorded when it last laid the document out,
    // so a page here is a page there. The patched docx-preview moves a paragraph
    // that starts a page instead of leaving an empty copy behind, and does not
    // number the second half of a split list item again.
    ignoreLastRenderedPageBreak: false,
  };

  try {
    // First attempt with all features
    await renderAsync(arrayBuffer, visualContainer, styleEl, options);
  } catch (firstError) {
    console.error('First render attempt failed:', firstError);
    // Second attempt: skip headers/footers which can contain problematic XML
    visualContainer.replaceChildren();
    styleEl.replaceChildren();
    try {
      await renderAsync(arrayBuffer, visualContainer, styleEl, {
        ...options,
        renderHeaders: false,
        renderFooters: false,
        renderFootnotes: false,
        renderEndnotes: false,
        renderComments: false,
        renderChanges: false,
      });
    } catch (secondError) {
      console.error('Second render attempt failed:', secondError);
      const firstMsg = firstError instanceof Error ? (firstError.stack || firstError.message) : String(firstError);
      const secondMsg = secondError instanceof Error ? (secondError.stack || secondError.message) : String(secondError);
      throw new Error(`[Attempt 1]: ${firstMsg}\n[Attempt 2]: ${secondMsg}`);
    }
  }
  // The second half of a paragraph split across pages keeps its list's
  // indentation but is not a new item: no marker, and no step of the counter.
  // Kept beside docx-preview's own styles so the printable export carries it.
  const continuation = document.createElement('style');
  continuation.textContent = `.${options.className}-continuation::before { content: none !important; }
.${options.className}-continuation { list-style-type: none !important; }`;
  styleEl.appendChild(continuation);

  // Restrict VML inline styles to a safe geometric allowlist so a hostile shape
  // cannot position itself over the viewer chrome or request external resources.
  for (const svg of visualContainer.querySelectorAll('svg[style]')) {
    const safeStyle = sanitizeVmlStyle(svg.getAttribute('style') ?? '');
    if (safeStyle) {
      svg.setAttribute('style', safeStyle);
    } else {
      svg.removeAttribute('style');
    }
  }

  // docx-preview copies a hyperlink's target into href exactly as the document
  // states it. Text mode is sanitized by DOMPurify; this is the same rule for
  // the page layout, so a link that could never be followed does not look as
  // though it could.
  neutralizeLinks(visualContainer);
}

/**
 * The link a click landed on, if any — HTML or SVG, at any depth. An empty
 * href still counts: the browser resolves it to the page itself, and VS Code's
 * listener would act on that.
 */
function findLink(event: MouseEvent): Element | undefined {
  for (const node of event.composedPath()) {
    if (
      node instanceof Element
      && node.localName === 'a'
      && (node.hasAttribute('href') || node.hasAttribute('xlink:href'))
    ) {
      return node;
    }
  }
  return undefined;
}

/**
 * Follows a link within the document: a bookmark, a footnote, a table of
 * contents entry. Looked up in the mode on screen, because the other one may
 * hold an element with the same id while it is hidden.
 */
function scrollToFragment(fragment: string): void {
  let decoded = fragment;
  try {
    decoded = decodeURIComponent(fragment);
  } catch {
    // Not percent-encoded after all; the raw fragment is the id.
  }
  const container = getActiveContainer();
  for (const id of new Set([fragment, decoded])) {
    if (id === '') {
      continue;
    }
    const escaped = CSS.escape(id);
    const target = container.querySelector(`#${escaped}, a[name="${escaped}"]`);
    if (target) {
      cancelScrollRestore();
      target.scrollIntoView({ block: 'start' });
      return;
    }
  }
}

async function renderText(arrayBuffer: ArrayBuffer): Promise<void> {
  const inspection = await inspectTextPackage(
    arrayBuffer,
    detailsReceived ? currentHeadingStyles : undefined,
  );
  const styleMap = buildTextStyleMap(inspection.headingStyles);
  textRenderedStyleMapKey = styleMap.join('\n');
  if (!detailsReceived && inspection.headingStyles.length > 0) {
    outline.setHeadingStyles(inspection.headingStyles, false);
  }
  // mammoth drops w:del runs and inlines w:ins runs without reporting either, so
  // the text view silently differs from the visual view. Detect the markup here
  // and say so rather than letting the content change without explanation.
  const result = await mammoth.convertToHtml({ arrayBuffer }, { styleMap });
  const sanitized = DOMPurify.sanitize(result.value, createPurifyConfig('text'));
  textContainer.innerHTML = sanitized;
  neutralizeLinks(textContainer);
  wrapTextTables(textContainer);
  exportedTextHtml = textContainer.innerHTML;
  // Text mode renders again when the heading styles arrive, so its own
  // findings replace the last render's instead of piling up behind them. A
  // Visual-mode fallback warning was pushed before this call and survives.
  renderWarnings = composeTextRenderWarnings(
    renderWarnings,
    [
      ...(inspection.trackedChanges ? [TRACKED_CHANGES_WARNING] : []),
      ...result.messages.map((message) => message.message),
    ],
    [VISUAL_FALLBACK_WARNING],
  );
}

/**
 * Inspects the DOCX package once for Text mode: detects revision markup
 * (advisory only) and reads `word/styles.xml` heading styles when host
 * `documentDetails` has not yet arrived.
 */
async function inspectTextPackage(
  arrayBuffer: ArrayBuffer,
  knownHeadingStyles: HeadingStyle[] | undefined,
): Promise<{ trackedChanges: boolean; headingStyles: HeadingStyle[] }> {
  try {
    const zip = await JSZip.loadAsync(arrayBuffer);
    const [body, stylesXml] = await Promise.all([
      zip.file('word/document.xml')?.async('text'),
      knownHeadingStyles === undefined
        ? zip.file('word/styles.xml')?.async('text')
        : Promise.resolve(undefined),
    ]);
    const trackedChanges = body !== undefined && /<w:(?:ins|del)[^a-zA-Z]/.test(body);
    const headingStyles = knownHeadingStyles !== undefined
      ? knownHeadingStyles
      : (stylesXml ? parseHeadingStylesXml(stylesXml) : []);
    return { trackedChanges, headingStyles };
  } catch (error: unknown) {
    console.warn('ShowDocx could not inspect the document for text view metadata:', error);
    return { trackedChanges: false, headingStyles: knownHeadingStyles ?? [] };
  }
}

function exportHtml(): Promise<void> {
  return serialized(exportHtmlNow);
}

async function exportHtmlNow(): Promise<void> {
  if (!currentBuffer || !currentMeta) {
    return;
  }
  const generation = renderGeneration;
  toolbar.setBusy(true);
  try {
    if (!textRendered) {
      showLoading('Preparing semantic HTML...', 75);
      await renderText(currentBuffer);
      if (generation !== renderGeneration) {
        // A newer version arrived meanwhile; its own render is queued.
        return;
      }
      textRendered = true;
      showContent();
    }
    vscode.postMessage({
      type: 'exportHtml',
      html: createExportDocument(currentMeta.fileName, exportedTextHtml),
    });
  } catch (error: unknown) {
    failExport(error, generation);
  } finally {
    toolbar.setBusy(false);
  }
}

/**
 * Markdown and plain text are converted in the extension host, which already
 * holds the document bytes. Doing it there keeps one converter behind the
 * export, the clipboard and the language model tool, rather than a second one
 * here that would answer the same question differently.
 */
function askHostFor(type: 'exportMarkdown' | 'copyMarkdown' | 'copyText'): void {
  if (!currentMeta) {
    return;
  }
  vscode.postMessage({ type });
}

function exportPdf(): Promise<void> {
  return serialized(exportPdfNow);
}

async function exportPdfNow(): Promise<void> {
  if (!currentBuffer || !currentMeta) {
    return;
  }
  const buffer = currentBuffer;
  const meta = currentMeta;
  const generation = renderGeneration;
  toolbar.setBusy(true);
  try {
    const html = await buildPrintableDocument(buffer, meta, generation);
    if (generation !== renderGeneration) {
      return;
    }
    showContent();
    vscode.postMessage({ type: 'exportPdf', html });
  } catch (error: unknown) {
    failExport(error, generation);
  } finally {
    toolbar.setBusy(false);
  }
}

/**
 * Builds what the PDF is printed from. The page layout is the point of this
 * viewer, so it is preferred whichever mode the user is reading in; the semantic
 * text view is the fallback for a document Visual mode cannot render at all.
 */
const visualRenderGuard = new VisualRenderGuard({
  getGeneration: () => renderGeneration,
  isVisualRendered: () => visualRendered,
  isVisualFailed: () => visualFailed,
  setVisualRendered: (value) => { visualRendered = value; },
  setVisualFailed: (value) => { visualFailed = value; },
  beginMeasuring: () => {
    const visualWasHidden = visualContainer.classList.contains('hidden');
    const textWasHidden = textContainer.classList.contains('hidden');
    showLoading('Preparing page layout...', 75);
    zoomFrame.classList.add('measuring');
    zoomFrame.classList.remove('hidden');
    visualContainer.classList.remove('hidden');
    textContainer.classList.add('hidden');
    return { visualWasHidden, textWasHidden };
  },
  endMeasuring: (saved) => {
    zoomFrame.classList.remove('measuring');
    visualContainer.classList.toggle('hidden', saved.visualWasHidden);
    textContainer.classList.toggle('hidden', saved.textWasHidden);
  },
  clearVisual: () => {
    visualContainer.replaceChildren();
  },
  renderVisual: (buffer) => renderVisual(buffer),
  onError: (error) => {
    console.warn('ShowDocx could not render the page layout for export:', error);
  },
});

async function buildPrintableDocument(
  buffer: ArrayBuffer,
  meta: DocumentMeta,
  generation: number,
): Promise<string> {
  if (await visualRenderGuard.ensure(buffer, generation)) {
    const body = collectVisualBody();
    if (body) {
      return createPrintDocument(meta.fileName, collectVisualStyles(), body);
    }
  }
  if (generation !== renderGeneration) {
    return '';
  }

  if (!textRendered) {
    showLoading('Preparing document for PDF...', 75);
    await renderText(buffer);
    if (generation !== renderGeneration) {
      return '';
    }
    textRendered = true;
  }
  return createExportDocument(meta.fileName, exportedTextHtml);
}

/** The CSS docx-preview generated for the current document. */
function collectVisualStyles(): string {
  const container = document.getElementById('showdocx-docx-styles');
  if (!container) {
    return '';
  }
  const rawCss = [...container.querySelectorAll('style')]
    .map((style) => style.textContent ?? '')
    .join('\n');
  return withoutExternalCssUrls(rawCss);
}

/**
 * The rendered page markup. Sanitized like the text view is: the file is written
 * to disk and opened in the user's browser, so a hyperlink the document chose
 * must not be able to run there.
 */
function collectVisualBody(): string {
  if (!visualContainer.firstElementChild) {
    return '';
  }
  const clone = visualContainer.cloneNode(true) as HTMLElement;
  for (const mark of clone.querySelectorAll('mark.showdocx-search-match')) {
    const parent = mark.parentNode;
    if (parent) {
      while (mark.firstChild) {
        parent.insertBefore(mark.firstChild, mark);
      }
      parent.removeChild(mark);
    }
  }
  for (const svg of clone.querySelectorAll('svg[style]')) {
    const safeStyle = sanitizeVmlStyle(svg.getAttribute('style') ?? '');
    if (safeStyle) {
      svg.setAttribute('style', safeStyle);
    } else {
      svg.removeAttribute('style');
    }
  }
  for (const element of clone.querySelectorAll('[style]')) {
    element.setAttribute('style', withoutExternalCssUrls(element.getAttribute('style') ?? ''));
  }
  for (const element of clone.querySelectorAll('[src], [srcset], [poster], [background]')) {
    element.removeAttribute('srcset');
    for (const attribute of ['src', 'poster', 'background']) {
      let target = element.getAttribute(attribute);
      if (target && target.startsWith('data:application/octet-stream;base64,')) {
        const payload = target.slice('data:application/octet-stream;base64,'.length);
        if (payload.startsWith('iVBORw0KGgo')) {
          target = `data:image/png;base64,${payload}`;
          element.setAttribute(attribute, target);
        } else if (payload.startsWith('/9j/')) {
          target = `data:image/jpeg;base64,${payload}`;
          element.setAttribute(attribute, target);
        } else if (payload.startsWith('R0lGOD')) {
          target = `data:image/gif;base64,${payload}`;
          element.setAttribute(attribute, target);
        } else if (payload.startsWith('UklGR')) {
          target = `data:image/webp;base64,${payload}`;
          element.setAttribute(attribute, target);
        }
      }
      if (target && !/^data:image\/(?:png|jpeg|gif|webp|svg\+xml);base64,[a-z0-9+/]+={0,2}$/i.test(target)) {
        element.removeAttribute(attribute);
      }
    }
  }
  for (const element of clone.querySelectorAll('[href], [xlink\\:href]')) {
    const href = element.getAttribute('href') ?? element.getAttribute('xlink:href') ?? '';
    // External hyperlinks are navigable, but SVG resource references stay local.
    if (/^data:/i.test(href) || (element.localName !== 'a' && !href.startsWith('#'))) {
      element.removeAttribute('href');
      element.removeAttribute('xlink:href');
    }
  }
  return DOMPurify.sanitize(clone.innerHTML, createPurifyConfig('visual'));
}

/** Wraps Text-mode tables in a scroll container so `display: table` keeps ARIA table semantics. */
function wrapTextTables(container: HTMLElement): void {
  for (const table of [...container.querySelectorAll('table')]) {
    if (table.parentElement?.classList.contains('table-scroll')) {
      continue;
    }
    const wrapper = document.createElement('div');
    wrapper.className = 'table-scroll';
    table.parentNode?.insertBefore(wrapper, table);
    wrapper.appendChild(table);
  }
}

function isErrorShown(): boolean {
  return !errorState.classList.contains('hidden');
}

function showLoading(label: string, progress: number): void {
  const clamped = Math.min(100, Math.max(0, progress));
  loadingLabel.textContent = label;
  progressBar.style.width = `${clamped}%`;
  progressTrack?.setAttribute('aria-valuenow', String(Math.round(clamped)));
  loading.classList.remove('hidden');
  errorState.classList.add('hidden');
  zoomFrame.classList.add('hidden');
}

function showContent(): void {
  progressBar.style.width = '100%';
  progressTrack?.setAttribute('aria-valuenow', '100');
  loading.classList.add('hidden');
  errorState.classList.add('hidden');
  zoomFrame.classList.remove('hidden');
  toolbar.setErrorState(false);
}

function showError(message: string): void {
  errorMessage.textContent = message;
  loading.classList.add('hidden');
  zoomFrame.classList.add('hidden');
  errorState.classList.remove('hidden');
  search.close(false);
  outline.close(false);
  comments.close(false);
  properties.close(false);
  contextMenu.hide(false);
  toolbar.setErrorState(true);
}

function readDocumentMeta(message: DocumentMessage | DocumentStartMessage): DocumentMeta {
  if (
    message.transferId === undefined
    || message.fileName === undefined
    || message.fileSize === undefined
    || message.settings === undefined
  ) {
    throw new Error('ShowDocx received incomplete document metadata.');
  }
  return {
    transferId: message.transferId,
    fileName: message.fileName,
    fileSize: message.fileSize,
    settings: message.settings,
    savedState: message.savedState,
    reload: message.reload ?? false,
  };
}

/**
 * The document bytes as they arrived. VS Code delivers a Uint8Array, with no
 * encoding in between; base64 is still read, from a host or test that sends it.
 */
function toBytes(value: string | Uint8Array | ArrayBuffer): Uint8Array {
  if (typeof value === 'string') {
    return decodeBase64(value);
  }
  return value instanceof Uint8Array ? value : new Uint8Array(value);
}

function decodeBase64(value: string): Uint8Array {
  const binary = window.atob(value);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) {
    bytes[index] = binary.charCodeAt(index);
  }
  return bytes;
}

function joinChunks(chunks: Array<Uint8Array | undefined>, totalSize: number): Uint8Array {
  const output = new Uint8Array(totalSize);
  let offset = 0;
  for (const chunk of chunks) {
    if (!chunk) {
      throw new Error('The document transfer ended before all chunks arrived.');
    }
    output.set(chunk, offset);
    offset += chunk.byteLength;
  }
  if (offset !== totalSize) {
    throw new Error('The received document size does not match its metadata.');
  }
  return output;
}

/** The unabridged error text, for the host log channel only. */
function toErrorDetail(error: unknown): string {
  if (error instanceof Error) {
    return error.stack ?? `${error.name}: ${error.message}`;
  }
  return String(error);
}

function toRenderError(error: unknown): string {
  if (error instanceof Error && error.message) {
    if (/(?:zip|central directory|end of data|invalid (?:file|signature|format|archive|header))/i.test(error.message)) {
      return 'This file appears to be corrupted or is not a valid DOCX document.';
    }
  }
  return 'ShowDocx could not render this document.';
}
