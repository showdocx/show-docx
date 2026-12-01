import { FIT_MODE_LABELS, PAGE_THEME_LABELS } from './types';
import type { FitMode, PageTheme, RenderMode } from './types';
import { focusSafely, getButton, getElement, restoreFocus } from './dom';
import { formatBytes } from '../shared/format';

interface ToolbarCallbacks {
  onModeChange(mode: RenderMode): void;
  onZoomIn(): void;
  onZoomOut(): void;
  onZoomReset(): void;
  onExport(): void;
  onExportMarkdown(): void;
  onCopyMarkdown(): void;
  onCopyText(): void;
  onExportPdf(): void;
  onSearchToggle(): void;
  onCyclePageTheme(): void;
  onCycleFit(): void;
}

const COPY_CONFIRM_MS = 1500;

function nextFit(fit: FitMode): FitMode {
  if (fit === 'none') {
    return 'width';
  }
  return fit === 'width' ? 'page' : 'none';
}

export class Toolbar {
  private readonly fileName = getElement('file-name');
  private readonly fileSize = getElement('file-size');
  private readonly visualButton = getButton('mode-visual');
  private readonly textButton = getButton('mode-text');
  private readonly zoomOutButton = getButton('zoom-out');
  private readonly zoomInButton = getButton('zoom-in');
  private readonly zoomValue = getButton('zoom-reset');
  private readonly warningsButton = getButton('warnings-button');
  private readonly warningCount = getElement('warning-count');
  private readonly warningsPanel = getElement('warnings-panel');
  private readonly exportButton = getButton('export-button');
  private readonly exportMdButton = getButton('export-md-button');
  private readonly exportPdfButton = getButton('export-pdf-button');
  private readonly copyMdButton = getButton('copy-md-button');
  private readonly copyTextButton = getButton('copy-text-button');
  private readonly searchToggleButton = getButton('search-toggle');
  private readonly pageThemeButton = getButton('page-theme-button');
  private readonly fitButton = getButton('fit-button');
  private readonly outlineToggleButton = optionalButton('outline-toggle');
  private readonly commentsToggleButton = optionalButton('comments-toggle');
  private readonly propertiesToggleButton = optionalButton('properties-toggle');
  private readonly pageIndicatorButton = optionalButton('page-indicator');
  private readonly appElement = document.getElementById('app');
  private readonly toolbarElement = this.appElement?.querySelector<HTMLElement>('.showdocx-toolbar') ?? null;

  private busy = false;
  private errorLocked = false;
  private readonly copyTimers = new WeakMap<HTMLButtonElement, ReturnType<typeof setTimeout>>();

  public constructor(callbacks: ToolbarCallbacks) {
    this.visualButton.addEventListener('click', () => callbacks.onModeChange('visual'));
    this.textButton.addEventListener('click', () => callbacks.onModeChange('text'));
    this.zoomInButton.addEventListener('click', callbacks.onZoomIn);
    this.zoomOutButton.addEventListener('click', callbacks.onZoomOut);
    this.zoomValue.addEventListener('click', callbacks.onZoomReset);
    this.exportButton.addEventListener('click', callbacks.onExport);
    this.exportMdButton.addEventListener('click', callbacks.onExportMarkdown);
    this.exportPdfButton.addEventListener('click', callbacks.onExportPdf);
    this.copyMdButton.addEventListener('click', () => {
      callbacks.onCopyMarkdown();
      this.flashCopyButton(this.copyMdButton, 'codicon-copy', 'Copied as Markdown', 'Copy as Markdown');
    });
    this.copyTextButton.addEventListener('click', () => {
      callbacks.onCopyText();
      this.flashCopyButton(this.copyTextButton, 'codicon-symbol-text', 'Copied as plain text', 'Copy as plain text');
    });
    this.searchToggleButton.addEventListener('click', callbacks.onSearchToggle);
    this.pageThemeButton.addEventListener('click', callbacks.onCyclePageTheme);
    this.fitButton.addEventListener('click', callbacks.onCycleFit);
    this.warningsButton.setAttribute?.('aria-controls', 'warnings-panel');
    this.warningsButton.setAttribute?.('aria-expanded', 'false');
    this.warningsPanel.tabIndex = -1;
    this.warningsButton.addEventListener('click', () => {
      const opening = this.warningsPanel.classList.contains('hidden');
      this.warningsPanel.classList.toggle('hidden', !opening);
      this.warningsButton.setAttribute('aria-expanded', String(opening));
      if (opening) {
        focusSafely(this.warningsPanel);
      }
    });
    const closeWarningsOnEscape = (
      event: { readonly key: string; preventDefault(): void; stopPropagation(): void },
    ): void => {
      if (event.key === 'Escape' && !this.warningsPanel.classList.contains('hidden')) {
        event.preventDefault();
        event.stopPropagation();
        this.warningsPanel.classList.add('hidden');
        this.warningsButton.setAttribute('aria-expanded', 'false');
        restoreFocus(this.warningsButton, document.getElementById('viewport'));
      }
    };
    this.warningsPanel.addEventListener('keydown', closeWarningsOnEscape);
    this.warningsButton.addEventListener('keydown', closeWarningsOnEscape);
    this.syncToolbarHeight();
    if (this.toolbarElement && typeof ResizeObserver !== 'undefined') {
      new ResizeObserver(() => this.syncToolbarHeight()).observe(this.toolbarElement);
    }
  }

  public updateDocument(fileName: string, bytes: number): void {
    this.fileName.textContent = fileName;
    this.fileName.title = fileName;
    this.fileSize.textContent = formatBytes(bytes);
    this.syncToolbarHeight();
  }

  public updateMode(mode: RenderMode): void {
    const visualActive = mode === 'visual';
    this.visualButton.classList.toggle('active', visualActive);
    this.textButton.classList.toggle('active', !visualActive);
    this.visualButton.setAttribute('aria-pressed', String(visualActive));
    this.textButton.setAttribute('aria-pressed', String(!visualActive));
    // Text mode is drawn in the editor's own colours, so a page theme would be
    // a control with nothing to act on.
    this.pageThemeButton.classList.toggle('hidden', !visualActive);
    // Text mode is already as wide as the panel allows, so there is nothing for
    // a fit to do there.
    this.fitButton.classList.toggle('hidden', !visualActive);
    this.syncToolbarHeight();
  }

  public updatePageTheme(theme: PageTheme, next: PageTheme): void {
    const label = `Page theme: ${PAGE_THEME_LABELS[theme]} (switch to ${PAGE_THEME_LABELS[next]})`;
    this.pageThemeButton.title = label;
    this.pageThemeButton.setAttribute('aria-label', label);
    this.pageThemeButton.dataset.theme = theme;
  }

  public updateZoom(zoom: number, fit: FitMode): void {
    this.zoomValue.textContent = `${zoom}%`;
    this.zoomValue.setAttribute('aria-label', `Zoom ${zoom}%, reset zoom`);
    const label = fit === 'none'
      ? 'Fit the page to the panel (click for fit width)'
      : `${FIT_MODE_LABELS[fit]} (click for ${FIT_MODE_LABELS[nextFit(fit)]})`;
    this.fitButton.title = label;
    this.fitButton.setAttribute('aria-label', label);
    this.fitButton.classList.toggle('active', fit !== 'none');
  }

  public updateWarnings(messages: string[]): void {
    this.warningsPanel.replaceChildren();
    if (messages.length === 0) {
      const active = typeof document !== 'undefined' ? document.activeElement : null;
      const hadFocus = active === this.warningsButton
        || (typeof this.warningsPanel.contains === 'function' && this.warningsPanel.contains(active));
      this.warningsButton.classList.add('hidden');
      this.warningsPanel.classList.add('hidden');
      this.warningsButton.setAttribute('aria-expanded', 'false');
      this.warningsButton.setAttribute('aria-label', 'Show rendering warnings');
      this.warningCount.textContent = '';
      if (hadFocus) {
        restoreFocus(null, document.getElementById('viewport'));
      }
      this.syncToolbarHeight();
      return;
    }

    this.warningCount.textContent = String(messages.length);
    this.warningsButton.setAttribute(
      'aria-label',
      `Show rendering warnings (${messages.length})`,
    );
    this.warningsButton.setAttribute(
      'aria-expanded',
      String(!this.warningsPanel.classList.contains('hidden')),
    );
    this.warningsButton.classList.remove('hidden');
    const heading = document.createElement('strong');
    heading.textContent = 'Rendering notes';
    const list = document.createElement('ul');
    for (const message of messages) {
      const item = document.createElement('li');
      item.textContent = message;
      list.append(item);
    }
    this.warningsPanel.append(heading, list);
    this.syncToolbarHeight();
  }

  public setBusy(busy: boolean): void {
    this.busy = busy;
    this.syncDisabledState();
  }

  /**
   * Disables all document-dependent toolbar controls while the error screen is
   * showing so unavailable actions cannot be triggered, leaving the Retry button
   * inside `#error-state` accessible.
   */
  public setErrorState(inError: boolean): void {
    this.errorLocked = inError;
    if (inError) {
      this.warningsPanel.classList.add('hidden');
      this.warningsButton.setAttribute('aria-expanded', 'false');
    }
    if (this.toolbarElement) {
      if (inError) {
        this.toolbarElement.dataset.toolbarLocked = 'true';
      } else {
        delete this.toolbarElement.dataset.toolbarLocked;
      }
    }
    this.syncDisabledState();
  }

  public get isErrorLocked(): boolean {
    return this.errorLocked;
  }

  private syncDisabledState(): void {
    const disableExports = this.busy || this.errorLocked;
    this.exportButton.toggleAttribute('disabled', disableExports);
    this.exportMdButton.toggleAttribute('disabled', disableExports);
    this.exportPdfButton.toggleAttribute('disabled', disableExports);
    this.copyMdButton.toggleAttribute('disabled', disableExports);
    this.copyTextButton.toggleAttribute('disabled', disableExports);

    const disableDocumentControls = this.errorLocked;
    const controls: Array<HTMLButtonElement | null> = [
      this.visualButton,
      this.textButton,
      this.outlineToggleButton,
      this.commentsToggleButton,
      this.propertiesToggleButton,
      this.searchToggleButton,
      this.warningsButton,
      this.pageThemeButton,
      this.pageIndicatorButton,
      this.fitButton,
      this.zoomOutButton,
      this.zoomValue,
      this.zoomInButton,
    ];
    for (const control of controls) {
      control?.toggleAttribute('disabled', disableDocumentControls);
    }
  }

  private flashCopyButton(
    button: HTMLButtonElement,
    defaultIconClass: string,
    copiedLabel: string,
    defaultLabel: string,
  ): void {
    const existing = this.copyTimers.get(button);
    if (existing !== undefined) {
      clearTimeout(existing);
    }
    const icon = button.querySelector?.('.codicon');
    if (icon) {
      icon.classList.remove(defaultIconClass);
      icon.classList.add('codicon-check');
    }
    button.classList.add('copied');
    button.setAttribute('aria-label', copiedLabel);
    const timer = setTimeout(() => {
      this.copyTimers.delete(button);
      if (icon) {
        icon.classList.remove('codicon-check');
        icon.classList.add(defaultIconClass);
      }
      button.classList.remove('copied');
      button.setAttribute('aria-label', defaultLabel);
    }, COPY_CONFIRM_MS);
    this.copyTimers.set(button, timer);
  }

  /** Keeps the floating search bar anchored below a wrapped multi-row toolbar. */
  private syncToolbarHeight(): void {
    if (!this.appElement || !this.toolbarElement) {
      return;
    }
    const height = Math.round(this.toolbarElement.getBoundingClientRect().height);
    if (height > 0) {
      this.appElement.style.setProperty('--showdocx-toolbar-height', `${height}px`);
    }
  }
}

function optionalButton(id: string): HTMLButtonElement | null {
  const element = typeof document !== 'undefined' ? document.getElementById(id) : null;
  return element instanceof HTMLButtonElement ? element : null;
}
