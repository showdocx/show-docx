import { focusSafely, getButton, getElement, restoreFocus } from './dom';
import { toRows } from './propertyRows';
import type { DocumentProperties } from './types';

/**
 * What the document says about itself: who wrote it, when, which revision.
 * "Which revision is this, and who wrote it?" is a question a contract or a
 * specification raises constantly, and in Word it takes several clicks.
 *
 * The values come from the package's own property parts, read in the extension
 * host. Anything the document does not state is left out rather than shown
 * empty, so the panel is a list of facts rather than a form with gaps.
 */

export class PropertiesController {
  private readonly sidebar = getElement('properties-sidebar');
  private readonly list = getElement('properties-list');
  private readonly closeButton = getButton('properties-close');
  private readonly toggleButton = getButton('properties-toggle');
  private properties: DocumentProperties | undefined;
  private previousFocus: HTMLElement | null = null;

  public constructor(private readonly onOpen: (isOpen: boolean) => void) {
    this.toggleButton.setAttribute?.('aria-controls', 'properties-sidebar');
    this.toggleButton.setAttribute?.('aria-expanded', 'false');
    this.toggleButton.removeAttribute?.('aria-pressed');

    this.toggleButton.addEventListener('click', () => this.toggle());
    this.closeButton.addEventListener('click', () => this.close(true));
    this.sidebar.addEventListener('keydown', (event) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        this.close(true);
      }
    });
  }

  public get isOpen(): boolean {
    return !this.sidebar.classList.contains('hidden');
  }

  public update(properties: DocumentProperties | undefined): void {
    this.properties = properties;
    if (this.isOpen) {
      this.render();
    }
  }

  public toggle(): void {
    if (this.isOpen) {
      this.close(true);
    } else {
      this.open();
    }
  }

  public open(): void {
    if (!this.isOpen && typeof document !== 'undefined') {
      const active = document.activeElement;
      this.previousFocus = active instanceof HTMLElement && !this.sidebar.contains?.(active)
        ? active
        : null;
    }
    this.render();
    this.sidebar.classList.remove('hidden');
    this.toggleButton.classList.add('active');
    this.toggleButton.setAttribute?.('aria-expanded', 'true');
    this.onOpen(true);
    focusSafely(this.closeButton);
  }

  public close(shouldRestoreFocus = false): void {
    const wasOpen = this.isOpen;
    const hadFocus = typeof document !== 'undefined'
      && typeof this.sidebar.contains === 'function'
      && this.sidebar.contains(document.activeElement);
    this.sidebar.classList.add('hidden');
    this.toggleButton.classList.remove('active');
    this.toggleButton.setAttribute?.('aria-expanded', 'false');
    const target = this.previousFocus ?? this.toggleButton;
    this.previousFocus = null;
    this.onOpen(false);
    if (wasOpen && (shouldRestoreFocus || hadFocus)) {
      restoreFocus(target, typeof document !== 'undefined' ? document.getElementById('viewport') : null);
    }
  }

  private render(): void {
    this.list.replaceChildren();
    const rows = toRows(this.properties);
    if (rows.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'sidebar-empty';
      empty.textContent = 'This document states no properties.';
      this.list.append(empty);
      return;
    }

    const table = document.createElement('dl');
    table.className = 'properties-table';
    for (const row of rows) {
      const term = document.createElement('dt');
      term.textContent = row.label;
      const value = document.createElement('dd');
      value.textContent = row.value;
      value.title = row.value;
      table.append(term, value);
    }
    this.list.append(table);
  }
}
