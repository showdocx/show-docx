import { getButton, preferredScrollBehavior } from './dom';

const BOTTOM_EPSILON_PX = 4;
const MIN_ACTIVATION_BAND_PX = 24;
const ACTIVATION_BAND_RATIO = 0.15;

/**
 * Which page of the document is on screen, and jumping to another one.
 *
 * "Look at the table on page 12" is an ordinary sentence, and the answer was to
 * scroll and hope. docx-preview lays out one section per page, so the pages are
 * already there to be counted and scrolled to.
 *
 * The pages are where the document declares its breaks. ShowDocx does not
 * repaginate, so this can differ from what Word reports for the same file — it
 * is the page you are looking at, not a recalculated one.
 */
export class PageIndicator {
  private readonly button = getButton('page-indicator');
  private observer: IntersectionObserver | undefined;
  private pages: HTMLElement[] = [];
  private pageIndexByElement = new Map<HTMLElement, number>();
  private cachedOffsets: number[] | null = null;
  private cachedScrollHeight = -1;
  private current = 0;
  private atBottom = false;

  public constructor(
    private readonly container: HTMLElement,
    private readonly viewport: HTMLElement,
    private readonly onJumpRequested: () => void,
  ) {
    this.button.addEventListener('click', () => this.onJumpRequested());
  }

  public get count(): number {
    return this.pages.length;
  }

  public get currentPage(): number {
    return this.pages.length === 0 ? 0 : this.current + 1;
  }

  /** Invalidates cached page vertical offsets after zoom or viewport resize. */
  public invalidateLayout(): void {
    this.cachedOffsets = null;
    this.cachedScrollHeight = -1;
  }

  /** Re-reads the rendered pages. Called whenever the document is re-rendered. */
  public refresh(visible: boolean): void {
    this.disconnect();
    this.invalidateLayout();
    this.atBottom = false;
    this.pages = visible
      ? [...this.container.querySelectorAll<HTMLElement>('section')]
      : [];
    this.pageIndexByElement.clear();
    for (let index = 0; index < this.pages.length; index += 1) {
      const page = this.pages[index];
      if (page) {
        this.pageIndexByElement.set(page, index);
      }
    }

    if (this.pages.length === 0) {
      this.button.classList.add('hidden');
      return;
    }

    this.current = 0;
    this.button.classList.remove('hidden');
    this.render();
    this.observe();
  }

  /**
   * Synchronizes the indicator with scroll position for edge cases the top-band
   * IntersectionObserver cannot catch (such as a short last page when scrolled
   * to the bottom, or scrolling back up away from that bottom state).
   */
  public syncFromScroll(): void {
    if (this.pages.length === 0) {
      return;
    }
    const scrollTop = this.viewport.scrollTop ?? 0;
    const clientHeight = this.viewport.clientHeight ?? 0;
    const scrollHeight = this.viewport.scrollHeight ?? 0;

    if (isAtScrollBottom(scrollTop, clientHeight, scrollHeight)) {
      this.atBottom = true;
      this.setCurrent(this.pages.length - 1);
      return;
    }

    if (this.atBottom || !this.observer) {
      this.atBottom = false;
      const offsets = this.getPageOffsets();
      const resolved = resolvePageIndexFromScroll(offsets, scrollTop, clientHeight, scrollHeight);
      if (resolved >= 0) {
        this.setCurrent(resolved);
      }
    }
  }

  /**
   * Scrolls to a page, counted from one. A number outside the document is
   * brought inside it rather than ignored: asking for page 99 of 24 means the
   * end.
   */
  public goTo(page: number): void {
    if (this.pages.length === 0) {
      return;
    }
    const index = Math.min(Math.max(Math.round(page), 1), this.pages.length) - 1;
    this.pages[index]?.scrollIntoView({ behavior: preferredScrollBehavior(), block: 'start' });
    this.setCurrent(index);
  }

  public dispose(): void {
    this.disconnect();
  }

  private observe(): void {
    if (typeof IntersectionObserver !== 'function') {
      return;
    }
    // The page nearest the top of the viewport is the one being read, so the
    // observer watches a band there rather than the whole viewport — otherwise
    // a tall page and the one after it are both "visible" at once.
    this.observer = new IntersectionObserver((entries) => {
      if (isAtScrollBottom(
        this.viewport.scrollTop ?? 0,
        this.viewport.clientHeight ?? 0,
        this.viewport.scrollHeight ?? 0,
      )) {
        this.atBottom = true;
        this.setCurrent(this.pages.length - 1);
        return;
      }
      for (const entry of entries) {
        if (!entry.isIntersecting) {
          continue;
        }
        const index = this.pageIndexByElement.get(entry.target as HTMLElement);
        if (index !== undefined) {
          this.atBottom = false;
          this.setCurrent(index);
        }
      }
    }, { root: this.viewport, rootMargin: '0px 0px -85% 0px', threshold: 0 });

    for (const page of this.pages) {
      this.observer.observe(page);
    }
  }

  private getPageOffsets(): readonly number[] {
    const scrollHeight = this.viewport.scrollHeight ?? 0;
    if (this.cachedOffsets !== null && this.cachedScrollHeight === scrollHeight) {
      return this.cachedOffsets;
    }
    const viewportTop = this.viewport.getBoundingClientRect?.().top ?? 0;
    const scrollTop = this.viewport.scrollTop ?? 0;
    this.cachedOffsets = this.pages.map(
      (page) => (page.getBoundingClientRect?.().top ?? 0) - viewportTop + scrollTop,
    );
    this.cachedScrollHeight = scrollHeight;
    return this.cachedOffsets;
  }

  private setCurrent(index: number): void {
    if (index < 0 || index >= this.pages.length || index === this.current) {
      return;
    }
    this.current = index;
    this.render();
  }

  private disconnect(): void {
    this.observer?.disconnect();
    this.observer = undefined;
  }

  private render(): void {
    const label = `Page ${this.current + 1} of ${this.pages.length}`;
    this.button.textContent = `${this.current + 1} / ${this.pages.length}`;
    this.button.title = `${label} — click to go to a page`;
    this.button.setAttribute('aria-label', label);
  }
}

/**
 * Returns true when a scrollable viewport has been scrolled down to its bottom
 * edge (within `epsilon` pixels).
 */
export function isAtScrollBottom(
  scrollTop: number,
  clientHeight: number,
  scrollHeight: number,
  epsilon = BOTTOM_EPSILON_PX,
): boolean {
  return scrollTop > 0
    && scrollHeight > clientHeight
    && scrollTop + clientHeight >= scrollHeight - epsilon;
}

/**
 * Resolves the zero-based active page index for a viewport scroll position via
 * binary search, pinning to the last page when scrolled to the bottom so a
 * short final page never gets stuck on `(N - 1) / N`.
 */
export function resolvePageIndexFromScroll(
  pageOffsets: readonly number[],
  scrollTop: number,
  clientHeight: number,
  scrollHeight: number,
  epsilon = BOTTOM_EPSILON_PX,
): number {
  if (pageOffsets.length === 0) {
    return -1;
  }
  if (isAtScrollBottom(scrollTop, clientHeight, scrollHeight, epsilon)) {
    return pageOffsets.length - 1;
  }
  const threshold = scrollTop + Math.max(MIN_ACTIVATION_BAND_PX, clientHeight * ACTIVATION_BAND_RATIO);
  let low = 0;
  let high = pageOffsets.length - 1;
  let active = 0;
  while (low <= high) {
    const mid = (low + high) >>> 1;
    const offset = pageOffsets[mid];
    if (offset !== undefined && offset <= threshold) {
      active = mid;
      low = mid + 1;
    } else {
      high = mid - 1;
    }
  }
  return active;
}
