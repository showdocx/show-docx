import { clamp } from '../shared/format';
import type { StateManager } from './stateManager';
import type { FitMode } from './types';

const MIN_ZOOM = 25;
const MAX_ZOOM = 400;
const ZOOM_STEP = 10;

/**
 * A wheel notch reports about 100 units, so this is one button press per notch.
 * A trackpad reports many small deltas instead, which this turns into a smooth
 * ramp rather than a jump per event.
 */
const WHEEL_SENSITIVITY = 0.1;

/**
 * Scales the rendered document.
 *
 * This uses the CSS `zoom` property rather than a transform. A transform paints
 * the page at a different size without changing its layout box, so once the page
 * grew wider than its container it overflowed equally in both directions and the
 * left margin ended up at a negative offset, where no amount of scrolling could
 * reach it. `zoom` scales the layout box itself, so the scroll container sees
 * the real size and the page stays centered and reachable at every level.
 */
interface ZoomAnchor {
  readonly x: number;
  readonly y: number;
}

export class ZoomController {
  /**
   * Carries the fraction of a percent a wheel event was worth. Without it a
   * trackpad, whose deltas are far smaller than a notch, would round to nothing.
   */
  private wheelRemainder = 0;
  private appliedZoom: number;

  public constructor(
    private readonly viewport: HTMLElement,
    private readonly surface: HTMLElement,
    private readonly state: StateManager,
    private readonly onChange: (zoom: number, fit: FitMode) => void,
  ) {
    this.appliedZoom = this.state.value.zoom;
  }

  public get value(): number {
    return this.state.value.zoom;
  }

  public get fit(): FitMode {
    return this.state.value.fitMode;
  }

  public zoomIn(): void {
    this.set(this.value + ZOOM_STEP);
  }

  public zoomOut(): void {
    this.set(this.value - ZOOM_STEP);
  }

  public reset(): void {
    this.set(100);
  }

  /** A zoom the reader chose, which ends whatever fit was being maintained. */
  public set(value: number): void {
    this.state.setFitMode('none');
    this.wheelRemainder = 0;
    this.applyZoom(value);
  }

  public zoomBy(delta: number, anchor?: ZoomAnchor): void {
    const target = clamp(this.value + delta + this.wheelRemainder, MIN_ZOOM, MAX_ZOOM);
    const rounded = Math.round(target);
    this.wheelRemainder = target - rounded;
    this.state.setFitMode('none');
    this.applyZoom(rounded, true, anchor);
  }

  /** Handles Ctrl/Cmd + wheel. Returns whether the event was the viewer's. */
  public handleWheel(event: WheelEvent): boolean {
    if (!(event.ctrlKey || event.metaKey)) {
      return false;
    }
    event.preventDefault();
    this.zoomBy(-event.deltaY * WHEEL_SENSITIVITY, this.pointerAnchor(event));
    return true;
  }

  public setFitMode(mode: FitMode): void {
    this.state.setFitMode(mode);
    this.wheelRemainder = 0;
    if (mode === 'none') {
      this.applyZoom(100);
      return;
    }
    this.refit();
  }

  /** The fit after this one, wrapping back to a plain 100%. */
  public nextFitMode(): FitMode {
    switch (this.fit) {
      case 'none':
        return 'width';
      case 'width':
        return 'page';
      default:
        return 'none';
    }
  }

  /**
   * Recomputes an active fit. Called when the panel is resized or a document is
   * rendered, so a fit is a mode that holds rather than a one-shot action.
   */
  public refit(): void {
    const mode = this.fit;
    if (mode === 'none') {
      return;
    }
    if (this.state.value.mode !== 'visual') {
      // Text mode reflows to the panel width; leave the stored fitMode intact
      // for Visual mode, and reset the applied zoom instead of measuring a
      // hidden Visual page.
      this.applyZoom(100);
      return;
    }
    const scale = this.measureFit(mode);
    if (scale !== undefined) {
      this.applyZoom(scale);
    }
  }

  public apply(): void {
    if (this.state.value.mode !== 'visual' && this.fit !== 'none') {
      this.applyZoom(100, false);
      return;
    }
    this.applyZoom(this.value, false);
  }

  private applyZoom(value: number, preserveScroll = true, anchor?: ZoomAnchor): void {
    const previousZoom = this.appliedZoom;
    const zoom = clamp(Math.round(value), MIN_ZOOM, MAX_ZOOM);
    const prevScrollTop = this.viewport.scrollTop ?? 0;
    const prevScrollLeft = this.viewport.scrollLeft ?? 0;
    const clientHeight = this.viewport.clientHeight ?? 0;
    const clientWidth = this.viewport.clientWidth ?? 0;

    this.state.setZoom(zoom);
    this.appliedZoom = zoom;
    this.surface.style.setProperty('--showdocx-zoom', String(zoom / 100));

    if (preserveScroll && previousZoom > 0 && zoom !== previousZoom) {
      const ratio = zoom / previousZoom;
      if (prevScrollTop > 0) {
        const anchorY = anchor ? clamp(anchor.y, 0, clientHeight) : clientHeight / 2;
        this.viewport.scrollTop = Math.max(0, Math.round((prevScrollTop + anchorY) * ratio - anchorY));
      }
      if (prevScrollLeft > 0) {
        const anchorX = anchor ? clamp(anchor.x, 0, clientWidth) : clientWidth / 2;
        this.viewport.scrollLeft = Math.max(0, Math.round((prevScrollLeft + anchorX) * ratio - anchorX));
      }
    }

    this.onChange(zoom, this.fit);
  }

  private pointerAnchor(event: WheelEvent): ZoomAnchor | undefined {
    if (
      typeof this.viewport.getBoundingClientRect !== 'function'
      || !Number.isFinite(event.clientX)
      || !Number.isFinite(event.clientY)
      || (event.clientX === 0 && event.clientY === 0)
    ) {
      return undefined;
    }
    const rect = this.viewport.getBoundingClientRect();
    if (!Number.isFinite(rect.width) || rect.width <= 0 || !Number.isFinite(rect.height) || rect.height <= 0) {
      return undefined;
    }
    return {
      x: clamp(event.clientX - rect.left, 0, this.viewport.clientWidth || rect.width),
      y: clamp(event.clientY - rect.top, 0, this.viewport.clientHeight || rect.height),
    };
  }

  /**
   * The zoom at which the page fills the viewport.
   *
   * Everything is measured with the zoom set to 1, so the numbers are the
   * document's own and no arithmetic has to undo the current scale. Nothing
   * yields between the two writes, so the browser never paints the reset.
   */
  private measureFit(mode: FitMode): number | undefined {
    if (this.state.value.mode !== 'visual') {
      return undefined;
    }
    const container = this.surface.querySelector<HTMLElement>('#visual-container');
    if (!container || !isVisibleElement(container)) {
      return undefined;
    }
    const wrapper = container.querySelector<HTMLElement>('.showdocx-visual-wrapper');
    const page = wrapper?.querySelector<HTMLElement>('section');
    if (!wrapper || !page || !isVisibleElement(wrapper) || !isVisibleElement(page)) {
      return undefined;
    }
    if (this.viewport.clientWidth <= 0 || (mode === 'page' && this.viewport.clientHeight <= 0)) {
      return undefined;
    }

    const previous = this.surface.style.getPropertyValue('--showdocx-zoom');
    this.surface.style.setProperty('--showdocx-zoom', '1');
    let contentWidth = 0;
    let contentHeight = 0;
    try {
      const rect = page.getBoundingClientRect();
      if (!Number.isFinite(rect.width) || rect.width <= 0) {
        return undefined;
      }
      const styles = window.getComputedStyle(wrapper);
      const horizontal = padding(styles.paddingLeft) + padding(styles.paddingRight);
      const vertical = padding(styles.paddingTop) + padding(styles.paddingBottom);
      // The wrapper fills its container, so its own width says nothing about the
      // document. What has to fit is the page plus the padding around it.
      contentWidth = rect.width + horizontal;
      contentHeight = Number.isFinite(rect.height) && rect.height > 0 ? rect.height + vertical : 0;
    } finally {
      this.surface.style.setProperty('--showdocx-zoom', previous);
    }

    if (!Number.isFinite(contentWidth) || contentWidth <= 0) {
      return undefined;
    }
    const byWidth = (this.viewport.clientWidth / contentWidth) * 100;
    if (mode === 'page' && (!Number.isFinite(contentHeight) || contentHeight <= 0)) {
      return undefined;
    }
    const scale = mode === 'width'
      ? byWidth
      : Math.min(byWidth, (this.viewport.clientHeight / contentHeight) * 100);
    if (!Number.isFinite(scale) || scale <= 0) {
      return undefined;
    }
    // Floor rather than round: rounding up by even half a percent makes a
    // fitted page wider or taller than the viewport and triggers a scrollbar.
    return clamp(Math.floor(scale), MIN_ZOOM, MAX_ZOOM);
  }
}

function isVisibleElement(element: HTMLElement): boolean {
  if (element.classList.contains('hidden')) {
    return false;
  }
  if (typeof element.closest === 'function' && element.closest('.hidden')) {
    return false;
  }
  if (typeof element.checkVisibility === 'function' && !element.checkVisibility()) {
    return false;
  }
  return true;
}

function padding(value: string): number {
  return Number.parseFloat(value) || 0;
}
