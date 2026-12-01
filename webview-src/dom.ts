export function getElement(id: string): HTMLElement {
  const element = document.getElementById(id);
  if (!element) {
    throw new Error(`Missing viewer element: ${id}`);
  }
  return element;
}

export function getButton(id: string): HTMLButtonElement {
  const element = getElement(id);
  if (!(element instanceof HTMLButtonElement)) {
    throw new Error(`Expected button element: ${id}`);
  }
  return element;
}

export function getInput(id: string): HTMLInputElement {
  const element = getElement(id);
  if (!(element instanceof HTMLInputElement)) {
    throw new Error(`Expected input element: ${id}`);
  }
  return element;
}

/** Returns `'auto'` when the reader prefers reduced motion, `'smooth'` otherwise. */
export function preferredScrollBehavior(): 'auto' | 'smooth' {
  if (typeof window !== 'undefined' && typeof window.matchMedia === 'function') {
    return window.matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth';
  }
  return 'smooth';
}

/** Computes vertical scroll progress in `[0, 1]` for a scrollable container. */
export function getScrollRatio(
  scrollTop: number,
  scrollHeight: number,
  clientHeight: number,
): number {
  const maxScroll = scrollHeight - clientHeight;
  if (!Number.isFinite(maxScroll) || maxScroll <= 0 || !Number.isFinite(scrollTop) || scrollTop <= 0) {
    return 0;
  }
  return Math.min(1, Math.max(0, scrollTop / maxScroll));
}

/** Converts a `[0, 1]` scroll progress ratio into a clamped pixel `scrollTop`. */
export function scrollTopFromRatio(
  ratio: number,
  scrollHeight: number,
  clientHeight: number,
): number {
  const maxScroll = scrollHeight - clientHeight;
  if (!Number.isFinite(maxScroll) || maxScroll <= 0 || !Number.isFinite(ratio) || ratio <= 0) {
    return 0;
  }
  return Math.round(Math.min(1, Math.max(0, ratio)) * maxScroll);
}

/**
 * Restores keyboard focus to `preferred` when it is still visible in the
 * document, otherwise falls back to `fallback` (typically `#viewport`) so
 * focus does not drop onto `document.body`.
 */
export function restoreFocus(
  preferred: HTMLElement | null | undefined,
  fallback?: HTMLElement | null,
): void {
  if (isFocusableTarget(preferred)) {
    focusSafely(preferred);
    return;
  }
  if (isFocusableTarget(fallback)) {
    focusSafely(fallback);
  }
}

/**
 * Moves focus between linear interactive items (such as outline headings or
 * anchored comment cards) on ArrowDown, ArrowUp, Home, and End.
 */
export function handleLinearListNavigation(
  event: { readonly key: string; readonly target: unknown; preventDefault(): void },
  items: readonly HTMLElement[],
): boolean {
  if (items.length === 0) {
    return false;
  }
  const active = typeof document !== 'undefined' ? document.activeElement : null;
  const currentIndex = items.findIndex((item) => item === active || item === event.target);
  if (currentIndex === -1) {
    return false;
  }

  let nextIndex = -1;
  switch (event.key) {
    case 'ArrowDown':
      nextIndex = (currentIndex + 1) % items.length;
      break;
    case 'ArrowUp':
      nextIndex = (currentIndex - 1 + items.length) % items.length;
      break;
    case 'Home':
      nextIndex = 0;
      break;
    case 'End':
      nextIndex = items.length - 1;
      break;
    default:
      return false;
  }

  event.preventDefault();
  focusSafely(items[nextIndex]);
  return true;
}

export function focusSafely(element: HTMLElement | null | undefined): void {
  if (!element || typeof element.focus !== 'function') {
    return;
  }
  try {
    element.focus({ preventScroll: true });
  } catch {
    element.focus();
  }
}

function isFocusableTarget(element: HTMLElement | null | undefined): element is HTMLElement {
  if (!element || typeof element.focus !== 'function') {
    return false;
  }
  if (typeof document !== 'undefined' && (element === document.body || element === document.documentElement)) {
    return false;
  }
  if (element.isConnected === false) {
    return false;
  }
  if (element.classList?.contains('hidden') || element.closest?.('.hidden')) {
    return false;
  }
  return true;
}
