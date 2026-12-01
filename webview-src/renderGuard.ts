/**
 * Single-flight and generation guard for on-demand Visual rendering (such as
 * Print / PDF export started from Text mode).
 *
 * Ensures overlapping calls for the same document generation share one in-flight
 * render instead of running docx-preview concurrently, hides the Text view while
 * Visual mode measures its layout, and ignores completions from superseded
 * document generations.
 */
export interface VisualRenderHost {
  getGeneration(): number;
  isVisualRendered(): boolean;
  isVisualFailed(): boolean;
  setVisualRendered(value: boolean): void;
  setVisualFailed(value: boolean): void;
  beginMeasuring(): { visualWasHidden: boolean; textWasHidden: boolean };
  endMeasuring(saved: { visualWasHidden: boolean; textWasHidden: boolean }): void;
  clearVisual(): void;
  renderVisual(buffer: ArrayBuffer): Promise<void>;
  onError(error: unknown): void;
}

export class VisualRenderGuard {
  private inFlight: { readonly generation: number; readonly promise: Promise<boolean> } | undefined;

  public constructor(private readonly host: VisualRenderHost) {}

  /** Drops any tracked in-flight render when a newer document arrives. */
  public reset(): void {
    this.inFlight = undefined;
  }

  public ensure(buffer: ArrayBuffer, generation: number): Promise<boolean> {
    if (generation !== this.host.getGeneration()) {
      return Promise.resolve(false);
    }
    if (this.host.isVisualRendered()) {
      return Promise.resolve(true);
    }
    if (this.host.isVisualFailed()) {
      return Promise.resolve(false);
    }
    if (this.inFlight && this.inFlight.generation === generation) {
      return this.inFlight.promise;
    }

    let entry: { readonly generation: number; readonly promise: Promise<boolean> };
    const promise = this.run(buffer, generation).finally(() => {
      if (this.inFlight === entry) {
        this.inFlight = undefined;
      }
    });
    entry = { generation, promise };
    this.inFlight = entry;
    return promise;
  }

  private async run(buffer: ArrayBuffer, generation: number): Promise<boolean> {
    const saved = this.host.beginMeasuring();
    try {
      await this.host.renderVisual(buffer);
      if (generation !== this.host.getGeneration()) {
        return false;
      }
      this.host.setVisualRendered(true);
      return true;
    } catch (error: unknown) {
      this.host.onError(error);
      if (generation !== this.host.getGeneration()) {
        return false;
      }
      this.host.setVisualFailed(true);
      this.host.clearVisual();
      return false;
    } finally {
      if (generation === this.host.getGeneration()) {
        this.host.endMeasuring(saved);
      }
    }
  }
}
