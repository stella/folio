import { clearAllCaches, restoreDefaultCacheSizes } from "../cache";
import {
  installCanvasMeasureProvider,
  resetCanvasContext,
} from "../measureContainer";

/**
 * Returns the measure layer to the state a test starts in: the canvas
 * provider, no cached canvas context, and empty caches at their default
 * capacities. Free of `bun:test`, so a caller outside bun test can run it.
 */
export const resetTestMeasureState = (): void => {
  installCanvasMeasureProvider();
  resetCanvasContext();
  clearAllCaches();
  restoreDefaultCacheSizes();
};
