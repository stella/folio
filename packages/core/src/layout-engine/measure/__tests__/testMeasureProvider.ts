import { panic } from "better-result";
import { afterEach } from "bun:test";

import { clearAllCaches } from "../cache";
import {
  canvasMeasureProvider,
  installCanvasMeasureProvider,
} from "../measureContainer";
import type { MeasureProvider } from "../measureProvider";

let installedByPreload = false;

/**
 * Called once, by `test/installMeasureProvider.preload.ts`. The provider and
 * the measure caches are process-wide, so every test starts from the canvas
 * provider and empty caches whatever the test before it installed or measured.
 */
export const installTestMeasureProvider = (): void => {
  installCanvasMeasureProvider();
  installedByPreload = true;
  afterEach(() => {
    installCanvasMeasureProvider();
    clearAllCaches();
  });
};

/**
 * The provider every test starts with. Fails when the package's test preload
 * did not run, which happens when its tests are started from another directory.
 */
export const requireTestMeasureProvider = (): MeasureProvider => {
  if (!installedByPreload) {
    panic(
      "The measure provider test preload did not run: start these tests from " +
        "their package directory so its bunfig.toml preload applies.",
    );
  }
  return canvasMeasureProvider;
};
