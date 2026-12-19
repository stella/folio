import { panic } from "better-result";
/**
 * Preload-only: imports `bun:test`, so only the test preload and bun test
 * suites may import it (`scripts/test-measure-preload-imports.test.ts`).
 */
import { afterEach } from "bun:test";

import { canvasMeasureProvider } from "../measureContainer";
import type { MeasureProvider } from "../measureProvider";
import { resetTestMeasureState } from "./testMeasureState";

let installedByPreload = false;

/**
 * Called once, by `test/installMeasureProvider.preload.ts`. The provider, the
 * canvas context and the measure caches are process-wide, so every test starts
 * from the state `resetTestMeasureState` gives, whatever the test before it
 * installed, stubbed or measured.
 */
export const installTestMeasureProvider = (): void => {
  resetTestMeasureState();
  installedByPreload = true;
  afterEach(resetTestMeasureState);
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
