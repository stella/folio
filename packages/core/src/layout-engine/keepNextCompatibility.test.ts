import { describe, expect, test } from "bun:test";

import { keepNextOverflowForCompatibility } from "./keepNextCompatibility";

describe("keepNextOverflowForCompatibility", () => {
  test.each([undefined, 11, 12, 14])(
    "moves a kept group whole in compatibilityMode %p",
    (mode) => {
      expect(keepNextOverflowForCompatibility(mode)).toBe("move-chain");
    },
  );

  test.each([15, 16])(
    "splits the nearest kept member in compatibilityMode %p",
    (mode) => {
      expect(keepNextOverflowForCompatibility(mode)).toBe("split-nearest");
    },
  );
});
