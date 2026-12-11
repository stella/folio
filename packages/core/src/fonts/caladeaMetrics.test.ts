import { describe, expect, test } from "bun:test";

import {
  readTestFont,
  TEST_FONTS_INSTALLED,
  TEST_FONTS_SKIP_REASON,
} from "./sfnt/__tests__/testFonts";
import { parseSfnt } from "./sfnt/parse";
import { toSfntBytes } from "./sfnt/woff";

const VARIANTS = [
  { weight: 400 as const, style: "normal" as const },
  { weight: 400 as const, style: "italic" as const },
  { weight: 700 as const, style: "normal" as const },
  { weight: 700 as const, style: "italic" as const },
] as const;

describe.skipIf(!TEST_FONTS_INSTALLED)(
  `bundled Caladea 1.002 metrics (${TEST_FONTS_SKIP_REASON})`,
  () => {
    for (const { weight, style } of VARIANTS) {
      test(`Caladea ${String(weight)} ${style} has ~1.172 em line height and tabular digits`, async () => {
        const woff = await readTestFont({
          family: "caladea",
          weight,
          style,
          subset: "latin",
        });
        const sfnt = toSfntBytes(woff).unwrap();
        const font = parseSfnt(sfnt).unwrap();

        const lineHeightEm =
          (font.ascender - font.descender + font.lineGap) / font.unitsPerEm;
        expect(lineHeightEm).toBeCloseTo(1.172, 3);

        const digitAdvances = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9].map((digit) =>
          font.advanceWidthFor(font.glyphIdFor(0x30 + digit)),
        );
        expect(new Set(digitAdvances).size).toBe(1);
        expect(digitAdvances[0]).toBeGreaterThan(0);
      });
    }
  },
);
