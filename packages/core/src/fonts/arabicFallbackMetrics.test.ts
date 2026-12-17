import { expect, test } from "bun:test";
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";

import { getShaper, SHAPING_DIRECTION } from "../shaping/shaper";
import { ARABIC_FALLBACK_FAMILY, FONTSOURCE_PACKAGES } from "./bundledFonts";
import { toSfntBytes } from "./sfnt/woff";

/** Each sentence with its width in Times New Roman, in thousandths of an em. */
const SENTENCES = [
  {
    text: "تلتزم الأطراف بتنفيذ جميع أحكام هذا العقد وفقا للقانون المعمول به",
    width: 20_587,
  },
  {
    text: "يجوز للمحكمة أن تقضي بالتعويض عن الضرر الذي لحق بالمستأجر",
    width: 21_307,
  },
] as const;
const TOLERANCE = 0.03;

const FACE = join(
  import.meta.dir,
  "../../../fonts/fonts",
  FONTSOURCE_PACKAGES[ARABIC_FALLBACK_FAMILY],
  "files",
  `${FONTSOURCE_PACKAGES[ARABIC_FALLBACK_FAMILY]}-arabic-400-normal.woff`,
);

test.skipIf(!existsSync(FACE))(
  "the Arabic fallback sets text as wide as the faces it stands in for",
  async () => {
    let total = 0;
    let expected = 0;
    const font = toSfntBytes(new Uint8Array(readFileSync(FACE))).unwrap();
    const shaper = await getShaper();
    for (const { text, width } of SENTENCES) {
      const { glyphs, unitsPerEm } = shaper.shapeRun({
        font,
        text,
        direction: SHAPING_DIRECTION.rightToLeft,
        script: "Arab",
      });
      expect(glyphs.every(({ glyphId }) => glyphId !== 0)).toBe(true);
      total +=
        glyphs.reduce((sum, { xAdvance }) => sum + xAdvance, 0) / unitsPerEm;
      expected += width / 1000;
    }
    expect(Math.abs(total / expected - 1)).toBeLessThan(TOLERANCE);
  },
);
