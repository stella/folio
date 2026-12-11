/**
 * What placement has to get right, in the scripts that need it.
 *
 * Each case asserts something a `cmap` lookup per code point cannot produce, so
 * a regression to unshaped output fails here rather than reaching a reader.
 */

import { describe, expect, test } from "bun:test";

import {
  readShapingTestFont,
  SHAPING_TEST_FONTS_INSTALLED,
  SHAPING_TEST_FONTS_SKIP_REASON,
  type ShapingTestScript,
} from "../fonts/sfnt/__tests__/testFonts";
import { toSfntBytes } from "../fonts/sfnt/woff";
import {
  advancesPerCodePointPx,
  directionOf,
  needsShaping,
  placeRun,
} from "./placeRun";
import { getShaper, type Shaper, SHAPING_DIRECTION } from "./shaper";

const FONT_SIZE_PX = 16;

/** beh twice: the first takes an initial form, the last a final one. */
const BEH_TWICE = "بب";
/** beh, yeh, teh: a word whose every letter joins. */
const ARABIC_WORD = "بيت";
/** lam then alef. */
const LAM_ALEF = "لا";
/** ka, virama, ssa: a Devanagari cluster that forms a conjunct. */
const DEVANAGARI_CLUSTER = "क्ष";
/** shin with its dot and a vowel point, both positioned on the letter. */
const HEBREW_POINTED = "שָׁ";

const faceOf = async (script: ShapingTestScript): Promise<Uint8Array> => {
  const woff = await readShapingTestFont(script);
  const sfnt = toSfntBytes(woff);
  if (sfnt.isErr()) {
    throw sfnt.error;
  }
  return sfnt.value;
};

const glyphIdsOf = (
  shaper: Shaper,
  font: Uint8Array,
  text: string,
): readonly number[] =>
  placeRun({ shaper, font, text, fontSizePx: FONT_SIZE_PX }).map(
    ({ glyphId }) => glyphId,
  );

describe("which script a run is in", () => {
  test("Latin, Cyrillic and Greek need no shaping", () => {
    expect(needsShaping("Smlouva")).toBe(false);
    expect(needsShaping("Договор")).toBe(false);
    expect(needsShaping("Σύμβαση")).toBe(false);
  });

  test("the scripts that shape are recognised as such", () => {
    expect(needsShaping(ARABIC_WORD)).toBe(true);
    expect(needsShaping(DEVANAGARI_CLUSTER)).toBe(true);
    expect(needsShaping(HEBREW_POINTED)).toBe(true);
  });

  test("only the bidirectional scripts run right to left", () => {
    expect(directionOf(ARABIC_WORD)).toBe(SHAPING_DIRECTION.rightToLeft);
    expect(directionOf(HEBREW_POINTED)).toBe(SHAPING_DIRECTION.rightToLeft);
    // Devanagari shapes, and reads left to right.
    expect(directionOf(DEVANAGARI_CLUSTER)).toBe(SHAPING_DIRECTION.leftToRight);
    expect(directionOf("Smlouva")).toBe(SHAPING_DIRECTION.leftToRight);
  });
});

describe.skipIf(!SHAPING_TEST_FONTS_INSTALLED)(
  `placement (${SHAPING_TEST_FONTS_SKIP_REASON})`,
  () => {
    test("a letter takes a different glyph from its position in a word", async () => {
      const shaper = await getShaper();
      const font = await faceOf("arabic");

      // The sharpest test of joining: one letter, twice. A per-code-point
      // lookup gives the same glyph both times.
      const pair = glyphIdsOf(shaper, font, BEH_TWICE);
      expect(new Set(pair).size).toBeGreaterThan(1);

      // And the form a letter takes alone is not the one it takes in a word.
      const alone = glyphIdsOf(shaper, font, "ل");
      const joined = glyphIdsOf(shaper, font, LAM_ALEF);
      expect(joined).not.toEqual(expect.arrayContaining([...alone]));
    });

    test("a right-to-left run comes back in visual order", async () => {
      const shaper = await getShaper();
      const placed = placeRun({
        shaper,
        font: await faceOf("arabic"),
        text: ARABIC_WORD,
        fontSizePx: FONT_SIZE_PX,
      });

      // Clusters index the source text, so a run painted left to right walks
      // them backwards: the first glyph on the page is the last character read.
      const clusters = placed.map(({ clusterIndex }) => clusterIndex);
      expect(clusters).toEqual(
        [...clusters].sort((left, right) => right - left),
      );
    });

    test("a Devanagari conjunct is one cluster over several characters", async () => {
      const shaper = await getShaper();
      const placed = placeRun({
        shaper,
        font: await faceOf("devanagari"),
        text: DEVANAGARI_CLUSTER,
        fontSizePx: FONT_SIZE_PX,
      });

      // Three characters, one cluster: the conjunct is a glyph no single
      // character maps to, and the whole cluster's width belongs to it.
      expect(new Set(placed.map(({ clusterIndex }) => clusterIndex)).size).toBe(
        1,
      );
      const advances = advancesPerCodePointPx(
        placed,
        [...DEVANAGARI_CLUSTER].length,
      );
      expect(advances).toHaveLength(3);
      expect(advances.at(0)).toBeGreaterThan(0);
      expect(advances.at(1)).toBe(0);
      expect(advances.at(2)).toBe(0);
    });

    test("a Hebrew point is placed on its letter rather than after it", async () => {
      const shaper = await getShaper();
      const placed = placeRun({
        shaper,
        font: await faceOf("hebrew"),
        text: HEBREW_POINTED,
        fontSizePx: FONT_SIZE_PX,
      });

      // A point advances the pen by nothing and sits where the shaper puts it,
      // which is what makes it a point rather than a following character.
      const marks = placed.filter(({ xAdvancePx }) => xAdvancePx === 0);
      expect(marks.length).toBeGreaterThan(0);
      expect(
        marks.some(
          ({ xOffsetPx, yOffsetPx }) => xOffsetPx !== 0 || yOffsetPx !== 0,
        ),
      ).toBe(true);
    });

    test("advances sum to the run's own width whatever the clusters", async () => {
      const shaper = await getShaper();
      const placed = placeRun({
        shaper,
        font: await faceOf("arabic"),
        text: ARABIC_WORD,
        fontSizePx: FONT_SIZE_PX,
      });

      const shaped = placed.reduce(
        (total, { xAdvancePx }) => total + xAdvancePx,
        0,
      );
      const perCodePoint = advancesPerCodePointPx(
        placed,
        [...ARABIC_WORD].length,
      ).reduce((total, advance) => total + advance, 0);
      // Line breaking reads the per-code-point numbers, so they have to add up
      // to what the run actually occupies.
      expect(perCodePoint).toBeCloseTo(shaped, 10);
    });

    test("a run scales with its size", async () => {
      const shaper = await getShaper();
      const font = await faceOf("arabic");
      const options = { shaper, font, text: ARABIC_WORD } as const;

      const small = placeRun({ ...options, fontSizePx: 10 });
      const large = placeRun({ ...options, fontSizePx: 20 });

      const width = (glyphs: typeof small): number =>
        glyphs.reduce((total, { xAdvancePx }) => total + xAdvancePx, 0);
      expect(width(large)).toBeCloseTo(width(small) * 2, 10);
    });

    test("shapes a variable face at the requested wght coordinate", async () => {
      const shaper = await getShaper();
      const baseSfnt = await faceOf("arabic");
      const variableSfnt = withSyntheticWeightAxis(baseSfnt, 200);

      const regular = placeRun({
        shaper,
        font: variableSfnt,
        text: ARABIC_WORD,
        fontSizePx: FONT_SIZE_PX,
        weight: 400,
      });
      const bold = placeRun({
        shaper,
        font: variableSfnt,
        text: ARABIC_WORD,
        fontSizePx: FONT_SIZE_PX,
        weight: 700,
      });

      const widthOf = (glyphs: readonly { readonly xAdvancePx: number }[]) =>
        glyphs.reduce((sum, { xAdvancePx }) => sum + xAdvancePx, 0);
      expect(widthOf(bold)).toBeGreaterThan(widthOf(regular));
    });
  },
);

describe("placeRun weight forwarding", () => {
  test("passes the requested wght coordinate to the shaper", () => {
    const receivedWeights: (number | undefined)[] = [];
    const spyShaper = {
      resolveBidi: () => ({ paragraphLevel: 0, levels: [], visualOrder: [] }),
      shapeRun: (request: { readonly weight?: number }) => {
        receivedWeights.push(request.weight);
        return {
          unitsPerEm: 1000,
          glyphs: [
            {
              glyphId: 1,
              cluster: 0,
              xAdvance: request.weight === 700 ? 700 : 500,
              yAdvance: 0,
              xOffset: 0,
              yOffset: 0,
            },
          ],
        };
      },
    };

    const regular = placeRun({
      shaper: spyShaper,
      font: new Uint8Array(),
      text: "A",
      fontSizePx: 10,
      weight: 400,
    });
    const bold = placeRun({
      shaper: spyShaper,
      font: new Uint8Array(),
      text: "A",
      fontSizePx: 10,
      weight: 700,
    });

    expect(receivedWeights).toEqual([400, 700]);
    expect(regular[0]?.xAdvancePx).toBe(5);
    expect(bold[0]?.xAdvancePx).toBe(7);
  });
});

/**
 * Rebuild an sfnt binary with synthetic `fvar` (`wght` 400..700) and `HVAR`
 * tables that add `deltaUnits` to every glyph's horizontal advance at `wght=700`.
 */
function withSyntheticWeightAxis(
  sfnt: Uint8Array,
  deltaUnits: number,
): Uint8Array {
  const view = new DataView(sfnt.buffer, sfnt.byteOffset, sfnt.byteLength);
  const version = view.getUint32(0);
  const numTables = view.getUint16(4);
  const tables = new Map<string, Uint8Array>();
  for (let i = 0; i < numTables; i += 1) {
    const entry = 12 + i * 16;
    const tag = String.fromCharCode(
      view.getUint8(entry),
      view.getUint8(entry + 1),
      view.getUint8(entry + 2),
      view.getUint8(entry + 3),
    );
    const offset = view.getUint32(entry + 8);
    const length = view.getUint32(entry + 12);
    tables.set(tag, sfnt.slice(offset, offset + length));
  }

  // fvar: 1 axis ('wght', min=400, default=400, max=700), 0 instances.
  const fvar = new Uint8Array(36);
  const fvarView = new DataView(fvar.buffer);
  fvarView.setUint16(0, 1); // majorVersion
  fvarView.setUint16(2, 0); // minorVersion
  fvarView.setUint16(4, 16); // axesArrayOffset
  fvarView.setUint16(6, 2); // reserved
  fvarView.setUint16(8, 1); // axisCount
  fvarView.setUint16(10, 20); // axisSize
  fvarView.setUint16(12, 0); // instanceCount
  fvarView.setUint16(14, 4); // instanceSize
  fvar.set([0x77, 0x67, 0x68, 0x74], 16); // 'wght'
  fvarView.setInt32(20, 400 << 16); // minValue
  fvarView.setInt32(24, 400 << 16); // defaultValue
  fvarView.setInt32(28, 700 << 16); // maxValue
  fvarView.setUint16(32, 0); // flags
  fvarView.setUint16(34, 256); // axisNameID

  // HVAR: ItemVariationStore with 1 region (wght 0..1..1) and 1 ItemVariationData
  // row (+deltaUnits), mapped to every glyph via a 1-entry DeltaSetIndexMap.
  // Layout:
  //   0..20: HVAR header (major=1, minor=0, ivsOffset=20, advMapOffset=54, lsb=0, rsb=0)
  //   20..54: ItemVariationStore (34 bytes)
  //     20..28: format=1, regionListOffset=12, dataCount=1, dataOffsets[0]=22
  //     32..42: VariationRegionList (axisCount=1, regionCount=1, region: start=0, peak=0x4000, end=0x4000)
  //     42..54: ItemVariationData (itemCount=1, shortDeltaCount=1, regionIndexCount=1, regionIndices=[0], deltaSets=[[deltaUnits]])
  //   54..59: DeltaSetIndexMap (format=0, entryFormat=0x00, mapCount=1, mapData=[0])
  const hvar = new Uint8Array(60);
  const hvarView = new DataView(hvar.buffer);
  hvarView.setUint16(0, 1); // majorVersion
  hvarView.setUint16(2, 0); // minorVersion
  hvarView.setUint32(4, 20); // itemVariationStoreOffset
  hvarView.setUint32(8, 54); // advanceWidthMappingOffset
  hvarView.setUint32(12, 0); // lsbMappingOffset
  hvarView.setUint32(16, 0); // rsbMappingOffset
  // ItemVariationStore at 20
  hvarView.setUint16(20, 1); // format
  hvarView.setUint32(22, 12); // variationRegionListOffset (relative to 20 -> 32)
  hvarView.setUint16(26, 1); // itemVariationDataCount
  hvarView.setUint32(28, 22); // itemVariationDataOffsets[0] (relative to 20 -> 42)
  // VariationRegionList at 32
  hvarView.setUint16(32, 1); // axisCount
  hvarView.setUint16(34, 1); // regionCount
  hvarView.setInt16(36, 0); // startCoord = 0.0
  hvarView.setInt16(38, 0x4000); // peakCoord = 1.0 in F2DOT14
  hvarView.setInt16(40, 0x4000); // endCoord = 1.0
  // ItemVariationData at 42
  hvarView.setUint16(42, 1); // itemCount
  hvarView.setUint16(44, 1); // wordDeltaCount (1 int16 delta)
  hvarView.setUint16(46, 1); // regionIndexCount
  hvarView.setUint16(48, 0); // regionIndexes[0] = 0
  hvarView.setInt16(50, deltaUnits); // deltaSets[0][0]
  // DeltaSetIndexMap at 54
  hvarView.setUint8(54, 0); // format 0
  hvarView.setUint8(55, 0x00); // entryFormat: 1-byte entries, innerIndexBitCount=1
  hvarView.setUint16(56, 1); // mapCount = 1 (all glyphs clamp to entry 0 -> outer 0, inner 0)
  hvarView.setUint8(58, 0);

  tables.set("fvar", fvar);
  tables.set("HVAR", hvar);

  const sortedTags = [...tables.keys()].sort();
  const count = sortedTags.length;
  const headerSize = 12 + count * 16;
  let totalSize = headerSize;
  const paddedLengths = sortedTags.map((tag) => {
    const len = tables.get(tag)!.byteLength;
    const padded = (len + 3) & ~3;
    totalSize += padded;
    return { tag, len, padded };
  });

  const out = new Uint8Array(totalSize);
  const outView = new DataView(out.buffer);
  outView.setUint32(0, version);
  outView.setUint16(4, count);
  let dataOffset = headerSize;
  for (const [index, { tag, len, padded }] of paddedLengths.entries()) {
    const entry = 12 + index * 16;
    for (let c = 0; c < 4; c += 1) {
      out[entry + c] = tag.charCodeAt(c);
    }
    outView.setUint32(entry + 4, 0);
    outView.setUint32(entry + 8, dataOffset);
    outView.setUint32(entry + 12, len);
    out.set(tables.get(tag)!, dataOffset);
    dataOffset += padded;
  }
  return out;
}
