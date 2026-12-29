import { afterEach, beforeEach, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { withFakeTextMeasure } from "./__tests__/fakeTextMeasure";
import {
  canvasFontSize,
  forgetCanvasSizes,
  learnCanvasSizes,
} from "./canvasFontSize";
import { getMeasureProvider } from "./measureProvider";

/**
 * A canvas that keeps font sizes as Chromium does: each asks for the font of
 * its hundredth, cut in single precision, and the first size to ask for a
 * hundredth decides what the font is. Every character is half its size wide.
 */
const chromiumWidths = () => {
  const fonts = new Map<number, number>();
  const cut = (px: number) => Math.trunc(Math.fround(Math.fround(px) * 100));
  return (text: string, px: number): number => {
    const slot = cut(cut(px) / 100);
    if (!fonts.has(slot)) fonts.set(slot, cut(px) / 100);
    return (text.length * (fonts.get(slot) ?? px)) / 2;
  };
};

const sizeOf = (font: string) =>
  Number(/([\d.]+)px/u.exec(font)?.at(1) ?? Number.NaN);

const canvasOf = (widthAt: (text: string, px: number) => number) => ({
  font: "",
  measureText(text: string) {
    // SAFETY: only the width is read.
    return { width: widthAt(text, sizeOf(this.font)) } as TextMetrics;
  },
});

const TEXT = "The Parties agree that this Agreement";
beforeEach(forgetCanvasSizes);
afterEach(forgetCanvasSizes);

/** Half points of a font size: the largest a document states is 1638pt. */
const halfPointsArb = fc.oneof(
  { weight: 4, arbitrary: fc.integer({ min: 2, max: 144 }) },
  { weight: 1, arbitrary: fc.integer({ min: 2, max: 3276 }) },
);

test(
  "a width is that of the exact size, whatever was measured before",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(halfPointsArb, { minLength: 1, maxLength: 60 }),
        fc.constantFrom(1, 0.8, 0.65, 2 / 3),
        (halfPoints, shrink) => {
          const widthAt = chromiumWidths();
          learnCanvasSizes(canvasOf(widthAt));
          for (const each of halfPoints) {
            const exact = (each / 2) * (96 / 72) * shrink;
            const { sizePx, scale } = canvasFontSize(exact);
            const expected = (TEXT.length * exact) / 2;
            expect(widthAt(TEXT, sizePx) * scale).toBeCloseTo(expected, 6);
            expect(exact - sizePx).toBeLessThan(0.07);
          }
        },
      ),
      {
        id: "a width is that of the exact size, whatever was measured before",
        numRuns: 200,
      },
    );
  },
  propertyTestTimeout(20_000),
);

test("a canvas that keeps sizes is asked for the exact one", () => {
  for (const widthOf of [
    (text: string, px: number) => (text.length * px) / 2,
    (text: string) => text.length * 6,
  ]) {
    forgetCanvasSizes();
    learnCanvasSizes(canvasOf(widthOf));
    expect(canvasFontSize(44 / 3)).toEqual({ sizePx: 44 / 3, scale: 1 });
  }
});

test("a canvas that also rounds letters to whole pixels stays within the cut", () => {
  const cut = chromiumWidths();
  const widthAt = (text: string, px: number) =>
    text.length * Math.round(cut("x", px));
  learnCanvasSizes(canvasOf(widthAt));
  for (const pt of [8, 9, 10, 10.5, 11, 11.5, 12, 14]) {
    const exact = (pt * 96) / 72;
    const { sizePx, scale } = canvasFontSize(exact);
    const painted = widthAt(TEXT, exact);
    const measured = widthAt(TEXT, sizePx) * scale;
    expect(Math.abs(measured / painted - 1)).toBeLessThan(0.001);
  }
});

test("a size no document states is passed on", () => {
  learnCanvasSizes(canvasOf(chromiumWidths()));
  for (const sizePx of [0, 1e6, Number.POSITIVE_INFINITY, Number.NaN])
    expect(canvasFontSize(sizePx)).toEqual({ sizePx, scale: 1 });
});

test("the page's canvas is asked by the first size, not before", () => {
  let asked = 0;
  const widthAt = chromiumWidths();
  const originalDocument = globalThis.document;
  Object.defineProperty(globalThis, "document", {
    configurable: true,
    value: {
      createElement: () => ({
        getContext: () => {
          asked += 1;
          return canvasOf(widthAt);
        },
      }),
    },
  });
  try {
    expect(canvasFontSize(44 / 3).sizePx).toBe(14.66);
    expect(canvasFontSize(32 / 3).scale).toBeGreaterThan(1);
    expect(asked).toBe(1);
  } finally {
    Object.defineProperty(globalThis, "document", {
      configurable: true,
      value: originalDocument,
    });
  }
});

test("a text and its characters measure the exact size in a cutting canvas", async () => {
  const widthAt = chromiumWidths();
  await withFakeTextMeasure(
    () => {
      const provider = getMeasureProvider();
      for (const fontSize of [8, 10, 11, 11.5, 12, 14]) {
        const expected = (TEXT.length * fontSize * (96 / 72)) / 2;
        const style = { fontFamily: "Arial", fontSize };
        expect(provider.measureTextWidth(TEXT, style)).toBeCloseTo(expected, 6);
        expect(provider.measureRun(TEXT, style).width).toBeCloseTo(expected, 6);
      }
    },
    { charWidth: (_, font) => widthAt("x", sizeOf(font)) },
  );
});
