import { afterAll, beforeAll, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { acquireHarnessDom } from "../../../../../test/harnessDom";
import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { spanTextOffset } from "../../internal/paintedSpan";
import { TEMPLATE_PREVIEW_RUN_CLASS } from "../../internal/templatePreviewRunClass";
import { measurePaintedSpanRange } from "./textStreamDom";

let releaseDom: (() => void) | undefined;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => {
  releaseDom?.();
});

type PaintedOffset = {
  pmStart: number;
  pmEnd: number;
  pmPosition: number;
  textLength: number;
};

const paintedTextOffset = ({
  pmStart,
  pmEnd,
  pmPosition,
  textLength,
}: PaintedOffset): number => {
  const span = document.createElement("span");
  span.dataset["pmStart"] = String(pmStart);
  span.dataset["pmEnd"] = String(pmEnd);
  return spanTextOffset(span, pmPosition, textLength);
};

setDefaultTimeout(propertyTestTimeout(5_000));

test("one-unit model ranges expose only the complete painted text's endpoints", async () => {
  await fc.assert(
    fc.property(
      fc.nat({ max: 1000 }),
      fc.string({ maxLength: 200 }),
      (pmStart, text) => {
        const projection = {
          pmStart,
          pmEnd: pmStart + 1,
          textLength: text.length,
        };
        expect(paintedTextOffset({ ...projection, pmPosition: pmStart })).toBe(
          0,
        );
        expect(
          paintedTextOffset({ ...projection, pmPosition: pmStart + 1 }),
        ).toBe(text.length);
        expect(
          paintedTextOffset({ ...projection, pmPosition: pmStart - 1 }),
        ).toBe(0);
        expect(
          paintedTextOffset({ ...projection, pmPosition: pmStart + 2 }),
        ).toBe(text.length);
      },
    ),
    propertyConfig({ numRuns: 100 }),
  );
});

test("a span's ends are its text's ends, however long the text", async () => {
  await fc.assert(
    fc.property(
      fc.nat({ max: 1000 }),
      fc.integer({ min: 1, max: 60 }),
      fc.integer({ min: 1, max: 60 }),
      (pmStart, positions, textLength) => {
        const pmEnd = pmStart + positions;
        const offsets = Array.from({ length: positions + 1 }, (_, index) =>
          paintedTextOffset({
            pmStart,
            pmEnd,
            pmPosition: pmStart + index,
            textLength,
          }),
        );
        expect(offsets.at(0)).toBe(0);
        expect(offsets.at(-1)).toBe(textLength);
        expect(offsets).toEqual(offsets.toSorted((a, b) => a - b));
      },
    ),
    propertyConfig({ numRuns: 100 }),
  );
});

test("literal model ranges retain their exact UTF-16 offsets", async () => {
  await fc.assert(
    fc.property(
      fc.record({
        pmStart: fc.nat({ max: 1000 }),
        textLength: fc.integer({ min: 2, max: 200 }),
        offset: fc.integer({ min: -20, max: 220 }),
      }),
      ({ pmStart, textLength, offset }) => {
        expect(
          paintedTextOffset({
            pmStart,
            pmEnd: pmStart + textLength,
            pmPosition: pmStart + offset,
            textLength,
          }),
        ).toBe(Math.max(0, Math.min(textLength, offset)));
      },
    ),
    propertyConfig({ numRuns: 100 }),
  );
});

test("an empty range measures nothing of a value painted as one piece", () => {
  const span = document.createElement("span");
  span.className = TEMPLATE_PREVIEW_RUN_CLASS;
  span.dataset["pmStart"] = "1";
  span.dataset["pmEnd"] = "9";
  span.textContent = "Beta";
  expect(measurePaintedSpanRange(span, 5, 5).type).toBe("outside");
  expect(measurePaintedSpanRange(span, 5, 6).type).toBe("text");
});
