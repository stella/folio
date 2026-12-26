import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { resetCanvasContext } from "../layout-engine/measure/measureContainer";
import { getParagraphLineGeometry } from "../layout-engine/measure/paragraphMeasureShared";
import type { MeasuredLine, ParagraphBlock } from "../layout-engine/types";
import { fakeDocument } from "./__tests__/fakeDom";
import type { FakeElement } from "./__tests__/fakeDom";
import { renderLine } from "./renderParagraph";

const CHAR_PX = 5;
const BODY_WIDTH_PX = 300;

/**
 * Total width the painted spaces give back: each element's negative
 * `word-spacing` applies to the ASCII spaces it holds directly.
 */
function paintedSpaceContraction(element: FakeElement): number {
  const ownText = element.children.length === 0 ? element.textContent : "";
  const wordSpacing = Number.parseFloat(element.style["wordSpacing"] ?? "0");
  const spaces = [...ownText].filter((character) => character === " ").length;
  let contraction = Number.isFinite(wordSpacing) ? -wordSpacing * spaces : 0;
  for (const child of element.children) {
    contraction += paintedSpaceContraction(child);
  }
  return contraction;
}

const firstLineCase = fc.record({
  left: fc.integer({ min: 0, max: 90 }),
  indent: fc.oneof(
    fc.record({ hanging: fc.integer({ min: 1, max: 90 }) }),
    fc.record({ firstLine: fc.integer({ min: 0, max: 60 }) }),
  ),
  marker: fc.option(fc.constantFrom("1.", "a)", "iv.", "10.2."), {
    nil: undefined,
  }),
  suffix: fc.constantFrom("tab" as const, "space" as const, "nothing" as const),
  words: fc.integer({ min: 3, max: 8 }),
  overflowPx: fc.integer({ min: 1, max: 8 }),
  hangingPunctuationWidth: fc.constantFrom(0, CHAR_PX),
});

test(
  "an overfull justified first line gives back the overflow its punctuation cannot hang",
  async () => {
    await assertProperty(
      fc.property(
        firstLineCase,
        ({
          left,
          indent,
          marker,
          suffix,
          words,
          overflowPx,
          hangingPunctuationWidth,
        }) => {
          withFakeTextMeasure(
            () => {
              const originalDocument = globalThis.document;
              Object.defineProperty(globalThis, "document", {
                value: fakeDocument,
                configurable: true,
              });
              resetCanvasContext();
              try {
                const wordsText = Array.from(
                  { length: words },
                  () => "lorem",
                ).join(" ");
                const text =
                  hangingPunctuationWidth > 0 ? `${wordsText}。` : wordsText;
                const block: ParagraphBlock = {
                  kind: "paragraph",
                  id: "00000001",
                  runs: [{ kind: "text", text }],
                  attrs: {
                    alignment: "justify",
                    indent: { left, ...indent },
                    ...(marker === undefined
                      ? {}
                      : { listMarker: marker, listMarkerSuffix: suffix }),
                  },
                };
                // The measurer's first-line budget: what the line breaker
                // admitted the overfull line against.
                const { baseFirstLineWidth } = getParagraphLineGeometry(
                  block,
                  BODY_WIDTH_PX + left,
                );
                const line: MeasuredLine = {
                  fromRun: 0,
                  fromChar: 0,
                  toRun: 0,
                  toChar: text.length,
                  width: baseFirstLineWidth + overflowPx,
                  hangingPunctuationWidth,
                  ascent: 10,
                  descent: 2,
                  lineHeight: 12,
                };
                const hanging = "hanging" in indent ? indent.hanging : 0;
                const firstLine = "firstLine" in indent ? indent.firstLine : 0;
                const lineEl = renderLine(
                  block,
                  line,
                  "justify",
                  fakeDocument,
                  {
                    availableWidth: BODY_WIDTH_PX,
                    isLastLine: false,
                    isFirstLine: true,
                    finalLineStretches: false,
                    firstLineIndentPx: hanging > 0 ? -hanging : firstLine,
                    leftIndentPx: left,
                  },
                ) as unknown as FakeElement;

                expect(paintedSpaceContraction(lineEl)).toBeCloseTo(
                  Math.max(0, overflowPx - hangingPunctuationWidth),
                  3,
                );
              } finally {
                resetCanvasContext();
                Object.defineProperty(globalThis, "document", {
                  value: originalDocument,
                  configurable: true,
                });
              }
            },
            { charWidth: fixedCharWidth(CHAR_PX) },
          );
        },
      ),
      {
        numRuns: 200,
        id: "overfull justified first lines preserve hanging punctuation",
      },
    );
  },
  propertyTestTimeout(15_000),
);
