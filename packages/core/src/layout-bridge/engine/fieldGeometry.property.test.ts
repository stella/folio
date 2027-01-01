/**
 * Found from the measured line alone, a field takes the room its result
 * takes: the caret, the selection and a click around it are where they are
 * around the same text in a plain run.
 */
import { panic } from "better-result";
import { beforeEach, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { layoutDocument } from "../../layout-engine";
import { installFixedWidthProvider } from "../../layout-engine/measure/__tests__/fixedWidthProvider";
import {
  measureParagraph,
  NO_FIELD_VALUES,
} from "../../layout-engine/measure/measureParagraph";
import type {
  FieldTextValues,
  ParagraphBlock,
  Run,
} from "../../layout-engine/types";
import { clickToPositionInParagraph, positionToX } from "./clickToPosition";
import { getCaretPosition, selectionToRects } from "./selectionRects";

beforeEach(() => installFixedWidthProvider());

const WIDTH = 4000;

const plain = (maxLength: number) =>
  fc.string({ unit: fc.constantFrom("v", "W", "1"), minLength: 0, maxLength });

const paragraphCase = fc.record({
  before: plain(6),
  /** One character, as a page number, up to a whole heading. */
  result: plain(60).filter((result) => result !== ""),
  after: plain(6),
  fontSize: fc.constantFrom(8, 11, 20),
  rtl: fc.boolean(),
  alignment: fc.constantFrom("left" as const, "center", "right"),
  value: fc.constantFrom("cached", "fixed", "perPage"),
});
type ParagraphCase =
  typeof paragraphCase extends fc.Arbitrary<infer Value> ? Value : never;

/** The paragraph, its layout, and where its middle run starts and ends. */
const laidOut = (
  { before, result, after, fontSize, rtl, alignment, value }: ParagraphCase,
  kind: "field" | "text",
) => {
  const start = 1 + before.length;
  const end = start + (kind === "field" ? 1 : result.length);
  const text = (value_: string, pmStart: number): Run[] =>
    value_ === ""
      ? []
      : [
          {
            kind: "text",
            text: value_,
            pmStart,
            pmEnd: pmStart + value_.length,
          },
        ];
  const place = { fontSize, rtl, pmStart: start, pmEnd: end };
  const block: ParagraphBlock = {
    kind: "paragraph",
    id: "p",
    pmStart: 0,
    pmEnd: end + after.length + 1,
    attrs: { alignment, ...(rtl ? { bidi: true } : {}) },
    runs: [
      ...text(before, 1),
      kind === "text"
        ? { ...place, kind, text: result }
        : {
            ...place,
            kind,
            fieldType: "OTHER",
            fallback: value === "cached" ? result : "stale",
          },
      ...text(after, end),
    ],
  };
  const fieldValues: FieldTextValues =
    value === "cached"
      ? NO_FIELD_VALUES
      : new Map([
          [
            start,
            value === "fixed"
              ? { type: "fixed", text: result }
              : { type: "perPage", measureText: result },
          ],
        ]);
  const measure = measureParagraph(block, WIDTH, { fieldValues });
  const layout = layoutDocument([block], [measure], {
    pageSize: { w: WIDTH, h: 500 },
    margins: { top: 0, right: 0, bottom: 0, left: 0 },
  });
  return { block, measure, layout, start, end };
};
type LaidOut = ReturnType<typeof laidOut>;

const caretX = ({ layout, block, measure }: LaidOut, position: number) => {
  const found = getCaretPosition(layout, [block], [measure], position);
  return found.type === "shown"
    ? found.caret.x
    : panic("The caret is on the page.");
};

const clickAt = ({ block, measure }: LaidOut, localX: number) =>
  clickToPositionInParagraph({
    fragment: {
      kind: "paragraph",
      blockId: block.id,
      x: 0,
      y: 0,
      width: WIDTH,
      height: measure.totalHeight,
      fromLine: 0,
      toLine: measure.lines.length,
    },
    block,
    measure,
    pageIndex: 0,
    localX,
    localY: 1,
  })?.pmPosition;

test(
  "carets, selections and clicks around a field give it its result's room",
  async () => {
    await assertProperty(
      fc.property(paragraphCase, (generated) => {
        const field = laidOut(generated, "field");
        const text = laidOut(generated, "text");
        const { before, after } = generated;

        // Each place around the field, in both documents.
        const places = [
          ...Array.from({ length: before.length + 1 }, (_, at) => [
            1 + at,
            1 + at,
          ]),
          ...Array.from({ length: after.length + 1 }, (_, at) => [
            field.end + at,
            text.end + at,
          ]),
        ];
        for (const [inField = 0, inText = 0] of places) {
          expect(caretX(field, inField)).toBeCloseTo(caretX(text, inText), 6);
          expect(
            positionToX(field.block, field.measure, inField, WIDTH)?.x,
          ).toBeCloseTo(
            positionToX(text.block, text.measure, inText, WIDTH)?.x ??
              Number.NaN,
            6,
          );
        }

        const selected = ({ layout, block, measure, start, end }: LaidOut) =>
          selectionToRects(layout, [block], [measure], start, end).map(
            ({ x, width }) => [x.toFixed(6), width.toFixed(6)],
          );
        expect(selected(field)).toEqual(selected(text));

        // Just inside each end of the field, and past the text after it.
        const left = caretX(field, field.start);
        const right = caretX(field, field.end);
        const quarter = (right - left) / 4;
        expect(clickAt(field, left + quarter)).toBe(field.start);
        expect(clickAt(field, right - quarter)).toBe(field.end);
        if (after !== "") {
          expect(clickAt(field, caretX(field, field.end + after.length))).toBe(
            field.end + after.length,
          );
        }
      }),
      { id: "field-geometry-takes-its-result-width" },
    );
  },
  propertyTestTimeout(30_000),
);
