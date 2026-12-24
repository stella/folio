import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { TableBlock } from "../types";
import { measureTableBlock } from "./measureBlocks";
import { NO_FIELD_VALUES } from "./measureParagraph";
import { resolveTableInlineOffset } from "./tableInlinePlacement";

setDefaultTimeout(propertyTestTimeout(30_000));

const FULL_WIDTH = 5000;
/** A grid this close to the table width is kept as it is. */
const GRID_TOLERANCE_PX = 1;

// Every column stays wider than its cell margins, which autofit would grow it to.
const frameWidthArbitrary = fc.integer({ min: 600, max: 900 });
const shapeArbitrary = fc.record({
  left: fc.integer({ min: 0, max: 20 }),
  right: fc.integer({ min: 0, max: 20 }),
  columns: fc.array(fc.integer({ min: 150, max: 300 }), {
    minLength: 1,
    maxLength: 3,
  }),
  layout: fc.constantFrom("fixed", "autofit"),
  bidi: fc.boolean(),
});

type Shape = typeof shapeArbitrary extends fc.Arbitrary<infer T> ? T : never;

const tableOf = (
  { left, right, columns, layout, bidi }: Shape,
  width: number,
): TableBlock => ({
  kind: "table",
  id: "table",
  width,
  widthType: "pct",
  layout,
  bidi,
  columnWidths: columns,
  rows: [
    {
      id: "row",
      cells: columns.map((_, index) => ({
        id: `cell-${index}`,
        blocks: [],
        padding: { top: 0, right, bottom: 0, left },
      })),
    },
  ],
});

describe("the width a percentage table is a share of", () => {
  test("indents to the text: a full table's outer text stands on the frame's edges", () => {
    assertProperty(
      fc.property(
        shapeArbitrary,
        frameWidthArbitrary,
        fc.constantFrom("left", "center"),
        (shape, frameWidth, justification) => {
          const table: TableBlock = {
            ...tableOf(shape, FULL_WIDTH),
            justification,
            indentCompatibility: { type: "legacy" },
          };
          const { totalWidth } = measureTableBlock(
            table,
            frameWidth,
            NO_FIELD_VALUES,
          );
          expect(
            Math.abs(totalWidth - (frameWidth + shape.left + shape.right)),
          ).toBeLessThanOrEqual(GRID_TOLERANCE_PX);
          if (justification === "left") {
            const border = resolveTableInlineOffset({
              table,
              frameWidth,
              tableWidth: totalWidth,
            });
            // A right-to-left table stands on the frame's right edge.
            const textEdge = shape.bidi
              ? border + totalWidth - shape.right - frameWidth
              : border + shape.left;
            expect(textEdge).toBeCloseTo(0, 6);
          }
        },
      ),
      { id: "a full percentage table puts its text on the frame edges" },
    );
  });

  test("indents to the border: a percentage is a share of the frame", () => {
    assertProperty(
      fc.property(
        shapeArbitrary,
        frameWidthArbitrary,
        fc.integer({ min: 2500, max: FULL_WIDTH }),
        (shape, frameWidth, width) => {
          const { totalWidth } = measureTableBlock(
            tableOf(shape, width),
            frameWidth,
            NO_FIELD_VALUES,
          );
          expect(
            Math.abs(totalWidth - (frameWidth * width) / FULL_WIDTH),
          ).toBeLessThanOrEqual(GRID_TOLERANCE_PX);
        },
      ),
      { id: "a percentage table is a share of the frame" },
    );
  });
});
