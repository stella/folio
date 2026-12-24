import { describe, expect, test } from "bun:test";

import { DEFAULT_TEXTBOX_MARGINS } from "../types";
import type { TableFragment, TableMeasure, TextBoxMeasure } from "../types";
import { fragmentMeasureSignature, measureSignature } from "./measureSignature";

const continuation: TableFragment = {
  kind: "table",
  blockId: "t1",
  x: 72,
  y: 72,
  width: 400,
  height: 60,
  fromRow: 3,
  toRow: 4,
  headerRowCount: 1,
  continuesFromPrev: true,
};

/** Row 0 repeats as the header; its first cell spans down into row 1. */
const tableWithRowHeights = (heights: readonly number[]): TableMeasure => ({
  kind: "table",
  columnWidths: [200, 200],
  totalWidth: 400,
  totalHeight: heights.reduce((sum, height) => sum + height, 0),
  rows: heights.map((height, index) => ({
    height,
    cells: [
      {
        blocks: [],
        width: 200,
        height,
        ...(index === 0 ? { rowSpan: 2 } : {}),
      },
      { blocks: [], width: 200, height },
    ],
  })),
});

describe("fragment measure signature", () => {
  test("leaves out the body rows a repeated header cell spans, since the header stops at its own rows", () => {
    expect(
      fragmentMeasureSignature(
        continuation,
        tableWithRowHeights([20, 30, 40, 30]),
      ),
    ).toBe(
      fragmentMeasureSignature(
        continuation,
        tableWithRowHeights([20, 40, 30, 30]),
      ),
    );
  });
});

test("a text box signature follows its corners and content insets", () => {
  const box: TextBoxMeasure = {
    kind: "textBox",
    width: 200,
    height: 100,
    cornerRadius: 0,
    contentInsets: DEFAULT_TEXTBOX_MARGINS,
    innerMeasures: [],
  };
  const signatures = [
    box,
    { ...box, cornerRadius: 10 },
    { ...box, contentInsets: { ...DEFAULT_TEXTBOX_MARGINS, bottom: 20 } },
  ].map(measureSignature);
  expect(new Set(signatures).size).toBe(signatures.length);
});
