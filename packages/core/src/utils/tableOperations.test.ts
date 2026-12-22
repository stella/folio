import { describe, expect, test } from "bun:test";

import {
  addColumn,
  splitCell,
  TABLE_PROPERTY_JUSTIFICATIONS,
  toTablePropertyJustification,
} from "./tableOperations";

describe("editable table placement", () => {
  test("keeps every schema placement available to property dialogs", () => {
    expect(TABLE_PROPERTY_JUSTIFICATIONS).toEqual([
      "left",
      "center",
      "right",
      "start",
      "end",
    ]);
    expect(
      TABLE_PROPERTY_JUSTIFICATIONS.map(toTablePropertyJustification),
    ).toEqual(TABLE_PROPERTY_JUSTIFICATIONS);
  });

  test.each([undefined, null, "both"])(
    'falls back from "$p" to left',
    (value) => {
      expect(toTablePropertyJustification(value)).toBe("left");
    },
  );
});

test("insertion before the second column follows the first cell", () => {
  const cells = ["A", "B"].map((id) => ({
    type: "tableCell" as const,
    id,
    content: [],
  }));
  const result = addColumn(
    {
      type: "table",
      rows: [{ type: "tableRow", cells }],
      columnWidths: [100, 200],
    },
    1,
    "before",
  );
  expect(result.columnWidths).toEqual([100, 200, 200]);
  expect(result.rows.at(0)?.cells.map((cell) => cell.id)).toEqual([
    "A",
    undefined,
    "B",
  ]);
});

test("splitting one vertical group preserves both groups' content and the other merge", () => {
  const rows = (["restart", "continue", "restart", "continue"] as const).map(
    (vMerge, index) => ({
      type: "tableRow" as const,
      cells: [
        {
          type: "tableCell" as const,
          formatting: { vMerge },
          content: [
            {
              type: "paragraph" as const,
              paraId: String(20000000 + index),
              content: [],
            },
          ],
        },
      ],
    }),
  );
  for (const index of [0, 2]) {
    const result = splitCell({ type: "table", rows }, index, 0);
    expect(result.rows.map((row) => row.cells.at(0)?.content)).toEqual(
      rows.map((row) => row.cells.at(0)?.content),
    );
    expect(
      result.rows.map((row) => row.cells.at(0)?.formatting?.vMerge),
    ).toEqual(
      index === 0
        ? [undefined, undefined, "restart", "continue"]
        : ["restart", "continue", undefined, undefined],
    );
  }
});
