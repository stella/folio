import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "./measure/measureBlocks";
import { NO_FIELD_VALUES } from "./measure/measureParagraph";
import type { TableFragmentOpening } from "./measure/measureTypes";
import { openedTableMeasure } from "./measure/tableFragmentRows";
import { resolveEffectiveParagraphSpacingTree } from "./paragraphSpacing";
import { tableGeometrySource } from "./tableRowBreak";
import { tableSliceOpening } from "./tableSliceOpening";
import type { ParagraphBlock, TableBlock, TableRow } from "./types";

const WIDTH = 200;
const NESTED_ROWS = 12;
/** The nested row a page's cut lands on top of. */
const CUT_ROW = 6;

const paragraph = (id: string): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [{ kind: "text", text: "Ab" }],
});

/**
 * Nested rows under a thick bottom edge: a row the cut opens owns its thin
 * top there, which grows it.
 */
const nested: TableBlock = {
  kind: "table",
  id: "inner",
  columnWidths: [WIDTH - 4],
  rows: Array.from({ length: NESTED_ROWS }, (_, index) => ({
    id: `r${String(index)}`,
    cells: [
      {
        id: `c${String(index)}`,
        padding: { top: 0, right: 0, bottom: 0, left: 0 },
        borders: {
          top: { width: 1, style: "solid", color: "#000000" },
          bottom: { width: 3, style: "solid", color: "#000000" },
        },
        blocks: [paragraph(`p${String(index)}`)],
      },
    ],
  })),
};

const holding = (row: Partial<TableRow>): TableBlock => ({
  kind: "table",
  id: "outer",
  columnWidths: [WIDTH],
  rows: [
    {
      id: "holder",
      ...row,
      cells: [
        {
          id: "cell",
          padding: { top: 0, right: 2, bottom: 0, left: 2 },
          blocks: [nested, paragraph("after")],
        },
      ],
    },
  ],
});

type OpeningAtCut = {
  readonly opening: TableFragmentOpening | undefined;
  /** How much the nested table's own opening grew it. */
  readonly innerGrowth: number;
};

/** The opening a cut on top of `CUT_ROW` of the nested table gives. */
const openingAtCut = (block: TableBlock): OpeningAtCut => {
  let result: OpeningAtCut | undefined;
  withFakeTextMeasure(
    () => {
      const measure = measureBlocks(
        resolveEffectiveParagraphSpacingTree([block]),
        WIDTH,
        NO_FIELD_VALUES,
      ).at(0);
      const innerMeasure =
        measure?.kind === "table"
          ? measure.rows[0]?.cells[0]?.blocks[0]
          : undefined;
      if (measure?.kind !== "table" || innerMeasure?.kind !== "table") {
        throw new TypeError("Expected the tables' measures");
      }
      const cut = innerMeasure.rows
        .slice(0, CUT_ROW)
        .reduce((top, row) => top + row.height, 0);
      const opening = tableSliceOpening({
        measure,
        before: undefined,
        band: {
          source: tableGeometrySource(block, measure),
          rows: [
            {
              row: block.rows[0] ?? panic("the table has a row"),
              top: 0,
              bottom: measure.rows[0]?.height ?? 0,
            },
          ],
        },
        bandStart: 0,
        nextTop: cut,
        shownThrough: cut,
        shown: "throughCut",
        rowAbove: { kind: "opensFragment" },
      });
      const innerOpening = opening?.nested.get(nested.id);
      result = {
        opening,
        innerGrowth:
          openedTableMeasure({
            block: nested,
            measure: innerMeasure,
            opening: innerOpening,
          }).totalHeight - innerMeasure.totalHeight,
      };
    },
    { charWidth: fixedCharWidth(5) },
  );
  return result ?? panic("the measured case ran");
};

describe("table slice opening", () => {
  test("a nested table the cut crosses opens, and its holding cell grows after it", () => {
    const { opening, innerGrowth } = openingAtCut(holding({}));
    expect(innerGrowth).toBeGreaterThan(0);
    expect(opening?.gaps).toEqual([
      {
        rowIndex: 0,
        cellIndex: 0,
        anchor: { kind: "block", block: 1 },
        by: innerGrowth,
      },
    ]);
  });

  test("a nested table in a row that cannot grow for it stays unopened", () => {
    const { opening, innerGrowth } = openingAtCut(
      holding({ heightRule: "exact", height: 600 }),
    );
    expect(innerGrowth).toBe(0);
    expect(opening).toBeUndefined();
  });
});
