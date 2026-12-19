import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { resolveEffectiveParagraphSpacingTree } from "../paragraphSpacing";
import type {
  CellBorderSpec,
  ParagraphBlock,
  TableBlock,
  TableCell,
} from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import { measureBlocks } from "./measureBlocks";
import { NO_FIELD_VALUES } from "./measureParagraph";
import { buildTableCellGrid } from "./tableCellGrid";
import { openedTableMeasure } from "./tableFragmentRows";
import { exactTableRowHeight, tableFragmentOpening } from "./tableRowHeight";

const TOP_BAND = 4;
const solid = (width: number): CellBorderSpec => ({
  width,
  color: "#000000",
  style: "solid",
});

const lines = (id: string, count: number): ParagraphBlock[] =>
  Array.from({ length: count }, (_, index) => {
    const pmStart = 2 + (id === "long" ? 0 : 100) + index * 10;
    return {
      kind: "paragraph",
      id: `${id}-${String(index)}`,
      pmStart,
      pmEnd: pmStart + 4,
      runs: [
        { kind: "text", text: "Ab", pmStart: pmStart + 1, pmEnd: pmStart + 3 },
      ],
    } satisfies ParagraphBlock;
  });

const merged = (id: string, rowSpan: number): TableCell => ({
  id,
  rowSpan,
  borders: { top: solid(TOP_BAND) },
  blocks: lines(id, rowSpan),
});

/**
 * Two merged cells start at a row a continuation opens with, the longer
 * span to the left. Under a row that owns their shared edge they reserve no
 * top band; opening the page, each needs one.
 */
const table: TableBlock = {
  kind: "table",
  id: "t",
  columnWidths: [100, 100],
  rows: [
    {
      id: "above",
      cells: [
        {
          id: "above-cell",
          colSpan: 2,
          borders: { bottom: solid(TOP_BAND) },
          blocks: [],
        },
      ],
    },
    { id: "opening", cells: [merged("long", 3), merged("short", 2)] },
    { id: "covered-1", cells: [] },
    { id: "covered-2", cells: [] },
  ],
};

describe("table fragment opening", () => {
  test("only nonzero numeric heights fix the size of an exact row", () => {
    const row = { id: "row", cells: [], heightRule: "exact" as const };
    expect(exactTableRowHeight(undefined)).toBeUndefined();
    expect(exactTableRowHeight(row)).toBeUndefined();
    for (const height of [0, -0, Number.NaN]) {
      expect(exactTableRowHeight({ ...row, height })).toBeUndefined();
    }
    for (const height of [-1, 0.5, 12]) {
      expect(exactTableRowHeight({ ...row, height })).toBe(height);
      expect(
        exactTableRowHeight({ ...row, height, heightRule: "atLeast" }),
      ).toBeUndefined();
    }
  });

  test("an exact row opening a fragment gives up the band above only while it keeps a height", () => {
    // Beside a cell merged into a taller row, so the band the opening shows
    // stays tall whatever the exact row keeps.
    const withExact = (height: number): TableBlock => ({
      ...table,
      rows: [
        table.rows[0] ?? panic("table: no row above"),
        {
          id: "exact",
          heightRule: "exact",
          height,
          cells: [
            { id: "exact-cell", blocks: [] },
            { id: "exact-merged", rowSpan: 2, blocks: lines("long", 6) },
          ],
        },
        { id: "below", cells: [{ id: "below-cell", blocks: [] }] },
      ],
    });
    withFakeTextMeasure(
      () => {
        for (const height of [TOP_BAND - 1, TOP_BAND, TOP_BAND + 10]) {
          const block = withExact(height);
          const measure = measureBlocks(
            resolveEffectiveParagraphSpacingTree([block]),
            200,
            NO_FIELD_VALUES,
          ).at(0);
          if (measure?.kind !== "table") {
            throw new Error("Expected a table measure");
          }
          const placed = (measure.rows[1] ?? panic("table: no exact row"))
            .height;
          const opened = tableFragmentOpening({
            block,
            measure: openedTableMeasure({ block, measure, opening: undefined }),
            grid: buildTableCellGrid(block.rows, 2),
            rowIndex: 1,
            cells: [0, 1].map((column) => ({
              rowIndex: 1,
              column,
              rowAbove: { kind: "opensFragment" },
            })),
            exactBand: "drops",
          }).find(({ rowIndex }) => rowIndex === 1)?.height;
          expect(opened ?? placed).toBeCloseTo(
            placed > TOP_BAND ? placed - TOP_BAND : placed,
            6,
          );
        }
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("merged cells starting at the opening row grow the rows they span once", () => {
    withFakeTextMeasure(
      () => {
        const measure = measureBlocks(
          resolveEffectiveParagraphSpacingTree([table]),
          200,
          NO_FIELD_VALUES,
        ).at(0);
        if (measure?.kind !== "table") {
          throw new Error("Expected a table measure");
        }
        const rows = tableFragmentOpening({
          block: table,
          measure: openedTableMeasure({
            block: table,
            measure,
            opening: undefined,
          }),
          grid: buildTableCellGrid(table.rows, 2),
          rowIndex: 1,
          cells: [0, 1].map((column) => ({
            rowIndex: 1,
            column,
            rowAbove: { kind: "opensFragment" },
          })),
          exactBand: "drops",
        });
        const growth = rows.reduce(
          (total, { rowIndex, height }) =>
            total + height - (measure.rows[rowIndex]?.height ?? 0),
          0,
        );
        // The short span grows its last row by the band; the long span then
        // holds its own band in the rows it shares with it.
        expect(growth).toBeCloseTo(TOP_BAND, 6);
      },
      { charWidth: fixedCharWidth(5) },
    );
  });
});
