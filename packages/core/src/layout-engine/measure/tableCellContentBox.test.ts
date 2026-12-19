import { describe, expect, test } from "bun:test";

import { resolveEffectiveParagraphSpacingTree } from "../paragraphSpacing";
import type { ParagraphBlock, TableBlock, TableCell } from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import { measureBlocks } from "./measureBlocks";
import { NO_FIELD_VALUES } from "./measureParagraph";
import { tableCellContentBox } from "./tableCellContentBox";
import { buildTableCellGrid, getTableCellBorderInsets } from "./tableCellGrid";

const BORDER = { width: 4, color: "#000000", style: "solid" } as const;

const textParagraph = (id: string, text: string): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [{ kind: "text", text }],
});

describe("tableCellContentBox", () => {
  test("ends a bordered bottom-aligned exact cell's last line at the inner bottom", () => {
    withFakeTextMeasure(
      () => {
        const cell: TableCell = {
          id: "cell",
          verticalAlign: "bottom",
          padding: { top: 2, right: 4, bottom: 3, left: 4 },
          borders: { top: BORDER, bottom: BORDER, left: BORDER, right: BORDER },
          blocks: [
            textParagraph("first", "First"),
            textParagraph("last", "Last"),
          ],
        };
        const table: TableBlock = {
          kind: "table",
          id: "table",
          columnWidths: [200],
          rows: [
            { id: "row", height: 120, heightRule: "exact", cells: [cell] },
          ],
        };
        const measure = measureBlocks(
          resolveEffectiveParagraphSpacingTree([table]),
          624,
          NO_FIELD_VALUES,
        ).at(0);
        if (measure?.kind !== "table") {
          throw new Error("Expected a table measure");
        }
        const rowHeight = measure.rows[0]?.height ?? NaN;
        const cellMeasure = measure.rows[0]?.cells[0];
        if (!cellMeasure) {
          throw new Error("Expected a measured cell");
        }
        const insets = getTableCellBorderInsets({
          grid: buildTableCellGrid(table.rows, 1),
          cell,
          rowAbove: { kind: "opensFragment" },
          bordersSeparated: false,
        });
        const box = tableCellContentBox({
          cell,
          measuredHeight: cellMeasure.height,
          boxHeight: rowHeight,
          insets,
        });
        const linesHeight = cellMeasure.blocks.reduce(
          (total, block) =>
            total + (block.kind === "paragraph" ? block.totalHeight : 0),
          0,
        );

        expect(insets).toEqual({ top: 4, bottom: 4 });
        expect(box.innerTop).toBe(4 + 2);
        expect(box.innerBottom).toBeCloseTo(rowHeight - 4 - 3, 6);
        expect(box.contentTop + linesHeight).toBeCloseTo(box.innerBottom, 6);
      },
      { charWidth: fixedCharWidth(5) },
    );
  });

  test("starts content at the inner top when the borders leave no spare height", () => {
    const box = tableCellContentBox({
      cell: {
        id: "cell",
        verticalAlign: "center",
        padding: { top: 1, right: 0, bottom: 1, left: 0 },
        blocks: [],
      },
      measuredHeight: 20,
      boxHeight: 24,
      insets: { top: 4, bottom: 4 },
    });

    expect(box).toEqual({
      contentTop: 5,
      innerTop: 5,
      innerBottom: 19,
      clip: { top: 4, bottom: 20 },
    });
  });
});
