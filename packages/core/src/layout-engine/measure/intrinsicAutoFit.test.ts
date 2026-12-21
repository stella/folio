import { describe, expect, test } from "bun:test";

import type { ParagraphBlock, TableBlock, TableCell, TableRow } from "../types";
import { withFakeTextMeasure } from "./__tests__/fakeTextMeasure";
import { measureTableBlock } from "./measureBlocks";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";
import { buildTableCellGrid } from "./tableCellGrid";
import {
  expandAutoFitColumns,
  type MeasureCellContentWidthOptions,
} from "./tableNoWrapWidths";

type CellMetrics = {
  minimum: number;
  unwrapped: number;
};

const paragraph = (id: string, text = "text"): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [{ kind: "text", text }],
});

const autoCell = (id: string, options: Partial<TableCell> = {}): TableCell => ({
  id,
  blocks: [paragraph(`${id}-p`)],
  preferredWidth: { type: "auto", value: 0 },
  padding: { top: 0, right: 0, bottom: 0, left: 0 },
  ...options,
});

const row = (
  id: string,
  cells: TableCell[],
  options: Partial<TableRow> = {},
): TableRow => ({
  id,
  cells,
  ...options,
});

const autoTable = (
  rows: TableRow[],
  options: Partial<TableBlock> = {},
): TableBlock => ({
  kind: "table",
  id: "tbl",
  widthType: "auto",
  rows,
  ...options,
});

const measureFromMap =
  (metrics: ReadonlyMap<TableCell, CellMetrics>) =>
  ({ cell, mode }: MeasureCellContentWidthOptions): number => {
    const entry = metrics.get(cell);
    if (entry === undefined) {
      throw new TypeError("Unexpected cell without metrics");
    }
    return mode === "unwrapped" ? entry.unwrapped : entry.minimum;
  };

const widthsFor = (options: Parameters<typeof expandAutoFitColumns>[0]) =>
  expandAutoFitColumns(options).widths;

describe("intrinsic autofit column distribution", () => {
  test("a fractional reduction below the unwrapped width breaks at a space", () => {
    withFakeTextMeasure(() => {
      const block = paragraph("label", "ID 001");
      const line = measureParagraph(block, 400, {
        fieldValues: NO_FIELD_VALUES,
      }).lines.at(0);
      if (!line) throw new TypeError("Expected a text line");
      const limit = line.width - 0.125;
      expect(
        measureParagraph(block, limit, { fieldValues: NO_FIELD_VALUES }).lines,
      ).toHaveLength(1);
      expect(
        measureParagraph(block, limit, {
          fieldValues: NO_FIELD_VALUES,
          widthMode: "intrinsic-cell",
        }).lines,
      ).toHaveLength(2);
    });
  });
  test("distributes room between interval minima and max preferred widths across rows", () => {
    const r0c0 = autoCell("r0c0", {
      padding: { top: 0, right: 5, bottom: 0, left: 5 },
    });
    const r0c1 = autoCell("r0c1", {
      padding: { top: 0, right: 5, bottom: 0, left: 5 },
    });
    const r1c0 = autoCell("r1c0", {
      padding: { top: 0, right: 5, bottom: 0, left: 5 },
    });
    const r1c1 = autoCell("r1c1", {
      padding: { top: 0, right: 5, bottom: 0, left: 5 },
    });

    // Cell insets: 10px padding + 6px horizontal cellSpacing (2*2 + 2) = 16px per cell.
    // Col 0 across rows: min = max(64+16, 14+16) = 80, pref = max(104+16, 284+16) = 300.
    // Col 1 across rows: min = max(24+16, 44+16) = 60, pref = max(484+16, 184+16) = 500.
    const metrics = new Map<TableCell, CellMetrics>([
      [r0c0, { minimum: 64, unwrapped: 104 }],
      [r0c1, { minimum: 24, unwrapped: 484 }],
      [r1c0, { minimum: 14, unwrapped: 284 }],
      [r1c1, { minimum: 44, unwrapped: 184 }],
    ]);
    const table = autoTable(
      [row("r0", [r0c0, r0c1]), row("r1", [r1c0, r1c1])],
      {
        cellSpacing: 2,
      },
    );
    const columnWidths = [150, 150];
    const grid = buildTableCellGrid(table.rows, columnWidths.length);

    // totalMin = 140, totalPreferred = 800, availableWidth = 470 => fraction = 0.5.
    const result = widthsFor({
      table,
      grid,
      columnWidths,
      availableWidth: 470,
      measureContentWidth: measureFromMap(metrics),
    });

    expect(result).toEqual([190, 280]);
  });

  test("preserves grid ratios within identical colSpan partitions and ignores hidden rows", () => {
    const hiddenCell = autoCell("hidden", {
      preferredWidth: { type: "dxa", value: 1440 },
    });
    const r0span = autoCell("r0span", { colSpan: 2 });
    const r0tail = autoCell("r0tail");
    const r1span = autoCell("r1span", { colSpan: 2 });
    const r1tail = autoCell("r1tail");

    const metrics = new Map<TableCell, CellMetrics>([
      [r0span, { minimum: 100, unwrapped: 400 }],
      [r0tail, { minimum: 50, unwrapped: 150 }],
      [r1span, { minimum: 80, unwrapped: 200 }],
      [r1tail, { minimum: 40, unwrapped: 120 }],
    ]);
    const table = autoTable([
      row("hidden-row", [hiddenCell], { hidden: true }),
      row("r0", [r0span, r0tail]),
      row("r1", [r1span, r1tail]),
    ]);
    const columnWidths = [40, 120, 80];
    const grid = buildTableCellGrid(table.rows, columnWidths.length);

    // totalMin = 150, totalPreferred = 550, availableWidth = 350 => fraction = 0.5.
    // Span [0, 2) target = 250 split 40:120 (1:3) => [62.5, 187.5]; col 2 => 100.
    const result = widthsFor({
      table,
      grid,
      columnWidths,
      availableWidth: 350,
      measureContentWidth: measureFromMap(metrics),
    });

    expect(result).toEqual([62.5, 187.5, 100]);
  });

  test("retains a grid that fits and shares the frame when words alone exceed it", () => {
    const c0 = autoCell("c0");
    const c1 = autoCell("c1");
    const table = autoTable([row("r0", [c0, c1])]);
    const columnWidths = [180, 180];
    const grid = buildTableCellGrid(table.rows, columnWidths.length);

    const nonOverflow = widthsFor({
      table,
      grid,
      columnWidths,
      availableWidth: 400,
      measureContentWidth: measureFromMap(
        new Map([
          [c0, { minimum: 50, unwrapped: 150 }],
          [c1, { minimum: 50, unwrapped: 250 }],
        ]),
      ),
    });
    expect(nonOverflow).toEqual([180, 180]);

    const minimaExceed = widthsFor({
      table,
      grid,
      columnWidths: [100, 100],
      availableWidth: 250,
      measureContentWidth: measureFromMap(
        new Map([
          [c0, { minimum: 160, unwrapped: 300 }],
          [c1, { minimum: 140, unwrapped: 300 }],
        ]),
      ),
    });
    expect(minimaExceed.at(0)).toBeCloseTo((250 * 160) / 300);
    expect(minimaExceed.at(1)).toBeCloseTo((250 * 140) / 300);
  });

  test("an imported uniform automatic grid without cell widths is not a fixed partition", () => {
    const cells = ["label", "body"].map((id) => ({
      id,
      blocks: [paragraph(id)],
      padding: { top: 0, right: 0, bottom: 0, left: 0 },
    }));
    const columnWidths = [200, 200];
    const table = autoTable([row("r", cells)], { columnWidths });
    expect(
      expandAutoFitColumns({
        table,
        grid: buildTableCellGrid(table.rows, columnWidths.length),
        columnWidths,
        availableWidth: 400,
        measureContentWidth: ({ cell, mode }) => {
          if (mode === "minimum-content") return 40;
          return cell.id === "label" ? 120 : 600;
        },
      }),
    ).toEqual({ mode: "intrinsic", widths: [80, 320] });
    expect(columnWidths).toEqual([200, 200]);
  });

  test("continuations preserve a full column partition for automatic widths", () => {
    const columnWidths = [200, 200];
    const table = autoTable(
      [
        row("first", [autoCell("a", { rowSpan: 2 }), autoCell("b")]),
        row("second", [autoCell("c")]),
      ],
      { columnWidths },
    );
    const options = {
      table,
      grid: buildTableCellGrid(table.rows, columnWidths.length),
      columnWidths,
      availableWidth: 400,
      measureContentWidth: ({ cell }: MeasureCellContentWidthOptions) =>
        cell.id === "c" ? 140 : 100,
    };
    expect(widthsFor(options)).toEqual([100, 140]);
    expect(
      widthsFor({
        ...options,
        table: { ...table, widthType: "pct", width: 5000 },
      }),
    ).toEqual(columnWidths);
  });

  test("percentage widths scale minima when every preferred cell width falls short", () => {
    const cells = [
      autoCell("first", { preferredWidth: { type: "dxa", value: 30 } }),
      autoCell("last", { preferredWidth: { type: "dxa", value: 120 } }),
    ];
    const columnWidths = [80, 320];
    const table = autoTable([row("body", cells)], {
      widthType: "pct",
      width: 5000,
    });
    const options = {
      table,
      grid: buildTableCellGrid(table.rows, columnWidths.length),
      columnWidths,
      availableWidth: 400,
      measureContentWidth: ({ cell }: MeasureCellContentWidthOptions) =>
        cell.id === "first" ? 30 : 50,
    };
    expect(widthsFor(options)).toEqual([150, 250]);
    expect(
      widthsFor({
        ...options,
        table: { ...table, layout: "fixed" },
      }),
    ).toEqual(columnWidths);
  });

  test("automatic widths can grow to every stated width within the available frame", () => {
    const cells = [
      autoCell("first", { preferredWidth: { type: "dxa", value: 1500 } }),
      autoCell("last", { preferredWidth: { type: "dxa", value: 3000 } }),
    ];
    const columnWidths = [50, 100];
    const table = autoTable([row("body", cells)]);
    const options = {
      table,
      grid: buildTableCellGrid(table.rows, columnWidths.length),
      columnWidths,
      availableWidth: 400,
      measureContentWidth: () => 30,
    };
    expect(widthsFor(options)).toEqual([100, 200]);
    expect(widthsFor({ ...options, availableWidth: 240 })).toEqual(
      columnWidths,
    );
  });

  test("wraps overlong words after reserving padding without changing fixed tables", () => {
    withFakeTextMeasure(() => {
      const cells = [30, 10].map((length) =>
        autoCell(String(length), {
          blocks: [paragraph(String(length), "a".repeat(length))],
          preferredWidth: { type: "dxa", value: 900 },
          padding: { top: 0, right: 5, bottom: 0, left: 5 },
        }),
      );
      for (const ordered of [cells, cells.toReversed()]) {
        const table = autoTable([row("r", ordered)], {
          columnWidths: [60, 60],
          indent: 20,
        });
        const measured = measureTableBlock(table, 140, NO_FIELD_VALUES);
        expect(measured.columnWidths).toEqual(
          ordered === cells ? [85, 35] : [35, 85],
        );
        expect(measured.totalWidth).toBe(120);
        const cellsOnPage = measured.rows.at(0)?.cells ?? [];
        expect(cellsOnPage).toHaveLength(2);
        for (const cell of cellsOnPage) {
          const block = cell.blocks.at(0);
          if (block?.kind !== "paragraph") throw new TypeError("Expected text");
          expect(block.lines).toHaveLength(2);
        }
        expect(
          measureTableBlock({ ...table, layout: "fixed" }, 140, NO_FIELD_VALUES)
            .columnWidths,
        ).toEqual([60, 60]);
        expect(table.columnWidths).toEqual([60, 60]);
      }
    });
  });

  test("does not squeeze non-wrapping text or inline artwork into a text budget", () => {
    const graphic: ParagraphBlock = {
      kind: "paragraph",
      id: "artwork",
      runs: [{ kind: "image", src: "seal", width: 140, height: 50 }],
    };
    for (const cell of [
      autoCell("line", { noWrap: true }),
      autoCell("picture", { blocks: [graphic] }),
    ]) {
      const table = autoTable([row("r", [cell])]);
      expect(
        widthsFor({
          table,
          grid: buildTableCellGrid(table.rows, 1),
          columnWidths: [100],
          availableWidth: 100,
          measureContentWidth: () => 140,
        }),
      ).toEqual([140]);
    }
  });

  describe("percentage table with an implicit column distribution", () => {
    const label: TableCell = {
      id: "label",
      blocks: [paragraph("label-p")],
      padding: { top: 0, right: 0, bottom: 0, left: 0 },
    };
    const fit = (
      columnWidths: number[],
      options: Partial<TableBlock>,
      body = autoCell("body"),
    ) => {
      const table = autoTable([row("r", [label, body])], {
        widthType: "pct",
        width: 5000,
        ...options,
      });
      return expandAutoFitColumns({
        table,
        grid: buildTableCellGrid(table.rows, columnWidths.length),
        columnWidths,
        availableWidth: 400,
        measureContentWidth: measureFromMap(
          new Map([
            [label, { minimum: 40, unwrapped: 120 }],
            [body, { minimum: 40, unwrapped: 600 }],
          ]),
        ),
      });
    };

    test("allocates a full-width grid by content for missing and auto cell widths", () => {
      expect(fit([200, 200], {})).toEqual({
        mode: "intrinsic",
        widths: [80, 320],
      });
    });

    test("preserves authored column preferences and partial widths", () => {
      const equal = [200, 200];
      const pinned = autoCell("body", {
        preferredWidth: { type: "dxa", value: 3000 },
      });
      expect(fit(equal, {}, pinned).widths).toEqual(equal);
      expect(
        fit(equal, {}, { ...label, id: "body", noWrap: true }).widths,
      ).toEqual(equal);
      expect(fit(equal, { layout: "fixed" }).widths).toEqual(equal);
      expect(fit(equal, { width: 2500 }).widths).toEqual(equal);
      expect(fit([120, 280], {}).widths).toEqual([120, 280]);
      expect(fit([150, 150], {}).widths).toEqual([150, 150]);
    });
  });

  test("preserves an auto grid already within a pixel of the available width", () => {
    const table = autoTable([row("r", [autoCell("a"), autoCell("b")])]);
    const columnWidths = [120, 279.5];
    expect(
      widthsFor({
        table,
        grid: buildTableCellGrid(table.rows, columnWidths.length),
        columnWidths,
        availableWidth: 400,
        measureContentWidth: ({ mode }) => (mode === "unwrapped" ? 350 : 30),
      }),
    ).toEqual(columnWidths);
  });

  for (const widthType of [undefined, "dxa", "pct", "nil"] as const) {
    test(`keeps grid sizing for ${widthType ?? "implicit"} widths`, () => {
      const c0 = autoCell("c0");
      const c1 = autoCell("c1");
      const table: TableBlock = {
        kind: "table",
        id: "tbl",
        rows: [row("r0", [c0, c1])],
        ...(widthType === undefined ? {} : { widthType }),
      };
      const columnWidths = [150, 150];
      const grid = buildTableCellGrid(table.rows, columnWidths.length);

      const result = widthsFor({
        table,
        grid,
        columnWidths,
        availableWidth: 400,
        measureContentWidth: measureFromMap(
          new Map([
            [c0, { minimum: 50, unwrapped: 200 }],
            [c1, { minimum: 50, unwrapped: 500 }],
          ]),
        ),
      });

      expect(result).toEqual([150, 150]);
    });
  }

  test("falls back on zero grid, gaps, mismatched partitions, mixed cell widths, and nested tables", () => {
    const emptyTable = autoTable([row("r0", [autoCell("c0")])]);
    expect(
      widthsFor({
        table: emptyTable,
        grid: buildTableCellGrid(emptyTable.rows, 0),
        columnWidths: [],
        availableWidth: 400,
        measureContentWidth: () => 200,
      }),
    ).toEqual([]);

    const gappedC0 = autoCell("g0");
    const gappedTable = autoTable([row("r0", [gappedC0], { gridBefore: 1 })]);
    expect(
      widthsFor({
        table: gappedTable,
        grid: buildTableCellGrid(gappedTable.rows, 2),
        columnWidths: [150, 150],
        availableWidth: 400,
        measureContentWidth: measureFromMap(
          new Map([[gappedC0, { minimum: 50, unwrapped: 600 }]]),
        ),
      }),
    ).toEqual([150, 150]);

    const m0 = autoCell("m0", { colSpan: 2 });
    const m1 = autoCell("m1");
    const m2 = autoCell("m2");
    const m3 = autoCell("m3", { colSpan: 2 });
    const mismatchedTable = autoTable([
      row("r0", [m0, m1]),
      row("r1", [m2, m3]),
    ]);
    expect(
      widthsFor({
        table: mismatchedTable,
        grid: buildTableCellGrid(mismatchedTable.rows, 3),
        columnWidths: [100, 100, 100],
        availableWidth: 400,
        measureContentWidth: measureFromMap(
          new Map([
            [m0, { minimum: 50, unwrapped: 300 }],
            [m1, { minimum: 50, unwrapped: 300 }],
            [m2, { minimum: 50, unwrapped: 300 }],
            [m3, { minimum: 50, unwrapped: 300 }],
          ]),
        ),
      }),
    ).toEqual([100, 100, 100]);

    const autoC = autoCell("auto-c");
    const fixedC = autoCell("fixed-c", {
      preferredWidth: { type: "dxa", value: 1440 },
    });
    const mixedTable = autoTable([row("r0", [autoC, fixedC])]);
    expect(
      widthsFor({
        table: mixedTable,
        grid: buildTableCellGrid(mixedTable.rows, 2),
        columnWidths: [150, 150],
        availableWidth: 400,
        measureContentWidth: measureFromMap(
          new Map([
            [autoC, { minimum: 50, unwrapped: 200 }],
            [fixedC, { minimum: 50, unwrapped: 500 }],
          ]),
        ),
      }),
    ).toEqual([150, 150]);

    const nestedBlock = autoTable([row("inner", [autoCell("in")])], {
      id: "nested-tbl",
    });
    const nestedC0 = autoCell("nested-c0", {
      blocks: [paragraph("p0"), nestedBlock],
    });
    const nestedC1 = autoCell("nested-c1");
    const nestedTable = autoTable([row("r0", [nestedC0, nestedC1])]);
    expect(
      widthsFor({
        table: nestedTable,
        grid: buildTableCellGrid(nestedTable.rows, 2),
        columnWidths: [150, 150],
        availableWidth: 400,
        measureContentWidth: measureFromMap(
          new Map([
            [nestedC0, { minimum: 50, unwrapped: 200 }],
            [nestedC1, { minimum: 50, unwrapped: 500 }],
          ]),
        ),
      }),
    ).toEqual([150, 150]);
  });
});
