import { panic } from "better-result";
/**
 * Table row-break geometry + mid-content row splitting. Break-permitted rows
 * must split between whole text lines when they exceed the current flow region,
 * including rows taller than a full page. Regression for
 * eigenpal/docx-editor#698 (their #570).
 */
import { afterEach, beforeEach, describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import { itemAt } from "../../../../test/itemAt";
import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { pointsToPixels } from "../utils/units";
import { fieldCell, fieldTable } from "./__tests__/tableFieldRows";
import { layoutDocument } from "./index";
import { measureBlocks } from "./measure/measureBlocks";
import { resetCanvasContext } from "./measure/measureContainer";
import { NO_FIELD_VALUES } from "./measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "./paragraphSpacing";
import {
  bandCellBands,
  bandCellBreaks,
  buildTableRowBreakInfo,
  type CellBreaks,
  getRowContinuationSkip,
  type LineBand,
  perCellRowCut,
  snapRowBreak,
  tableGeometrySource,
  tableRowLines,
} from "./tableRowBreak";
import { DEFAULT_TEXTBOX_MARGINS } from "./types";
import type {
  FlowBlock,
  LayoutOptions,
  Measure,
  MeasuredLine,
  ParagraphBlock,
  ParagraphMeasure,
  TableBlock,
  TableFragment,
  TableMeasure,
} from "./types";

const LINE = 20;
const originalDocument = globalThis.document;

beforeEach(() => {
  Object.defineProperty(globalThis, "document", {
    configurable: true,
    value: {
      createElement(tagName: string) {
        if (tagName !== "canvas") {
          return {};
        }
        return {
          getContext() {
            return {
              font: "",
              measureText(text: string) {
                return { width: text.length * 7 };
              },
            };
          },
        };
      },
    },
  });
  resetCanvasContext();
});

afterEach(() => {
  Object.defineProperty(globalThis, "document", {
    configurable: true,
    value: originalDocument,
  });
  resetCanvasContext();
});

function linesWithHeight(n: number, lineHeight: number): MeasuredLine[] {
  return Array.from({ length: n }, () => ({
    fromRun: 0,
    fromChar: 0,
    toRun: 0,
    toChar: 1,
    width: 10,
    ascent: lineHeight - 4,
    descent: 4,
    lineHeight,
  }));
}

function paraMeasureWithLineHeight(
  n: number,
  lineHeight: number,
): ParagraphMeasure {
  return {
    kind: "paragraph",
    lines: linesWithHeight(n, lineHeight),
    totalHeight: n * lineHeight,
  };
}

function paraMeasure(n: number): ParagraphMeasure {
  return paraMeasureWithLineHeight(n, LINE);
}

function markMeasuredLineWithRenderedBreak(
  measure: TableMeasure,
  lineIndex: number,
): void {
  const paragraph = measure.rows.at(0)?.cells.at(0)?.blocks.at(0);
  if (paragraph?.kind !== "paragraph") {
    throw new Error("test table must start with a measured paragraph");
  }
  const line = paragraph.lines.at(lineIndex);
  if (!line) {
    throw new Error("test paragraph must contain the marked line");
  }
  line.renderedPageBreakBefore = true;
}

function markInternalTableParagraphBreak(
  block: TableBlock,
  measure: TableMeasure,
  lineIndex: number,
): void {
  const paragraph = block.rows.at(0)?.cells.at(0)?.blocks.at(0);
  if (paragraph?.kind !== "paragraph") {
    throw new Error("test table must start with a paragraph");
  }
  paragraph.runs = [
    { kind: "text", text: "before" },
    { kind: "renderedPageBreak" },
    { kind: "text", text: "after" },
  ];
  markMeasuredLineWithRenderedBreak(measure, lineIndex);
}

/** A single-cell, single-paragraph table whose one row is `n` lines tall. */
const firstCellPaddingOf = (block: TableBlock) =>
  itemAt(itemAt(block.rows, 0).cells, 0).padding ??
  panic("The table fixture states its first cell's padding.");

function tallTable(n: number): { block: TableBlock; measure: TableMeasure } {
  const height = n * LINE;
  const block: TableBlock = {
    kind: "table",
    id: "t",
    rows: [
      {
        id: "r0",
        cells: [
          {
            id: "c0",
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            blocks: [
              {
                kind: "paragraph",
                id: "p",
                runs: [{ kind: "text", text: "x" }],
              },
            ],
          },
        ],
      },
    ],
    columnWidths: [220],
  };
  const measure: TableMeasure = {
    kind: "table",
    rows: [
      { cells: [{ blocks: [paraMeasure(n)], width: 220, height }], height },
    ],
    columnWidths: [220],
    totalWidth: 220,
    totalHeight: height,
  };
  return { block, measure };
}

function markFirstTableParagraphWithRenderedBreak(block: TableBlock): void {
  const firstBlock = block.rows.at(0)?.cells.at(0)?.blocks.at(0);
  if (firstBlock?.kind !== "paragraph") {
    throw new Error("test table must start with a paragraph");
  }
  firstBlock.attrs = { renderedPageBreakBefore: true };
}

function tableWithVerticalMergeAndTallBody(): {
  block: TableBlock;
  measure: TableMeasure;
} {
  const shortCellBlock = (id: string) => ({
    kind: "paragraph" as const,
    id,
    runs: [{ kind: "text" as const, text: id }],
  });
  const shortCellMeasure = {
    blocks: [paraMeasure(1)],
    width: 110,
    height: LINE,
  };
  const tallHeight = 15 * LINE;
  return {
    block: {
      kind: "table",
      id: "t-merged",
      rows: [
        {
          id: "r-merge-origin",
          cells: [
            {
              id: "c-merge",
              rowSpan: 2,
              blocks: [shortCellBlock("p-merge")],
            },
            { id: "c-origin", blocks: [shortCellBlock("p-origin")] },
          ],
        },
        {
          id: "r-merge-continuation",
          cells: [
            {
              id: "c-continuation",
              blocks: [shortCellBlock("p-continuation")],
            },
          ],
        },
        {
          id: "r-tall",
          cells: [
            {
              id: "c-tall",
              colSpan: 2,
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [shortCellBlock("p-tall")],
            },
          ],
        },
      ],
      columnWidths: [110, 110],
    },
    measure: {
      kind: "table",
      rows: [
        { cells: [shortCellMeasure, shortCellMeasure], height: LINE },
        { cells: [shortCellMeasure], height: LINE },
        {
          cells: [
            { blocks: [paraMeasure(15)], width: 220, height: tallHeight },
          ],
          height: tallHeight,
        },
      ],
      columnWidths: [110, 110],
      totalWidth: 220,
      totalHeight: 2 * LINE + tallHeight,
    },
  };
}

function tableWithHeaderAndTallBody(bodyLines: number): {
  block: TableBlock;
  measure: TableMeasure;
} {
  const headerHeight = LINE;
  const bodyHeight = bodyLines * LINE;
  const block: TableBlock = {
    kind: "table",
    id: "t",
    rows: [
      {
        id: "r-header",
        isHeader: true,
        cells: [
          {
            id: "c-header",
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            blocks: [
              {
                kind: "paragraph",
                id: "p-header",
                runs: [{ kind: "text", text: "header" }],
              },
            ],
          },
        ],
      },
      {
        id: "r-body",
        cells: [
          {
            id: "c-body",
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            blocks: [
              {
                kind: "paragraph",
                id: "p-body",
                runs: [{ kind: "text", text: "body" }],
              },
            ],
          },
        ],
      },
    ],
    columnWidths: [220],
  };
  const measure: TableMeasure = {
    kind: "table",
    rows: [
      {
        cells: [
          {
            blocks: [paraMeasure(1)],
            width: 220,
            height: headerHeight,
          },
        ],
        height: headerHeight,
      },
      {
        cells: [
          {
            blocks: [paraMeasure(bodyLines)],
            width: 220,
            height: bodyHeight,
          },
        ],
        height: bodyHeight,
      },
    ],
    columnWidths: [220],
    totalWidth: 220,
    totalHeight: headerHeight + bodyHeight,
  };
  return { block, measure };
}

function tableWithHeaderTallBodyAndShortRow(bodyLines: number): {
  block: TableBlock;
  measure: TableMeasure;
} {
  const { block, measure } = tableWithHeaderAndTallBody(bodyLines);
  block.rows.push({
    id: "r-next",
    cells: [
      {
        id: "c-next",
        padding: { top: 0, right: 0, bottom: 0, left: 0 },
        blocks: [
          {
            kind: "paragraph",
            id: "p-next",
            runs: [{ kind: "text", text: "next" }],
          },
        ],
      },
    ],
  });
  measure.rows.push({
    cells: [{ blocks: [paraMeasure(1)], width: 220, height: LINE }],
    height: LINE,
  });
  measure.totalHeight += LINE;
  return { block, measure };
}

describe("buildTableRowBreakInfo / snapRowBreak", () => {
  test("collects line-bottom offsets per row plus the row boundary", () => {
    const { block, measure } = tallTable(3);
    const info = buildTableRowBreakInfo(block, measure);
    expect(info.rowTops).toEqual([0, 3 * LINE]);
    expect(info.breakOffsets[0]).toEqual([LINE, 2 * LINE, 3 * LINE]);
  });

  test("records a rendered break at the marked line top", () => {
    const { block, measure } = tallTable(3);
    markMeasuredLineWithRenderedBreak(measure, 1);

    const info = buildTableRowBreakInfo(block, measure);

    expect(info.renderedBreakHints[0]).toEqual([
      { offset: LINE, lineAdvance: LINE },
    ]);
  });

  test("shifts rendered break hints with vertical cell alignment", () => {
    const { block, measure } = tallTable(2);
    block.rows[0]!.cells[0]!.verticalAlign = "bottom";
    measure.rows[0]!.height = 4 * LINE;
    measure.totalHeight = 4 * LINE;
    markMeasuredLineWithRenderedBreak(measure, 1);

    const info = buildTableRowBreakInfo(block, measure);

    expect(info.renderedBreakHints[0]).toEqual([
      { offset: 3 * LINE, lineAdvance: LINE },
    ]);
  });

  test("retains a one-cell rendered break that is safe for its sibling", () => {
    const { block, measure } = tallTable(3);
    markMeasuredLineWithRenderedBreak(measure, 1);
    block.rows[0]!.cells.push({
      id: "c1",
      padding: { top: 0, right: 0, bottom: 0, left: 0 },
      blocks: [
        {
          kind: "paragraph",
          id: "p1",
          runs: [{ kind: "text", text: "sibling" }],
        },
      ],
    });
    block.columnWidths = [110, 110];
    measure.rows[0]!.cells.push({
      blocks: [paraMeasure(3)],
      width: 110,
      height: 3 * LINE,
    });
    measure.rows[0]!.cells[0]!.width = 110;
    measure.columnWidths = [110, 110];

    const info = buildTableRowBreakInfo(block, measure);

    expect(info.renderedBreakHints[0]).toEqual([
      { offset: LINE, lineAdvance: LINE },
    ]);
  });

  test("rejects a rendered break that intersects a sibling glyph range", () => {
    const { block, measure } = tallTable(3);
    markMeasuredLineWithRenderedBreak(measure, 1);
    block.rows[0]!.cells.push({
      id: "c1",
      padding: { top: 0, right: 0, bottom: 0, left: 0 },
      blocks: [
        {
          kind: "paragraph",
          id: "p1",
          runs: [{ kind: "text", text: "sibling" }],
        },
      ],
    });
    block.columnWidths = [110, 110];
    measure.rows[0]!.cells.push({
      blocks: [paraMeasureWithLineHeight(2, 30)],
      width: 110,
      height: 3 * LINE,
    });
    measure.rows[0]!.cells[0]!.width = 110;
    measure.columnWidths = [110, 110];

    const info = buildTableRowBreakInfo(block, measure);

    expect(info.renderedBreakHints[0]).toEqual([]);
  });

  test("seats break offsets on painted line boundaries despite paragraph space-before", () => {
    // The painter stacks the cell paragraph by its full height (before + lines +
    // after = 8 + 80 + 8 = 96) but paints lines from the cell top with no
    // leading space-before, so painted line bottoms are 20/40/60/80. The break
    // offsets must match those, not the +8-shifted 28/48/68/88 — otherwise an
    // oversized-row split lands mid-line and a glyph row straddles the page
    // boundary. Regression for the table-cell space-before drift.
    const block: TableBlock = {
      kind: "table",
      id: "t",
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "p0",
                  attrs: { spacing: { before: 8, after: 8 } },
                  runs: [{ kind: "text", text: "x" }],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [220],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [
                {
                  kind: "paragraph",
                  lines: linesWithHeight(4, LINE),
                  totalHeight: 8 + 4 * LINE + 8,
                },
              ],
              width: 220,
              height: 8 + 4 * LINE + 8,
            },
          ],
          height: 8 + 4 * LINE + 8,
        },
      ],
      columnWidths: [220],
      totalWidth: 220,
      totalHeight: 8 + 4 * LINE + 8,
    };

    const info = buildTableRowBreakInfo(block, measure);

    expect(info.breakOffsets[0]).toEqual([28, 48, 68, 88, 96]);
  });

  test("treats height-based cell blocks as atomic break offsets", () => {
    const block: TableBlock = {
      kind: "table",
      id: "t",
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              padding: { top: 5, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "image",
                  id: "img",
                  src: "image.png",
                  width: 20,
                  height: 30,
                },
                {
                  kind: "textBox",
                  id: "tb",
                  width: 80,
                  height: 50,
                  content: [],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [100],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [
                { kind: "image", width: 20, height: 30 },
                {
                  kind: "textBox",
                  width: 80,
                  height: 50,
                  cornerRadius: 0,
                  contentInsets: DEFAULT_TEXTBOX_MARGINS,
                  innerMeasures: [],
                },
              ],
              width: 100,
              height: 100,
            },
          ],
          height: 100,
        },
      ],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 100,
    };

    const info = buildTableRowBreakInfo(block, measure);

    expect(info.breakOffsets[0]).toEqual([35, 85, 100]);
  });

  test("shares TableNormal's zero top margin with measurement and paint", () => {
    const block: TableBlock = {
      kind: "table",
      id: "t",
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              blocks: [
                {
                  kind: "paragraph",
                  id: "p0",
                  runs: [{ kind: "text", text: "a" }],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [100],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [paraMeasure(2)],
              width: 100,
              height: 42,
            },
          ],
          height: 42,
        },
      ],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: 42,
    };

    const info = buildTableRowBreakInfo(block, measure);

    expect(info.breakOffsets[0]).toEqual([20, 40, 42]);
  });

  test("keeps only row break offsets that are safe for every cell", () => {
    const block: TableBlock = {
      kind: "table",
      id: "t",
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "p0",
                  runs: [{ kind: "text", text: "a" }],
                },
              ],
            },
            {
              id: "c1",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "p1",
                  runs: [{ kind: "text", text: "b" }],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [100, 100],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [paraMeasureWithLineHeight(3, 20)],
              width: 100,
              height: 60,
            },
            {
              blocks: [paraMeasureWithLineHeight(4, 15)],
              width: 100,
              height: 60,
            },
          ],
          height: 60,
        },
      ],
      columnWidths: [100, 100],
      totalWidth: 200,
      totalHeight: 60,
    };

    const info = buildTableRowBreakInfo(block, measure);

    expect(info.breakOffsets[0]).toEqual([60]);
  });

  test("uses floating-aware paragraph measures for row split offsets", () => {
    const block: TableBlock = {
      kind: "table",
      id: "t",
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "p0",
                  runs: [
                    {
                      kind: "image",
                      src: "float.png",
                      width: 168,
                      height: 80,
                      wrapType: "square",
                      cssFloat: "left",
                      displayMode: "float",
                    },
                    {
                      kind: "text",
                      text: "body text",
                    },
                  ],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [200],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [paraMeasure(6)],
              width: 200,
              height: 120,
            },
          ],
          height: 120,
        },
      ],
      columnWidths: [200],
      totalWidth: 200,
      totalHeight: 120,
    };

    const info = buildTableRowBreakInfo(block, measure);
    const firstSlice = snapRowBreak(info, 0, 0, 60);
    const floatedLineSlice = snapRowBreak(info, 0, 0, 110);

    expect(info.breakOffsets[0]).not.toContain(LINE);
    expect(firstSlice).toBe(0);
    expect(floatedLineSlice).toBeGreaterThanOrEqual(80);
    expect(floatedLineSlice).toBeLessThan(120);
  });

  test("keeps floating row split offsets aligned after nested cell blocks", () => {
    const nestedHeight = 40;
    const floatHeight = 50;
    const rowHeight = 160;
    const block: TableBlock = {
      kind: "table",
      id: "t",
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "table",
                  id: "nested",
                  rows: [],
                  columnWidths: [100],
                },
                {
                  kind: "paragraph",
                  id: "p0",
                  runs: [
                    {
                      kind: "image",
                      src: "float.png",
                      width: 65,
                      height: floatHeight,
                      wrapType: "square",
                      cssFloat: "left",
                      displayMode: "float",
                    },
                    {
                      kind: "text",
                      text: "nested content should measure the later paragraph against the float at its rendered y",
                    },
                  ],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [100],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [
                {
                  kind: "table",
                  rows: [],
                  columnWidths: [100],
                  totalWidth: 100,
                  totalHeight: nestedHeight,
                },
                paraMeasure(4),
              ],
              width: 100,
              height: rowHeight,
            },
          ],
          height: rowHeight,
        },
      ],
      columnWidths: [100],
      totalWidth: 100,
      totalHeight: rowHeight,
    };

    const info = buildTableRowBreakInfo(block, measure);
    const firstParagraphOffset = info.breakOffsets[0]?.find(
      (offset) => offset > nestedHeight && offset < rowHeight,
    );

    expect(firstParagraphOffset).toBeGreaterThanOrEqual(
      nestedHeight + floatHeight,
    );
  });

  test("shifts unsafe ranges for vertically aligned cells", () => {
    const block: TableBlock = {
      kind: "table",
      id: "t",
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "p0",
                  runs: [{ kind: "text", text: "a" }],
                },
              ],
            },
            {
              id: "c1",
              verticalAlign: "bottom",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "p1",
                  runs: [{ kind: "text", text: "b" }],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [100, 100],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [paraMeasureWithLineHeight(10, 10)],
              width: 100,
              height: 100,
            },
            {
              blocks: [paraMeasureWithLineHeight(1, 20)],
              width: 100,
              height: 20,
            },
          ],
          height: 100,
        },
      ],
      columnWidths: [100, 100],
      totalWidth: 200,
      totalHeight: 100,
    };

    const info = buildTableRowBreakInfo(block, measure);

    expect(info.breakOffsets[0]).toEqual([10, 20, 30, 40, 50, 60, 70, 80, 100]);
  });

  test("uses floating-aware paragraph lines for safe split offsets", () => {
    const block: TableBlock = {
      kind: "table",
      id: "t",
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "p0",
                  runs: [
                    {
                      kind: "image",
                      src: "float.png",
                      width: 70,
                      height: 80,
                      wrapType: "square",
                      cssFloat: "left",
                    },
                    {
                      kind: "text",
                      text: "floating images should reduce the line width while they overlap text",
                    },
                  ],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [114],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [
                {
                  kind: "paragraph",
                  lines: linesWithHeight(1, 120),
                  totalHeight: 120,
                },
              ],
              width: 114,
              height: 120,
            },
          ],
          height: 120,
        },
      ],
      columnWidths: [114],
      totalWidth: 114,
      totalHeight: 120,
    };

    const info = buildTableRowBreakInfo(block, measure);

    expect(info.breakOffsets[0]?.at(-1)).toBe(120);
    expect(
      info.breakOffsets[0]?.some((offset) => offset > 0 && offset < 120),
    ).toBe(true);
  });

  test("snaps to the deepest whole line that fits", () => {
    const { block, measure } = tallTable(3);
    const info = buildTableRowBreakInfo(block, measure);
    // limit 45 → lines at 20 and 40 fit, 60 doesn't → 40.
    expect(snapRowBreak(info, 0, 0, 45)).toBe(40);
    // From offset 40, 25 more px → next line bottom 60 fits → 20.
    expect(snapRowBreak(info, 0, 40, 25)).toBe(20);
    // Not even the first line fits.
    expect(snapRowBreak(info, 0, 0, 15)).toBe(0);
  });

  test("marks leading spacing before an empty continuation paragraph as suppressible", () => {
    const block: TableBlock = {
      kind: "table",
      id: "t",
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "first",
                  runs: [{ kind: "text", text: "first" }],
                },
                {
                  kind: "paragraph",
                  id: "second",
                  attrs: {
                    spacing: { before: 16, after: 8 },
                    styleId: "CellText",
                  },
                  runs: [],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [220],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [paraMeasure(6), paraMeasure(1)],
              width: 220,
              height: 164,
            },
          ],
          height: 164,
        },
      ],
      columnWidths: [220],
      totalWidth: 220,
      totalHeight: 164,
    };

    const info = buildTableRowBreakInfo(block, measure);

    expect(snapRowBreak(info, 0, 0, 120)).toBe(120);
    expect(getRowContinuationSkip(info, 0, 120)).toBe(16);
  });

  test("does not suppress a shared row band while another cell starts content", () => {
    const block: TableBlock = {
      kind: "table",
      id: "t",
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "left-first",
                  runs: [{ kind: "text", text: "first" }],
                },
                {
                  kind: "paragraph",
                  id: "left-second",
                  attrs: { spacing: { before: 16 }, styleId: "CellText" },
                  runs: [],
                },
              ],
            },
            {
              id: "c1",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "right-first",
                  runs: [{ kind: "text", text: "first" }],
                },
                {
                  kind: "paragraph",
                  id: "right-second",
                  runs: [{ kind: "text", text: "second" }],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [110, 110],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [paraMeasure(6), paraMeasure(1)],
              width: 110,
              height: 156,
            },
            {
              blocks: [paraMeasure(6), paraMeasure(1)],
              width: 110,
              height: 140,
            },
          ],
          height: 156,
        },
      ],
      columnWidths: [110, 110],
      totalWidth: 220,
      totalHeight: 156,
    };

    const info = buildTableRowBreakInfo(block, measure);

    expect(getRowContinuationSkip(info, 0, 120)).toBe(0);
  });
});

const OPTIONS: LayoutOptions = {
  // content height = 200 - 40 - 40 = 120 px (6 lines).
  pageSize: { w: 300, h: 200 },
  margins: { top: 40, right: 40, bottom: 40, left: 40 },
  pageGap: 20,
};

function tableFragments(
  block: TableBlock,
  measure: TableMeasure,
): TableFragment[] {
  const layout = layoutDocument(
    [block as FlowBlock],
    [measure as Measure],
    OPTIONS,
  );
  return layout.pages
    .flatMap((page) => page.fragments)
    .filter((f): f is TableFragment => f.kind === "table");
}

describe("left-aligned table placement", () => {
  test("aligns an unindented table edge with the content edge", () => {
    const { block, measure } = tallTable(1);
    delete block.rows[0]!.cells[0]!.padding;

    const fragment = tableFragments(block, measure).at(0);

    expect(fragment?.x).toBe(OPTIONS.margins.left);
  });

  test("applies an authored w:tblInd to the table edge", () => {
    const { block, measure } = tallTable(1);
    block.indent = 10;
    firstCellPaddingOf(block).left = 7;

    const fragment = tableFragments(block, measure).at(0);

    expect(fragment?.x).toBe(OPTIONS.margins.left + 10);
  });

  test("aligns an authored zero-indent table edge with the content edge", () => {
    const { block, measure } = tallTable(1);
    block.indent = 0;
    delete block.rows[0]!.cells[0]!.padding;

    const fragment = tableFragments(block, measure).at(0);

    expect(fragment?.x).toBe(OPTIONS.margins.left);
  });

  test("allows a negative authored indent to move the table into the margin", () => {
    const { block, measure } = tallTable(1);
    block.indent = -10;
    firstCellPaddingOf(block).left = 7;

    const fragment = tableFragments(block, measure).at(0);

    expect(fragment?.x).toBe(OPTIONS.margins.left - 10);
  });
});

describe("text-edge table placement", () => {
  test("lands the leading cell text on an authored w:tblInd", () => {
    const { block, measure } = tallTable(1);
    block.indent = 10;
    block.indentCompatibility = { type: "legacy" };
    firstCellPaddingOf(block).left = 7;

    const fragment = tableFragments(block, measure).at(0);

    expect((fragment?.x ?? 0) + 7).toBe(OPTIONS.margins.left + 10);
  });

  test("lands the logical leading cell text on an authored w:tblInd in an RTL table", () => {
    const { block, measure } = tallTable(1);
    block.bidi = true;
    block.indent = 10;
    block.indentCompatibility = { type: "legacy" };
    firstCellPaddingOf(block).right = 7;

    const fragment = tableFragments(block, measure).at(0);
    const contentRight = OPTIONS.pageSize.w - OPTIONS.margins.right;

    expect((fragment?.x ?? 0) + measure.totalWidth - 7).toBe(contentRight - 10);
  });
});

describe("RTL table placement", () => {
  test.each([
    { justification: "left" as const, expectedX: 30 },
    { justification: "right" as const, expectedX: 40 },
  ])(
    "mirrors explicit $justification justification before applying indentation",
    ({ justification, expectedX }) => {
      const { block, measure } = tallTable(1);
      block.bidi = true;
      block.indent = 10;
      block.justification = justification;

      expect(tableFragments(block, measure).at(0)?.x).toBe(expectedX);
    },
  );

  test("applies an authored indent from the right leading edge", () => {
    const { block, measure } = tallTable(1);
    block.bidi = true;
    block.indent = 10;
    firstCellPaddingOf(block).right = 7;

    const fragment = tableFragments(block, measure).at(0);
    const contentRight = OPTIONS.pageSize.w - OPTIONS.margins.right;

    expect(fragment?.x).toBe(contentRight - measure.totalWidth - 10);
  });

  test("keeps a negative authored indent distinct from an absent indent", () => {
    const { block, measure } = tallTable(1);
    block.bidi = true;
    block.indent = -10;
    firstCellPaddingOf(block).right = 7;

    const fragment = tableFragments(block, measure).at(0);
    const contentRight = OPTIONS.pageSize.w - OPTIONS.margins.right;

    expect(fragment?.x).toBe(contentRight - measure.totalWidth + 10);
  });

  test("aligns an unindented logical table edge with the content edge", () => {
    const { block, measure } = tallTable(1);
    block.bidi = true;
    delete block.rows[0]!.cells[0]!.padding;

    const fragment = tableFragments(block, measure).at(0);
    const contentRight = OPTIONS.pageSize.w - OPTIONS.margins.right;

    expect((fragment?.x ?? 0) + measure.totalWidth).toBe(contentRight);
  });

  test("aligns an authored zero-indent table edge with the right content edge", () => {
    const { block, measure } = tallTable(1);
    block.bidi = true;
    block.indent = 0;
    delete block.rows[0]!.cells[0]!.padding;

    const fragment = tableFragments(block, measure).at(0);
    const contentRight = OPTIONS.pageSize.w - OPTIONS.margins.right;

    expect((fragment?.x ?? 0) + measure.totalWidth).toBe(contentRight);
  });

  test("uses each row's effective justification when deciding whether tblInd applies", () => {
    const { block, measure } = tallTable(1);
    const secondRow = structuredClone(block.rows[0]!);
    secondRow.id = "r1";
    secondRow.justification = "right";
    block.rows[0]!.justification = "left";
    block.rows.push(secondRow);
    block.indent = 10;
    measure.rows.push(structuredClone(measure.rows[0]!));
    measure.totalHeight *= 2;

    expect(
      tableFragments(block, measure).map(({ fromRow, toRow, x }) => ({
        fromRow,
        toRow,
        x,
      })),
    ).toEqual([
      { fromRow: 0, toRow: 1, x: OPTIONS.margins.left + 10 },
      {
        fromRow: 1,
        toRow: 2,
        x: OPTIONS.pageSize.w - OPTIONS.margins.right - measure.totalWidth,
      },
    ]);
  });
});

describe("floating table placement", () => {
  test.each([
    { offset: 0, lines: 3, page: 1, y: 140 },
    { offset: 1, lines: 3, page: 2, y: 41 },
    { offset: 20, lines: 5, page: 2, y: 60 },
    { offset: 10, lines: 5, page: 2, y: 50, firstTop: 60 },
  ])(
    "keeps a $lines-line text float with offset $offset on page $page",
    ({ offset, lines, page, y, firstTop = OPTIONS.margins.top }) => {
      const { block, measure } = tallTable(lines);
      block.floating = { vertAnchor: "text", tblpY: offset };
      const lead: ParagraphBlock = {
        kind: "paragraph",
        id: "lead",
        runs: [{ kind: "text", text: "x" }],
      };

      const layout = layoutDocument([lead, block], [paraMeasure(5), measure], {
        ...OPTIONS,
        firstPageMargins: { ...OPTIONS.margins, top: firstTop },
      });
      const tables = layout.pages.flatMap(({ number, fragments }) =>
        fragments
          .filter(({ kind }) => kind === "table")
          .map((fragment) => ({
            page: number,
            y: fragment.y,
            height: fragment.height,
          })),
      );
      expect(tables).toEqual([{ page, y, height: lines * LINE }]);
    },
  );

  test("positions a text-anchored table from the active column", () => {
    const { block, measure } = tallTable(1);
    block.floating = { horzAnchor: "text", tblpXSpec: "center" };
    block.columnWidths = [60];
    measure.columnWidths = [60];
    measure.totalWidth = 60;

    const layout = layoutDocument(
      [{ kind: "columnBreak", id: "second-column" }, block],
      [{ kind: "columnBreak" }, measure],
      { ...OPTIONS, columns: { count: 2, gap: 20 } },
    );
    const fragment = layout.pages
      .flatMap((page) => page.fragments)
      .find(
        (candidate): candidate is TableFragment => candidate.kind === "table",
      );

    expect(fragment?.x).toBe(180);
  });

  test("wraps and places a text-anchored table at its alignment instead of its offset", () => {
    const { block: table } = tallTable(1);
    table.columnWidths = [60];
    table.floating = {
      horzAnchor: "text",
      vertAnchor: "text",
      tblpY: 90,
      tblpYSpec: "bottom",
    };
    const lead: ParagraphBlock = {
      kind: "paragraph",
      id: "lead",
      runs: [{ kind: "text", text: "Lead" }],
    };
    const anchor: ParagraphBlock = {
      kind: "paragraph",
      id: "anchor",
      runs: [{ kind: "text", text: "Anchor" }],
    };
    const blocks = [lead, table, anchor];
    const measures = measureBlocks(
      resolveEffectiveParagraphSpacingTree(blocks),
      220,
      NO_FIELD_VALUES,
      OPTIONS.margins.top,
      {
        pageWidth: OPTIONS.pageSize.w,
        pageHeight: OPTIONS.pageSize.h,
        marginLeft: OPTIONS.margins.left,
        marginRight: OPTIONS.margins.right,
        marginBottom: OPTIONS.margins.bottom,
      },
    );
    const measuredAnchor = measures.at(2);
    const layout = layoutDocument(blocks, measures, OPTIONS);
    const fragments = layout.pages.at(0)?.fragments;
    const leadingFragment = fragments?.find(
      ({ blockId }) => blockId === lead.id,
    );
    const tableFragment = fragments?.find(({ kind }) => kind === "table");
    if (!leadingFragment || measuredAnchor?.kind !== "paragraph") {
      throw new Error("Expected the lead and anchor paragraphs");
    }

    expect({
      tableTop: tableFragment?.y,
      anchorIndent: measuredAnchor.lines.at(0)?.leftOffset,
    }).toEqual({
      tableTop: leadingFragment.y + leadingFragment.height,
      anchorIndent: 72,
    });
  });

  test("allows a numeric margin-relative offset to enter the page margin", () => {
    const { block, measure } = tallTable(1);
    block.floating = { horzAnchor: "margin", tblpX: -20 };

    const fragment = tableFragments(block, measure).at(0);

    expect(fragment?.x).toBe(OPTIONS.margins.left - 20);
  });

  test("keeps an aligned margin-relative table inside the body margin", () => {
    const { block, measure } = tallTable(1);
    block.floating = { horzAnchor: "margin", tblpXSpec: "left" };

    const fragment = tableFragments(block, measure).at(0);

    expect(fragment?.x).toBe(OPTIONS.margins.left);
  });

  test("centers an over-wide margin-relative table across the body margins", () => {
    const { block, measure } = tallTable(1);
    block.floating = { horzAnchor: "margin", tblpXSpec: "center" };
    measure.totalWidth = 240;

    const fragment = tableFragments(block, measure).at(0);
    const contentWidth =
      OPTIONS.pageSize.w - OPTIONS.margins.left - OPTIONS.margins.right;

    expect(fragment?.x).toBe(
      OPTIONS.margins.left + (contentWidth - measure.totalWidth) / 2,
    );
  });

  test("pins a table wider than the physical page to its left edge", () => {
    const { block, measure } = tallTable(1);
    block.floating = { horzAnchor: "margin", tblpXSpec: "center" };
    measure.totalWidth = OPTIONS.pageSize.w + 20;

    const fragment = tableFragments(block, measure).at(0);

    expect(fragment?.x).toBe(0);
  });

  test("clamps a numeric margin-relative offset against the physical page", () => {
    const { block, measure } = tallTable(1);
    block.floating = { horzAnchor: "margin", tblpX: -80 };

    const fragment = tableFragments(block, measure).at(0);

    expect(fragment?.x).toBe(0);
  });

  test("clamps a page-anchored table against the page instead of the body margins", () => {
    const { block, measure } = tallTable(1);
    block.floating = { horzAnchor: "page", tblpX: 80 };

    const fragment = tableFragments(block, measure).at(0);

    expect(fragment?.x).toBe(80);
  });

  test.each([
    ["center", 40],
    ["right", 80],
    ["outside", 80],
  ] as const)(
    "resolves page-anchored tblpXSpec=%s against the page frame",
    (spec, expected) => {
      const { block, measure } = tallTable(1);
      block.floating = { horzAnchor: "page", tblpXSpec: spec };

      const fragment = tableFragments(block, measure).at(0);

      expect(fragment?.x).toBe(expected);
    },
  );
});

describe("a row whose cells share no line boundary within a page", () => {
  // 13 and 17 are coprime, so no boundary is shared before 221, past any page.
  const unalignedRow = (linesA: number, linesB: number) => {
    const cell = (id: string) => ({
      id,
      padding: { top: 0, right: 0, bottom: 0, left: 0 },
      blocks: [
        {
          kind: "paragraph" as const,
          id: `${id}-p`,
          runs: [{ kind: "text" as const, text: "x" }],
        },
      ],
    });
    const height = Math.max(linesA * 13, linesB * 17);
    const block: TableBlock = {
      kind: "table",
      id: "t",
      rows: [{ id: "r0", cells: [cell("a"), cell("b")] }],
      columnWidths: [110, 110],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [paraMeasureWithLineHeight(linesA, 13)],
              width: 110,
              height: linesA * 13,
            },
            {
              blocks: [paraMeasureWithLineHeight(linesB, 17)],
              width: 110,
              height: linesB * 17,
            },
          ],
          height,
        },
      ],
      columnWidths: [110, 110],
      totalWidth: 220,
      totalHeight: height,
    };
    return { block, measure };
  };

  test("no fragment outgrows the page and every line shows whole, exactly once", () => {
    const pageHeight = 100;
    const { block, measure } = unalignedRow(40, 30);
    const options: LayoutOptions = {
      ...OPTIONS,
      pageSize: { w: 300, h: pageHeight },
      margins: { top: 0, right: 0, bottom: 0, left: 0 },
    };
    const fragments = layoutDocument([block], [measure], options)
      .pages.flatMap((page) => page.fragments)
      .filter(
        (fragment): fragment is TableFragment => fragment.kind === "table",
      );
    expect(fragments.length).toBeGreaterThan(1);
    const cells = bandCellBreaks(tableGeometrySource(block, measure), 0)[0]!;
    const shownTimes = cells.map(({ lines }) => lines.map(() => 0));
    for (const fragment of fragments) {
      expect(fragment.height).toBeLessThanOrEqual(pageHeight);
      const bandTop = fragment.topClip ?? 0;
      const bandBottom = fragment.bottomClip ?? measure.rows[0]!.height;
      cells.forEach(({ lines }, cellIndex) => {
        const shown = fragment.cellBands?.[0]?.[cellIndex] ?? {
          top: bandTop,
          bottom: bandBottom,
        };
        // The cell's clip stays inside the band that the page really paints.
        expect(shown.top).toBeGreaterThanOrEqual(bandTop);
        expect(shown.bottom).toBeLessThanOrEqual(bandBottom);
        lines.forEach((line, lineIndex) => {
          if (line.top >= shown.top && line.bottom <= shown.bottom)
            shownTimes[cellIndex]![lineIndex]! += 1;
        });
      });
    }
    expect(shownTimes.flat().every((times) => times === 1)).toBe(true);
  });

  test("a single line taller than the page still lets the row finish", () => {
    const { block, measure } = unalignedRow(1, 2);
    const options: LayoutOptions = {
      ...OPTIONS,
      pageSize: { w: 300, h: 10 },
      margins: { top: 0, right: 0, bottom: 0, left: 0 },
    };
    expect(
      layoutDocument([block], [measure], options).pages.length,
    ).toBeGreaterThan(0);
  });
});

/**
 * The fragments of one band hold the whole band, fit the page, follow each
 * other without a gap or overlap, and show every cell line exactly once.
 */
function expectBandShownOnce(
  block: TableBlock,
  measure: TableMeasure,
  fragments: readonly TableFragment[],
): void {
  const fromRow = fragments.at(0)?.fromRow ?? 0;
  const toRow = fragments.at(0)?.toRow ?? 0;
  let bandHeight = 0;
  for (let r = fromRow; r < toRow; r++) {
    bandHeight += measure.rows[r]?.height ?? 0;
  }
  const contentHeight =
    OPTIONS.pageSize.h - OPTIONS.margins.top - OPTIONS.margins.bottom;
  const lines = bandCellBreaks(
    tableGeometrySource(block, measure),
    fromRow,
    toRow,
  ).map((row) => row.map((cell) => cell.lines));
  const shownTimes = lines.map((row) => row.map((cell) => cell.map(() => 0)));
  const cellEnds = lines.map((row) => row.map(() => 0));
  let shownThrough = 0;
  for (const fragment of fragments) {
    expect(fragment.fromRow).toBe(fromRow);
    expect(fragment.toRow).toBe(toRow);
    expect(fragment.height).toBeLessThanOrEqual(contentHeight);
    const top = fragment.topClip ?? 0;
    const bottom = fragment.bottomClip ?? bandHeight;
    // A per-cell cut resumes at the highest line it carried over.
    expect(top).toBeLessThanOrEqual(shownThrough);
    shownThrough = bottom;
    lines.forEach((row, rowOffset) =>
      row.forEach((cell, cellIndex) => {
        const shown = fragment.cellBands?.[rowOffset]?.[cellIndex] ?? {
          top,
          bottom,
        };
        // A cell resumes where its own last band ended.
        if (shown.bottom > shown.top) {
          expect(shown.top).toBe(
            Math.max(top, cellEnds[rowOffset]![cellIndex]!),
          );
        }
        cellEnds[rowOffset]![cellIndex] = shown.bottom;
        cell.forEach((line, lineIndex) => {
          if (line.top >= shown.top && line.bottom <= shown.bottom) {
            shownTimes[rowOffset]![cellIndex]![lineIndex]! += 1;
          }
        });
      }),
    );
  }
  expect(shownThrough).toBe(bandHeight);
  expect(shownTimes.flat(2).every((times) => times === 1)).toBe(true);
}

describe("oversized table row splits across pages (#570)", () => {
  test("consumes empty-paragraph leading spacing when a split row resumes", () => {
    const block: TableBlock = {
      kind: "table",
      id: "t",
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [
                {
                  kind: "paragraph",
                  id: "first",
                  runs: [{ kind: "text", text: "first" }],
                },
                {
                  kind: "paragraph",
                  id: "second",
                  attrs: {
                    spacing: { before: 16, after: 8 },
                    styleId: "CellText",
                  },
                  runs: [],
                },
              ],
            },
          ],
        },
      ],
      columnWidths: [220],
    };
    const measure: TableMeasure = {
      kind: "table",
      rows: [
        {
          cells: [
            {
              blocks: [paraMeasure(6), paraMeasure(1)],
              width: 220,
              height: 164,
            },
          ],
          height: 164,
        },
      ],
      columnWidths: [220],
      totalWidth: 220,
      totalHeight: 164,
    };

    const fragments = tableFragments(block, measure);

    expect(fragments).toHaveLength(2);
    expect(fragments[0]).toMatchObject({ height: 120, bottomClip: 120 });
    expect(fragments[1]).toMatchObject({ height: 28, topClip: 136 });
    expect(fragments[1]?.bottomClip).toBeUndefined();
  });

  test("a row taller than a page breaks at line boundaries with no content lost", () => {
    // 15 lines = 300px row, page content height = 120px (6 lines).
    const { block, measure } = tallTable(15);
    const frags = tableFragments(block, measure);

    expect(frags.length).toBeGreaterThan(1);

    // First slice: starts at the row top (no topClip), cut mid-row (bottomClip).
    const first = frags[0]!;
    expect(first.topClip ?? 0).toBe(0);
    expect(first.bottomClip).toBeGreaterThan(0);
    expect(first.continuesOnNext).toBe(true);

    // A continuation slice resumes inside the row (topClip set).
    expect(frags.some((f) => (f.topClip ?? 0) > 0)).toBe(true);

    // Every cut lands on a whole line (multiple of the line height).
    for (const f of frags) {
      if (f.bottomClip !== undefined) {
        expect(f.bottomClip % LINE).toBe(0);
      }
      if (f.topClip !== undefined) {
        expect(f.topClip % LINE).toBe(0);
      }
    }

    // The last slice closes the row: no bottomClip, no continuation.
    const last = frags.at(-1)!;
    expect(last.bottomClip).toBeUndefined();
    expect(last.continuesOnNext ?? false).toBe(false);

    // No content lost: the slices tile the row exactly (each slice covers
    // [topClip, bottomClip ?? rowHeight)).
    const rowHeight = 15 * LINE;
    let covered = 0;
    for (const f of frags) {
      covered += (f.bottomClip ?? rowHeight) - (f.topClip ?? 0);
    }
    expect(covered).toBe(rowHeight);
  });

  test("does not skip a fresh first page with reduced content height", () => {
    const { block, measure } = tallTable(15);
    const layout = layoutDocument([block as FlowBlock], [measure as Measure], {
      ...OPTIONS,
      // First-page content height is 10px, smaller than one 20px line. The
      // first slice should still land on that fresh page instead of forcing
      // a blank page and retrying forever.
      firstPageMargins: { top: 40, right: 40, bottom: 150, left: 40 },
    });

    expect(layout.pages[0]?.fragments.length).toBeGreaterThan(0);
  });

  test("splits rows that only exceed the current first-page capacity", () => {
    const { block, measure } = tallTable(5);
    const layout = layoutDocument([block as FlowBlock], [measure as Measure], {
      ...OPTIONS,
      // First-page content height = 80px; regular page content height = 120px.
      firstPageMargins: { top: 40, right: 40, bottom: 80, left: 40 },
    });
    const frags = layout.pages
      .flatMap((page) => page.fragments)
      .filter((f): f is TableFragment => f.kind === "table");

    expect(frags.length).toBe(2);
    expect(frags[0]?.height).toBe(80);
    expect(frags[0]?.topClip).toBeUndefined();
    expect(frags[0]?.bottomClip).toBe(80);
    expect(frags[1]?.height).toBe(20);
    expect(frags[1]?.topClip).toBe(80);
    expect(frags[1]?.bottomClip).toBeUndefined();
  });

  test("splits a break-permitted first row when only remaining space is short", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 70);
    const { block, measure } = tallTable(5);
    const layout = layoutDocument(
      [spacer, block],
      [spacerMeasure, measure],
      OPTIONS,
    );
    const frags = layout.pages
      .flatMap((page) => page.fragments)
      .filter((f): f is TableFragment => f.kind === "table");

    expect(frags).toHaveLength(2);
    expect(frags[0]).toMatchObject({ height: 40, bottomClip: 40 });
    expect(frags[0]?.topClip).toBeUndefined();
    expect(frags[1]).toMatchObject({ height: 60, topClip: 40 });
    expect(frags[1]?.bottomClip).toBeUndefined();
  });

  test("ignores a stale rendered row boundary when tracked content changes flow", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 70);
    const { block, measure } = tallTable(5);
    markFirstTableParagraphWithRenderedBreak(block);
    const firstRun = block.rows.at(0)?.cells.at(0)?.blocks.at(0);
    if (
      firstRun?.kind !== "paragraph" ||
      firstRun.runs.at(0)?.kind !== "text"
    ) {
      throw new Error("test table must start with a text run");
    }
    firstRun.runs[0]!.isInsertion = true;

    const layout = layoutDocument(
      [spacer, block as FlowBlock],
      [spacerMeasure as Measure, measure as Measure],
      OPTIONS,
    );
    const frags = layout.pages
      .flatMap((page) => page.fragments)
      .filter(
        (fragment): fragment is TableFragment => fragment.kind === "table",
      );

    expect(frags.at(0)).toMatchObject({
      fromRow: 0,
      toRow: 1,
      height: 40,
      bottomClip: 40,
    });
    expect(frags.at(1)).toMatchObject({
      fromRow: 0,
      toRow: 1,
      height: 60,
      topClip: 40,
    });
  });

  test("moves a non-fitting row to its cached rendered page boundary", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 70);
    const { block, measure } = tallTable(5);
    markFirstTableParagraphWithRenderedBreak(block);

    const layout = layoutDocument(
      [spacer, block],
      [spacerMeasure, measure],
      OPTIONS,
    );
    const frags = layout.pages
      .flatMap((page) => page.fragments)
      .filter(
        (fragment): fragment is TableFragment => fragment.kind === "table",
      );

    expect(frags).toHaveLength(1);
    expect(frags[0]).toMatchObject({
      y: OPTIONS.margins.top,
      height: 5 * LINE,
      fromRow: 0,
      toRow: 1,
    });
    expect(frags[0]?.topClip).toBeUndefined();
    expect(frags[0]?.bottomClip).toBeUndefined();
  });

  test("keeps a stale rendered row boundary advisory when the row fits", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 20);
    const { block, measure } = tallTable(3);
    markFirstTableParagraphWithRenderedBreak(block);

    const layout = layoutDocument(
      [spacer, block],
      [spacerMeasure, measure],
      OPTIONS,
    );
    const fragment = layout.pages
      .flatMap((page) => page.fragments)
      .find(
        (candidate): candidate is TableFragment => candidate.kind === "table",
      );

    expect(layout.pages).toHaveLength(1);
    expect(fragment).toMatchObject({
      y: OPTIONS.margins.top + 20,
      height: 3 * LINE,
    });
  });

  test("snaps a safe internal rendered boundary near the page edge", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 45);
    const { block, measure } = tallTable(5);
    markInternalTableParagraphBreak(block, measure, 2);

    const layout = layoutDocument(
      [spacer, block],
      [spacerMeasure, measure],
      OPTIONS,
    );
    const fragments = layout.pages
      .flatMap((page) => page.fragments)
      .filter(
        (fragment): fragment is TableFragment => fragment.kind === "table",
      );

    expect(
      fragments.map(({ topClip, bottomClip }) => [topClip, bottomClip]),
    ).toEqual([
      [undefined, 2 * LINE],
      [2 * LINE, undefined],
    ]);
    expect(layout.pages[1]?.fragments.at(0)).toMatchObject({ kind: "table" });
  });

  test("keeps an early internal rendered boundary advisory", () => {
    const { block, measure } = tallTable(10);
    markInternalTableParagraphBreak(block, measure, 1);

    const fragments = tableFragments(block, measure);

    expect(fragments.at(0)?.bottomClip).toBe(6 * LINE);
  });

  test("ignores an internal rendered boundary when the row has tracked content", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 45);
    const { block, measure } = tallTable(5);
    markInternalTableParagraphBreak(block, measure, 2);
    const paragraph = block.rows.at(0)?.cells.at(0)?.blocks.at(0);
    const textRun =
      paragraph?.kind === "paragraph" ? paragraph.runs.at(0) : undefined;
    if (textRun?.kind !== "text") {
      throw new Error("test table must start with a text run");
    }
    textRun.isInsertion = true;

    const layout = layoutDocument(
      [spacer, block],
      [spacerMeasure, measure],
      OPTIONS,
    );
    const firstTableFragment = layout.pages[0]?.fragments.find(
      (fragment): fragment is TableFragment => fragment.kind === "table",
    );

    expect(firstTableFragment?.bottomClip).toBe(3 * LINE);
  });

  test("consumes a cached boundary after natural reflow already opens a page", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 70);
    const { block, measure } = tallTable(10);
    markInternalTableParagraphBreak(block, measure, 5);

    const layout = layoutDocument(
      [spacer, block],
      [spacerMeasure, measure],
      OPTIONS,
    );
    const fragments = layout.pages
      .flatMap((page) => page.fragments)
      .filter(
        (fragment): fragment is TableFragment => fragment.kind === "table",
      );

    expect(fragments.map(({ bottomClip }) => bottomClip)).toEqual([
      2 * LINE,
      8 * LINE,
      undefined,
    ]);
  });

  test("applies ordered internal rendered boundaries without gaps or overlaps", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 20);
    const { block, measure } = tallTable(16);
    markInternalTableParagraphBreak(block, measure, 4);
    markMeasuredLineWithRenderedBreak(measure, 10);

    const layout = layoutDocument(
      [spacer, block],
      [spacerMeasure, measure],
      OPTIONS,
    );
    const fragments = layout.pages
      .flatMap((page) => page.fragments)
      .filter(
        (fragment): fragment is TableFragment => fragment.kind === "table",
      );
    const bands = fragments.map(({ topClip, bottomClip }) => [
      topClip ?? 0,
      bottomClip ?? 16 * LINE,
    ]);

    expect(bands).toEqual([
      [0, 4 * LINE],
      [4 * LINE, 10 * LINE],
      [10 * LINE, 16 * LINE],
    ]);
  });

  test("uses a new page, not the next column, for an internal rendered boundary", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 45);
    const { block, measure } = tallTable(5);
    markInternalTableParagraphBreak(block, measure, 2);

    const layout = layoutDocument([spacer, block], [spacerMeasure, measure], {
      ...OPTIONS,
      columns: { count: 2, gap: 20 },
    });
    const firstPageTables =
      layout.pages[0]?.fragments.filter(
        (fragment): fragment is TableFragment => fragment.kind === "table",
      ) ?? [];
    const secondPageTable = layout.pages[1]?.fragments.find(
      (fragment): fragment is TableFragment => fragment.kind === "table",
    );

    expect(firstPageTables).toHaveLength(1);
    expect(secondPageTable?.x).toBe(OPTIONS.margins.left);
  });

  test("does not promote one cell's cached boundary to the whole row", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 70);
    const { block, measure } = tallTable(5);
    markFirstTableParagraphWithRenderedBreak(block);
    block.rows[0]!.cells.push({
      id: "c1",
      padding: { top: 0, right: 0, bottom: 0, left: 0 },
      blocks: [
        {
          kind: "paragraph",
          id: "p1",
          runs: [
            { kind: "text", text: "continues before the cached boundary" },
          ],
        },
      ],
    });
    block.columnWidths = [110, 110];
    measure.rows[0]!.cells.push({
      blocks: [paraMeasure(5)],
      width: 110,
      height: 5 * LINE,
    });
    measure.rows[0]!.cells[0]!.width = 110;
    measure.columnWidths = [110, 110];

    const layout = layoutDocument(
      [spacer, block],
      [spacerMeasure, measure],
      OPTIONS,
    );
    const firstPageFragment = layout.pages[0]?.fragments.find(
      (fragment): fragment is TableFragment => fragment.kind === "table",
    );

    expect(firstPageFragment).toMatchObject({
      y: OPTIONS.margins.top + 70,
      fromRow: 0,
      toRow: 1,
      bottomClip: 2 * LINE,
    });
  });

  test("promotes the first cell's cached boundary for an exact-height row", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 70);
    const { block, measure } = tallTable(5);
    markFirstTableParagraphWithRenderedBreak(block);
    block.rows[0]!.height = 5 * LINE;
    block.rows[0]!.heightRule = "exact";
    block.rows[0]!.cells.push({
      id: "c1",
      padding: { top: 0, right: 0, bottom: 0, left: 0 },
      blocks: [
        {
          kind: "paragraph",
          id: "p1",
          runs: [{ kind: "text", text: "starts with its row" }],
        },
      ],
    });
    block.columnWidths = [110, 110];
    measure.rows[0]!.cells.push({
      blocks: [paraMeasure(5)],
      width: 110,
      height: 5 * LINE,
    });
    measure.rows[0]!.cells[0]!.width = 110;
    measure.columnWidths = [110, 110];

    const layout = layoutDocument(
      [spacer, block],
      [spacerMeasure, measure],
      OPTIONS,
    );
    const fragments = layout.pages
      .flatMap((page) => page.fragments)
      .filter(
        (fragment): fragment is TableFragment => fragment.kind === "table",
      );

    expect(
      layout.pages[0]?.fragments.every((fragment) => fragment.kind !== "table"),
    ).toBe(true);
    expect(fragments).toHaveLength(1);
    expect(fragments[0]).toMatchObject({
      y: OPTIONS.margins.top,
      height: 5 * LINE,
      fromRow: 0,
      toRow: 1,
    });
    expect(fragments[0]?.topClip).toBeUndefined();
    expect(fragments[0]?.bottomClip).toBeUndefined();
  });

  test("still splits an oversized cached-boundary row on the fresh page", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 20);
    const { block, measure } = tallTable(15);
    markFirstTableParagraphWithRenderedBreak(block);

    const layout = layoutDocument(
      [spacer, block],
      [spacerMeasure, measure],
      OPTIONS,
    );
    const frags = layout.pages
      .flatMap((page) => page.fragments)
      .filter(
        (fragment): fragment is TableFragment => fragment.kind === "table",
      );

    expect(
      layout.pages[0]?.fragments.every((fragment) => fragment.kind !== "table"),
    ).toBe(true);
    expect(frags.length).toBeGreaterThan(1);
    expect(frags[0]).toMatchObject({
      y: OPTIONS.margins.top,
      bottomClip: 6 * LINE,
    });
    expect(frags.at(-1)?.bottomClip).toBeUndefined();
  });

  test("splits an ordinary oversized row when another row has a vertical merge", () => {
    const { block, measure } = tableWithVerticalMergeAndTallBody();

    const fragments = tableFragments(block, measure);
    const mergedFragments = fragments.filter(
      (fragment) => fragment.fromRow < 2,
    );
    const tallRowFragments = fragments.filter(
      (fragment) => fragment.fromRow === 2,
    );

    expect(
      mergedFragments.every(
        ({ topClip, bottomClip }) =>
          topClip === undefined && bottomClip === undefined,
      ),
    ).toBe(true);
    expect(tallRowFragments.length).toBeGreaterThan(1);
    expect(tallRowFragments.at(0)?.bottomClip).toBeDefined();
    expect(tallRowFragments.at(-1)?.topClip).toBeDefined();
    expect(tallRowFragments.at(-1)?.bottomClip).toBeUndefined();
  });

  test("splits the rows a vertical merge ties together between whole lines", () => {
    const { block, measure } = tableWithVerticalMergeAndTallBody();
    measure.rows[1] = {
      cells: [{ blocks: [paraMeasure(15)], width: 110, height: 15 * LINE }],
      height: 15 * LINE,
    };
    measure.totalHeight += 14 * LINE;

    const bandFragments = tableFragments(block, measure).filter(
      (fragment) => fragment.fromRow < 2,
    );

    expect(bandFragments.length).toBeGreaterThan(1);
    expectBandShownOnce(block, measure, bandFragments);
  });

  test("carries a merged cell's lines past the page onto the next one", () => {
    const { block, measure } = tableWithVerticalMergeAndTallBody();
    measure.rows[0] = {
      cells: [
        { blocks: [paraMeasure(15)], width: 110, height: 15 * LINE },
        { blocks: [paraMeasure(1)], width: 110, height: LINE },
      ],
      height: 15 * LINE,
    };
    measure.totalHeight += 14 * LINE;

    const bandFragments = tableFragments(block, measure).filter(
      (fragment) => fragment.fromRow < 2,
    );

    expect(bandFragments.length).toBeGreaterThan(1);
    expectBandShownOnce(block, measure, bandFragments);
  });

  test("keeps a cantSplit row inside a merge whole while a page holds it", () => {
    const { block, measure } = tableWithVerticalMergeAndTallBody();
    measure.rows[0] = {
      cells: [
        { blocks: [paraMeasure(8)], width: 110, height: 8 * LINE },
        { blocks: [paraMeasure(3)], width: 110, height: 3 * LINE },
      ],
      height: 3 * LINE,
    };
    measure.rows[1] = {
      cells: [{ blocks: [paraMeasure(5)], width: 110, height: 5 * LINE }],
      height: 5 * LINE,
    };
    measure.totalHeight = 8 * LINE + 15 * LINE;
    block.rows[1]!.cantSplit = true;

    const bandFragments = tableFragments(block, measure).filter(
      (fragment) => fragment.fromRow < 2,
    );

    // Row 0 fills half the page; row 1 cannot follow it whole, so the band
    // breaks at the boundary between them.
    expect(bandFragments.at(0)?.bottomClip).toBe(3 * LINE);
    expectBandShownOnce(block, measure, bandFragments);
  });

  test("cuts at the edge of a cantSplit row inside a merge that a page holds", () => {
    const { block, measure } = tableWithVerticalMergeAndTallBody();
    for (const row of block.rows.slice(0, 2)) {
      for (const cell of row.cells) {
        cell.padding = { top: 0, right: 0, bottom: 0, left: 0 };
      }
    }
    // The merged cell's 72-108 px line crosses the row boundary at 96 px, and
    // its only whole-line boundary a page holds, 72 px, falls inside row 0.
    measure.rows[0] = {
      cells: [
        {
          blocks: [paraMeasureWithLineHeight(5, 36)],
          width: 110,
          height: 180,
        },
        { blocks: [paraMeasureWithLineHeight(4, 24)], width: 110, height: 96 },
      ],
      height: 96,
    };
    measure.rows[1] = {
      cells: [
        { blocks: [paraMeasureWithLineHeight(4, 24)], width: 110, height: 96 },
      ],
      height: 96,
    };
    measure.totalHeight = 192 + 15 * LINE;
    block.rows[0]!.cantSplit = true;

    const bandFragments = tableFragments(block, measure).filter(
      (fragment) => fragment.fromRow < 2,
    );

    expect(bandFragments.at(0)?.bottomClip).toBe(96);
    expect(bandFragments.at(0)?.cellBands?.[0]?.[0]).toEqual({
      top: 0,
      bottom: 72,
    });
    expectBandShownOnce(block, measure, bandFragments);
  });

  test("clips an exact-height row inside a merge that outgrows the page", () => {
    const { block, measure } = tableWithVerticalMergeAndTallBody();
    measure.rows[0] = {
      cells: [
        { blocks: [paraMeasure(9)], width: 110, height: 9 * LINE },
        { blocks: [paraMeasure(8)], width: 110, height: 8 * LINE },
      ],
      height: 8 * LINE,
    };
    measure.totalHeight = 9 * LINE + 15 * LINE;
    block.rows[0]!.heightRule = "exact";

    const bandFragments = tableFragments(block, measure).filter(
      (fragment) => fragment.fromRow < 2,
    );

    // The page clips the 160 px fixed box at 120 px; the band resumes below it.
    expect(bandFragments.map((fragment) => fragment.topClip ?? 0)).toEqual([
      0,
      8 * LINE,
    ]);
    expect(bandFragments.at(0)?.bottomClip).toBe(6 * LINE);
  });

  test("reserves the footnotes of a merge it splits on the page they start on", () => {
    const { block, measure } = tableWithVerticalMergeAndTallBody();
    const origin = block.rows[0]!.cells[1]!.blocks[0] as ParagraphBlock;
    origin.runs.push({ kind: "text", text: "1", footnoteRefId: 9 });
    const cited = paraMeasure(4);
    cited.lines[0]!.toRun = origin.runs.length - 1;
    measure.rows[0] = {
      cells: [
        { blocks: [paraMeasure(8)], width: 110, height: 8 * LINE },
        { blocks: [cited], width: 110, height: 4 * LINE },
      ],
      height: 4 * LINE,
    };
    measure.rows[1] = {
      cells: [{ blocks: [paraMeasure(4)], width: 110, height: 4 * LINE }],
      height: 4 * LINE,
    };
    measure.totalHeight = 8 * LINE + 15 * LINE;

    const layout = layoutDocument([block as FlowBlock], [measure as Measure], {
      ...OPTIONS,
      footnoteHeightById: new Map([[9, 30]]),
    });
    const firstPage = layout.pages[0]!;
    const bandStart = firstPage.fragments.find(
      (fragment): fragment is TableFragment =>
        fragment.kind === "table" && fragment.fromRow === 0,
    );

    expect(firstPage.footnoteIds).toEqual([9]);
    expect(bandStart?.bottomClip).toBeDefined();
    expect(
      (bandStart?.height ?? 0) + (firstPage.footnoteReservedHeight ?? 0),
    ).toBeLessThanOrEqual(
      OPTIONS.pageSize.h - OPTIONS.margins.top - OPTIONS.margins.bottom,
    );
  });

  test("splits a break-permitted row after adjacent table rows", () => {
    const { block, measure } = tableWithHeaderTallBodyAndShortRow(4);
    measure.rows[2] = {
      cells: [{ blocks: [paraMeasure(3)], width: 220, height: 3 * LINE }],
      height: 3 * LINE,
    };
    measure.totalHeight = 8 * LINE;

    const layout = layoutDocument(
      [block as FlowBlock],
      [measure as Measure],
      OPTIONS,
    );
    const firstPageTables =
      layout.pages[0]?.fragments.filter(
        (f): f is TableFragment => f.kind === "table",
      ) ?? [];
    const secondPageTables =
      layout.pages[1]?.fragments.filter(
        (f): f is TableFragment => f.kind === "table",
      ) ?? [];

    expect(firstPageTables).toHaveLength(2);
    expect(firstPageTables[0]).toMatchObject({ fromRow: 0, toRow: 2 });
    expect(firstPageTables[0]?.bottomClip).toBeUndefined();
    expect(firstPageTables[1]).toMatchObject({
      fromRow: 2,
      toRow: 3,
      bottomClip: LINE,
    });
    expect(secondPageTables).toHaveLength(1);
    expect(secondPageTables[0]).toMatchObject({
      fromRow: 2,
      toRow: 3,
      headerRowCount: 1,
      topClip: LINE,
    });
    expect(secondPageTables[0]?.bottomClip).toBeUndefined();
  });

  test("keeps a cantSplit row whole when only remaining space is short", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 70);
    const { block, measure } = tallTable(5);
    block.rows[0]!.cantSplit = true;

    const layout = layoutDocument(
      [spacer, block as FlowBlock],
      [spacerMeasure as Measure, measure as Measure],
      OPTIONS,
    );
    const frags = layout.pages
      .flatMap((page) => page.fragments)
      .filter((f): f is TableFragment => f.kind === "table");

    expect(frags).toHaveLength(1);
    expect(frags[0]?.topClip).toBeUndefined();
    expect(frags[0]?.bottomClip).toBeUndefined();
    expect(frags[0]?.height).toBe(100);
    expect(frags[0]?.y).toBe(OPTIONS.margins.top);
  });

  test("moves a cantSplit row taller than a page to a fresh page, then splits it", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 70);
    // 300px row on a 120px content box: no page can hold it whole.
    const { block, measure } = tallTable(15);
    block.rows[0]!.cantSplit = true;

    const layout = layoutDocument(
      [spacer, block as FlowBlock],
      [spacerMeasure as Measure, measure as Measure],
      OPTIONS,
    );
    const pageTables = layout.pages.map((page) =>
      page.fragments.filter((f): f is TableFragment => f.kind === "table"),
    );

    expect(pageTables[0]).toHaveLength(0);
    const frags = pageTables.flat();
    expect(frags.length).toBe(3);
    expect(frags[0]).toMatchObject({
      y: OPTIONS.margins.top,
      height: 120,
      bottomClip: 120,
    });
    expect(frags[0]?.topClip).toBeUndefined();
    for (const f of frags) {
      expect(f.height).toBeLessThanOrEqual(120);
    }
    let covered = 0;
    for (const f of frags) {
      covered += (f.bottomClip ?? 15 * LINE) - (f.topClip ?? 0);
    }
    expect(covered).toBe(15 * LINE);
    expect(frags.at(-1)?.bottomClip).toBeUndefined();
  });

  test("repeats header rows above every piece of an oversized cantSplit row", () => {
    const { block, measure } = tableWithHeaderAndTallBody(15);
    block.rows[1]!.cantSplit = true;

    const layout = layoutDocument(
      [block as FlowBlock],
      [measure as Measure],
      OPTIONS,
    );
    const pageTables = layout.pages.map((page) =>
      page.fragments.filter((f): f is TableFragment => f.kind === "table"),
    );

    // The authored header row stays at the page top with the first piece
    // below it rather than being stranded alone on the page.
    expect(pageTables[0]).toHaveLength(2);
    expect(pageTables[0]?.[0]).toMatchObject({
      fromRow: 0,
      toRow: 1,
      y: OPTIONS.margins.top,
    });
    expect(pageTables[0]?.[1]).toMatchObject({
      fromRow: 1,
      toRow: 2,
      y: OPTIONS.margins.top + LINE,
      bottomClip: 5 * LINE,
    });
    expect(pageTables[0]?.[1]?.headerRowCount).toBeUndefined();

    const continuations = pageTables.slice(1).flat();
    expect(continuations.length).toBeGreaterThan(1);
    for (const f of continuations) {
      expect(f).toMatchObject({ fromRow: 1, toRow: 2, headerRowCount: 1 });
      expect(f.height).toBeLessThanOrEqual(120);
    }
    const pieces = [pageTables[0]![1]!, ...continuations];
    let covered = 0;
    for (const f of pieces) {
      covered += (f.bottomClip ?? 15 * LINE) - (f.topClip ?? 0);
    }
    expect(covered).toBe(15 * LINE);
  });

  test("clips an oversized exact-height row to the page and advances the next block", () => {
    const { block, measure } = tallTable(1);
    block.rows[0]!.height = 15 * LINE;
    block.rows[0]!.heightRule = "exact";
    measure.rows[0]!.height = 15 * LINE;
    measure.totalHeight = 15 * LINE;
    const after: FlowBlock = {
      kind: "paragraph",
      id: "after-exact-row",
      runs: [{ kind: "text", text: "after" }],
    };

    const layout = layoutDocument(
      [block, after],
      [measure, paraMeasure(1)],
      OPTIONS,
    );
    const frags = layout.pages
      .flatMap((page) => page.fragments)
      .filter(
        (fragment): fragment is TableFragment => fragment.kind === "table",
      );

    expect(frags).toHaveLength(1);
    expect(frags[0]?.height).toBe(120);
    expect(frags[0]?.bottomClip).toBe(120);
    expect(frags[0]?.topClip).toBeUndefined();
    expect(layout.pages).toHaveLength(2);
    expect(
      layout.pages[1]?.fragments.some(
        (fragment) =>
          fragment.kind === "paragraph" &&
          fragment.blockId === "after-exact-row",
      ),
    ).toBe(true);
  });

  test("never splits an oversized cantSplit row with an exact height", () => {
    const { block, measure } = tallTable(15);
    block.rows[0]!.cantSplit = true;
    block.rows[0]!.height = 15 * LINE;
    block.rows[0]!.heightRule = "exact";

    const frags = tableFragments(block, measure);

    expect(frags).toHaveLength(1);
    expect(frags[0]?.height).toBe(120);
    expect(frags[0]?.topClip).toBeUndefined();
    expect(frags[0]?.bottomClip).toBe(120);
  });

  test("clips an exact row below repeated headers", () => {
    const { block, measure } = tableWithHeaderAndTallBody(1);
    block.rows[1]!.height = 110;
    block.rows[1]!.heightRule = "exact";
    measure.rows[1]!.height = 110;
    measure.totalHeight = 130;
    const after: FlowBlock = {
      kind: "paragraph",
      id: "after-exact-row-header",
      runs: [{ kind: "text", text: "after" }],
    };

    const layout = layoutDocument(
      [block, after],
      [measure, paraMeasure(1)],
      OPTIONS,
    );
    const tables = layout.pages.map((page) =>
      page.fragments.filter(
        (fragment): fragment is TableFragment => fragment.kind === "table",
      ),
    );

    expect(tables[0]).toHaveLength(1);
    expect(tables[0]?.[0]).toMatchObject({
      fromRow: 0,
      toRow: 1,
      height: LINE,
    });
    expect(tables[1]?.[0]).toMatchObject({
      fromRow: 1,
      toRow: 2,
      height: 120,
      headerRowCount: 1,
      bottomClip: 100,
    });
    expect(
      layout.pages[2]?.fragments.some(
        (fragment) =>
          fragment.kind === "paragraph" &&
          fragment.blockId === "after-exact-row-header",
      ),
    ).toBe(true);
  });

  test("clips an exact row to the band remaining after footnote reservation", () => {
    const { block, measure } = tallTable(1);
    block.rows[0]!.height = 15 * LINE;
    block.rows[0]!.heightRule = "exact";
    measure.rows[0]!.height = 15 * LINE;
    measure.totalHeight = 15 * LINE;

    const layout = layoutDocument([block], [measure], {
      ...OPTIONS,
      footnoteReservedHeights: new Map([[1, 40]]),
    });
    const fragment = layout.pages[0]?.fragments.find(
      (candidate): candidate is TableFragment => candidate.kind === "table",
    );

    expect(fragment).toMatchObject({ height: 80, bottomClip: 80 });
  });

  test("splits break-permitted rows above existing page footnotes", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 30);
    const { block, measure } = tallTable(5);
    const layout = layoutDocument(
      [spacer, block as FlowBlock],
      [spacerMeasure as Measure, measure as Measure],
      {
        ...OPTIONS,
        footnoteReservedHeights: new Map([[1, 40]]),
      },
    );
    const frags = layout.pages
      .flatMap((page) => page.fragments)
      .filter((f): f is TableFragment => f.kind === "table");

    // Page 1 body height is 120px; 40px reserved for footnotes leaves 80px.
    // After the 30px spacer, 50px remains, so 2 lines (40px) split onto page 1
    // above the footnotes and the remaining 3 lines (60px) continue on page 2.
    expect(frags.length).toBe(2);
    expect(frags[0]?.topClip).toBeUndefined();
    expect(frags[0]?.bottomClip).toBe(40);
    expect(frags[0]?.height).toBe(40);
    expect((frags[0]?.y ?? 0) + (frags[0]?.height ?? 0)).toBeLessThanOrEqual(
      OPTIONS.pageSize.h - OPTIONS.margins.bottom - 40,
    );
    expect(frags[1]?.topClip).toBe(40);
    expect(frags[1]?.height).toBe(60);
  });

  test("continues split rows into the next column before a new page", () => {
    const { block, measure } = tallTable(15);
    const layout = layoutDocument([block as FlowBlock], [measure as Measure], {
      ...OPTIONS,
      columns: { count: 2, gap: 20 },
    });
    const firstPageTableFragments =
      layout.pages[0]?.fragments.filter(
        (f): f is TableFragment => f.kind === "table",
      ) ?? [];

    expect(firstPageTableFragments.length).toBe(2);
    expect(firstPageTableFragments[0]?.x).toBe(OPTIONS.margins.left);
    expect(firstPageTableFragments[1]?.x).toBeGreaterThan(
      firstPageTableFragments[0]?.x ?? 0,
    );
  });

  test("preserves table alignment on split row fragments", () => {
    const { block, measure } = tallTable(15);
    block.justification = "center";
    block.columnWidths = [100];
    measure.columnWidths = [100];
    measure.totalWidth = 100;
    measure.rows[0]!.cells[0]!.width = 100; // SAFETY: tallTable creates one row with one cell.
    const frags = tableFragments(block, measure);
    const centeredX =
      OPTIONS.margins.left +
      (OPTIONS.pageSize.w -
        OPTIONS.margins.left -
        OPTIONS.margins.right -
        100) /
        2;

    expect(frags.length).toBeGreaterThan(1);
    expect(frags.every((f) => f.x === centeredX)).toBe(true);
  });

  test("uses the next column when no first slice fits remaining space", () => {
    const spacer: FlowBlock = {
      kind: "paragraph",
      id: "spacer",
      runs: [{ kind: "text", text: "spacer" }],
    };
    const spacerMeasure = paraMeasureWithLineHeight(1, 110);
    const { block, measure } = tallTable(15);
    const layout = layoutDocument(
      [spacer, block as FlowBlock],
      [spacerMeasure as Measure, measure as Measure],
      {
        ...OPTIONS,
        columns: { count: 2, gap: 20 },
      },
    );
    const firstPageTableFragments =
      layout.pages[0]?.fragments.filter(
        (f): f is TableFragment => f.kind === "table",
      ) ?? [];

    expect(firstPageTableFragments.length).toBeGreaterThan(0);
    expect(firstPageTableFragments[0]?.x).toBeGreaterThan(OPTIONS.margins.left);
  });

  test("uses space below the real header before repeating headers", () => {
    const { block, measure } = tableWithHeaderAndTallBody(15);
    const layout = layoutDocument(
      [block as FlowBlock],
      [measure as Measure],
      OPTIONS,
    );
    const frags = layout.pages
      .flatMap((page) => page.fragments)
      .filter((f): f is TableFragment => f.kind === "table");
    const firstPageFrags =
      layout.pages[0]?.fragments.filter(
        (f): f is TableFragment => f.kind === "table",
      ) ?? [];
    const bodyFrags = frags.filter((f) => f.fromRow === 1);

    expect(bodyFrags.length).toBeGreaterThan(1);
    expect(firstPageFrags.map((f) => [f.fromRow, f.toRow])).toEqual([
      [0, 1],
      [1, 2],
    ]);

    const pageContentHeight =
      OPTIONS.pageSize.h - OPTIONS.margins.top - OPTIONS.margins.bottom;
    const firstBodyFrag = bodyFrags[0]!;
    expect(firstBodyFrag.y).toBe(OPTIONS.margins.top + LINE);
    expect(firstBodyFrag.headerRowCount).toBeUndefined();
    expect(firstBodyFrag.height).toBe(pageContentHeight - LINE);

    for (const f of bodyFrags.slice(1)) {
      const visibleBodyHeight = (f.bottomClip ?? 15 * LINE) - (f.topClip ?? 0);
      expect(f.headerRowCount).toBe(1);
      expect(f.continuesFromPrev).toBe(true);
      expect(f.height).toBe(LINE + visibleBodyHeight);
      expect(f.height).toBeLessThanOrEqual(pageContentHeight);
    }
  });

  test("splits body rows that exceed the page only after headers repeat", () => {
    const { block, measure } = tableWithHeaderAndTallBody(6);
    const frags = tableFragments(block, measure);
    const bodyFrags = frags.filter((f) => f.fromRow === 1);
    const pageContentHeight =
      OPTIONS.pageSize.h - OPTIONS.margins.top - OPTIONS.margins.bottom;

    expect(bodyFrags.length).toBeGreaterThan(1);
    expect(bodyFrags[0]?.headerRowCount).toBeUndefined();
    expect(bodyFrags[0]?.height).toBe(pageContentHeight - LINE);

    for (const f of bodyFrags.slice(1)) {
      expect(f.headerRowCount).toBe(1);
      expect(f.height).toBeLessThanOrEqual(pageContentHeight);
    }
  });

  test("does not repeat headers after a final split-row slice in the same column", () => {
    const { block, measure } = tableWithHeaderTallBodyAndShortRow(8);
    const layout = layoutDocument(
      [block as FlowBlock],
      [measure as Measure],
      OPTIONS,
    );
    const secondPageTableFragments =
      layout.pages[1]?.fragments.filter(
        (f): f is TableFragment => f.kind === "table",
      ) ?? [];
    const nextRowFragment = secondPageTableFragments.find(
      (f) => f.fromRow === 2,
    );

    expect(nextRowFragment).toBeDefined();
    expect(nextRowFragment?.headerRowCount).toBeUndefined();
    expect(nextRowFragment?.height).toBe(LINE);
    expect(nextRowFragment?.y).toBe(OPTIONS.margins.top + LINE * 4);
  });

  test("a normal row that fits a page is not clipped", () => {
    // 3 lines = 60px < 120px page → one whole-row fragment, no clips.
    const { block, measure } = tallTable(3);
    const frags = tableFragments(block, measure);

    expect(frags.length).toBe(1);
    expect(frags[0]!.topClip).toBeUndefined();
    expect(frags[0]!.bottomClip).toBeUndefined();
  });
});

describe("w:keepNext before a table", () => {
  const paragraphBlock = (id: string, keepNext = false): FlowBlock => ({
    kind: "paragraph",
    id,
    runs: [{ kind: "text", text: id }],
    attrs: { keepNext },
  });

  /** A 40px body paragraph, then a one-line keepNext heading, then a 4-line row. */
  const layoutHeadingBeforeRow = (cantSplit: boolean) => {
    const { block, measure } = tallTable(4);
    block.rows[0]!.cantSplit = cantSplit;
    return layoutDocument(
      [
        paragraphBlock("body"),
        paragraphBlock("heading", true),
        block as FlowBlock,
      ],
      [paraMeasureWithLineHeight(1, 40), paraMeasure(1), measure as Measure],
      OPTIONS,
    );
  };
  const pageIds = (layout: ReturnType<typeof layoutDocument>): string[][] =>
    layout.pages.map((page) =>
      page.fragments.map((fragment) => String(fragment.blockId)),
    );

  test("moves the paragraph with an unbreakable first row that starts the next page", () => {
    // 60px remain below the heading; the 80px w:cantSplit row cannot start there.
    expect(pageIds(layoutHeadingBeforeRow(true))).toEqual([
      ["body"],
      ["heading", "t"],
    ]);
  });

  test("keeps the paragraph above a breakable first row whose first line fits", () => {
    expect(pageIds(layoutHeadingBeforeRow(false))).toEqual([
      ["body", "heading", "t"],
      ["t"],
    ]);
  });

  /**
   * A 270px body paragraph on a 520px page, then three four-line keepNext
   * paragraphs that fit whole in the 250px left, then a table whose first line
   * does not fit after them.
   */
  const layoutKeptParagraphsBeforeTable = (
    keepNextOverflow: NonNullable<LayoutOptions["keepNextOverflow"]>,
  ) => {
    const { block, measure } = tallTable(4);
    const layout = layoutDocument(
      [
        paragraphBlock("body"),
        paragraphBlock("first", true),
        paragraphBlock("second", true),
        paragraphBlock("third", true),
        block as FlowBlock,
      ],
      [
        paraMeasureWithLineHeight(1, 270),
        paraMeasure(4),
        paraMeasure(4),
        paraMeasure(4),
        measure as Measure,
      ],
      { ...OPTIONS, pageSize: { w: 300, h: 600 }, keepNextOverflow },
    );
    return layout.pages.map((page) =>
      page.fragments.map((fragment) =>
        fragment.kind === "paragraph"
          ? `${String(fragment.blockId)}:${fragment.fromLine}-${fragment.toLine}`
          : String(fragment.blockId),
      ),
    );
  };

  test("gives the last two lines of the nearest kept paragraph to the table's page in compatibility mode 15", () => {
    expect(layoutKeptParagraphsBeforeTable("split-nearest")).toEqual([
      ["body:0-1", "first:0-4", "second:0-4", "third:0-2"],
      ["third:2-4", "t"],
    ]);
  });

  test("moves the kept paragraphs whole with the table before compatibility mode 15", () => {
    expect(layoutKeptParagraphsBeforeTable("move-chain")).toEqual([
      ["body:0-1"],
      ["first:0-4", "second:0-4", "third:0-4", "t"],
    ]);
  });
});

describe("a row without a nested table", () => {
  const twoColumnRow = (
    left: { lines: number; lineHeight: number },
    right: { lines: number; lineHeight: number },
  ): { block: TableBlock; measure: TableMeasure } => {
    const cell = (id: string) => ({
      id,
      padding: { top: 0, right: 0, bottom: 0, left: 0 },
      blocks: [
        { kind: "paragraph" as const, id: `${id}-p`, runs: [] as never[] },
      ],
    });
    const height = Math.max(
      left.lines * left.lineHeight,
      right.lines * right.lineHeight,
    );
    const measuredCell = ({
      lines,
      lineHeight,
    }: {
      lines: number;
      lineHeight: number;
    }) => ({
      blocks: [paraMeasureWithLineHeight(lines, lineHeight)],
      width: 110,
      height,
    });
    return {
      block: {
        kind: "table",
        id: "t",
        columnWidths: [110, 110],
        rows: [{ id: "r0", cells: [cell("a"), cell("b")] }],
      },
      measure: {
        kind: "table",
        rows: [{ cells: [measuredCell(left), measuredCell(right)], height }],
        columnWidths: [110, 110],
        totalWidth: 220,
        totalHeight: height,
      },
    };
  };

  test(
    "offers exactly the line bottoms that clear every line of both cells",
    async () => {
      await fc.assert(
        fc.property(
          fc.record({
            leftLines: fc.integer({ min: 1, max: 30 }),
            leftHeight: fc.integer({ min: 8, max: 30 }),
            rightLines: fc.integer({ min: 1, max: 30 }),
            rightHeight: fc.integer({ min: 8, max: 30 }),
          }),
          ({ leftLines, leftHeight, rightLines, rightHeight }) => {
            const { block, measure } = twoColumnRow(
              { lines: leftLines, lineHeight: leftHeight },
              { lines: rightLines, lineHeight: rightHeight },
            );
            const rowHeight = measure.rows[0]?.height ?? 0;
            const linesOf = (lines: number, lineHeight: number) =>
              Array.from({ length: lines }, (_, index) => ({
                top: index * lineHeight,
                bottom: (index + 1) * lineHeight,
              }));
            const allLines = [
              ...linesOf(leftLines, leftHeight),
              ...linesOf(rightLines, rightHeight),
            ];
            const expected = [
              ...new Set([...allLines.map(({ bottom }) => bottom), rowHeight]),
            ]
              .filter(
                (offset) =>
                  offset === rowHeight ||
                  allLines.every(
                    ({ top, bottom }) => offset <= top || offset >= bottom,
                  ),
              )
              .sort((a, b) => a - b);

            const info = buildTableRowBreakInfo(block, measure);
            expect(info.breakOffsets[0]).toEqual(expected);
            expect(info.oversizedBreakOffsets[0]).toEqual(expected);
          },
        ),
        propertyConfig({ numRuns: 100 }),
      );
    },
    propertyTestTimeout(5_000),
  );

  test("breaks aligned columns between whole lines on every page", () => {
    const { block, measure } = twoColumnRow(
      { lines: 40, lineHeight: LINE },
      { lines: 30, lineHeight: LINE },
    );
    const layout = layoutDocument([block], [measure], {
      pageSize: { w: 300, h: 240 },
      margins: { top: 20, right: 20, bottom: 20, left: 20 },
    });
    const bands = layout.pages.flatMap((page) =>
      page.fragments.flatMap((fragment) =>
        fragment.kind === "table"
          ? [
              {
                top: fragment.topClip ?? 0,
                bottom: fragment.bottomClip ?? 40 * LINE,
                height: fragment.height,
              },
            ]
          : [],
      ),
    );
    expect(bands.map(({ top, bottom }) => [top, bottom])).toEqual([
      [0, 200],
      [200, 400],
      [400, 600],
      [600, 800],
    ]);
    expect(bands.every(({ height }) => height <= 200)).toBe(true);
  });
});

describe("perCellRowCut", () => {
  const LINE_PAST_THE_CUT = { top: 95, bottom: 400 };
  const cellOf = (lines: LineBand[]): CellBreaks => ({
    lines,
    offsets: lines.map(({ bottom }) => bottom),
  });

  test("does not send the next band back past where this one started", () => {
    expect(
      perCellRowCut({
        cells: [
          cellOf([{ top: 100, bottom: 110 }]),
          cellOf([{ top: 0, bottom: 95 }, LINE_PAST_THE_CUT]),
        ],
        starts: [100, 100],
        bandTop: 100,
        maxSlice: 200,
      }),
    ).toBeNull();
  });

  test("starts the next band at the highest line left over", () => {
    expect(
      perCellRowCut({
        cells: [
          cellOf([
            { top: 100, bottom: 150 },
            { top: 150, bottom: 210 },
          ]),
          cellOf([
            { top: 100, bottom: 170 },
            { top: 170, bottom: 240 },
          ]),
        ],
        starts: [100, 100],
        bandTop: 100,
        maxSlice: 100,
      }),
    ).toEqual({ cut: 200, nextTop: 150 });
  });
});

describe("bandCellBands", () => {
  test("shows each cell through its own last break above the cut", () => {
    const spaced: CellBreaks = {
      lines: [
        { top: 0, bottom: 40 },
        { top: 60, bottom: 140 },
      ],
      offsets: [40, 50, 140],
    };
    const finished: CellBreaks = {
      lines: [{ top: 0, bottom: 70 }],
      offsets: [70, 90],
    };
    const cut = { cells: [[spaced, finished]], cut: 100, nextTop: 60 };
    expect(bandCellBands({ ...cut, starts: [[0, 0]] })).toEqual([
      [
        // None of its lines crosses 60, where the next fragment starts.
        { top: 0, bottom: 60 },
        { top: 0, bottom: 90 },
      ],
    ]);
  });

  test("shows nothing of a cell that starts below the cut", () => {
    const cell: CellBreaks = {
      lines: [{ top: 120, bottom: 140 }],
      offsets: [140],
    };
    expect(
      bandCellBands({
        cells: [[cell]],
        starts: [[120]],
        cut: 100,
        nextTop: 60,
      }),
    ).toEqual([[{ top: 100, bottom: 100 }]]);
  });
});

describe("minimum-height table row pagination", () => {
  const CONTENT_WIDTH = 220;
  const MARGIN = 40;
  const PAGE_CONTENT_PT = 120;
  const LINE_HEIGHT_PT = 16;
  const MIN_ROW_HEIGHT_PT = 42.5;
  const SPACER_LEAVING_38PT = PAGE_CONTENT_PT - 38;

  const PAGE_OPTIONS: LayoutOptions = {
    pageSize: {
      w: CONTENT_WIDTH + MARGIN * 2,
      h: pointsToPixels(PAGE_CONTENT_PT) + MARGIN * 2,
    },
    margins: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN },
    pageGap: 20,
  };

  const multiLineParagraph = (
    id: string,
    lineCount: number,
    lineHeightPt = LINE_HEIGHT_PT,
  ): ParagraphBlock => {
    const runs: ParagraphBlock["runs"] = [];
    for (let i = 0; i < lineCount; i++) {
      if (i > 0) {
        runs.push({ kind: "lineBreak" });
      }
      runs.push({ kind: "text", text: `Line ${i + 1}` });
    }
    return {
      kind: "paragraph",
      id,
      runs,
      attrs: {
        spacing: {
          line: pointsToPixels(lineHeightPt),
          lineUnit: "px",
          lineRule: "exact",
        },
      },
    };
  };

  const singleRowTable = ({
    lineCount,
    heightPt,
    heightRule = "atLeast",
  }: {
    lineCount: number;
    heightPt: number;
    heightRule?: "auto" | "atLeast" | "exact";
  }): TableBlock => ({
    kind: "table",
    id: "min-height-table",
    columnWidths: [CONTENT_WIDTH],
    rows: [
      {
        id: "r0",
        height: pointsToPixels(heightPt),
        heightRule,
        cells: [
          {
            id: "c0",
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            blocks: [multiLineParagraph("cell-p0", lineCount)],
          },
        ],
      },
    ],
  });

  const pageTables = (
    layout: ReturnType<typeof layoutDocument>,
    pageIndex: number,
  ): TableFragment[] =>
    layout.pages[pageIndex]?.fragments.filter(
      (fragment): fragment is TableFragment => fragment.kind === "table",
    ) ?? [];

  const measureAndLayout = (blocks: FlowBlock[]) => {
    const measures = measureBlocks(
      resolveEffectiveParagraphSpacingTree(blocks),
      CONTENT_WIDTH,
      NO_FIELD_VALUES,
    );
    const tableMeasure = measures.find(
      (measure): measure is TableMeasure => measure.kind === "table",
    );
    if (!tableMeasure) {
      throw new Error("expected a measured table");
    }
    return {
      tableMeasure,
      layout: layoutDocument(blocks, measures, PAGE_OPTIONS),
    };
  };

  test("moves a single row whole when its minimum height floor governs content", () => {
    const blocks: FlowBlock[] = [
      multiLineParagraph("spacer", 1, SPACER_LEAVING_38PT),
      singleRowTable({ lineCount: 2, heightPt: MIN_ROW_HEIGHT_PT }),
    ];

    const { tableMeasure, layout } = measureAndLayout(blocks);

    expect(tableMeasure.rows.at(0)?.heightSource).toBe("minimum");
    expect(layout.pages).toHaveLength(2);
    expect(pageTables(layout, 0)).toHaveLength(0);
    expect(pageTables(layout, 1)).toHaveLength(1);
    const placed = pageTables(layout, 1).at(0);
    expect(placed?.y).toBe(MARGIN);
    expect(placed?.height).toBeCloseTo(pointsToPixels(MIN_ROW_HEIGHT_PT), 5);
    expect(placed?.topClip).toBeUndefined();
    expect(placed?.bottomClip).toBeUndefined();
  });

  test("splits a single row when content exceeds its minimum height floor", () => {
    const blocks: FlowBlock[] = [
      multiLineParagraph("spacer", 1, SPACER_LEAVING_38PT),
      singleRowTable({ lineCount: 6, heightPt: MIN_ROW_HEIGHT_PT }),
    ];

    const { tableMeasure, layout } = measureAndLayout(blocks);

    expect(tableMeasure.rows.at(0)?.heightSource).toBeUndefined();
    expect(layout.pages).toHaveLength(2);
    expect(pageTables(layout, 0)).toHaveLength(1);
    expect(pageTables(layout, 1)).toHaveLength(1);
    expect(pageTables(layout, 0).at(0)?.bottomClip).toBeCloseTo(
      pointsToPixels(32),
      5,
    );
    expect(pageTables(layout, 1).at(0)?.topClip).toBeCloseTo(
      pointsToPixels(32),
      5,
    );
    expect(pageTables(layout, 1).at(0)?.bottomClip).toBeUndefined();
  });

  test("consumes empty minimum height across multiple regions without overflow", () => {
    const { layout } = measureAndLayout([
      singleRowTable({ lineCount: 2, heightPt: 280 }),
    ]);
    expect(layout.pages).toHaveLength(3);
    for (const [pageIndex, heightPt] of [120, 120, 40].entries()) {
      expect(pageTables(layout, pageIndex).at(0)?.height).toBeCloseTo(
        pointsToPixels(heightPt),
        5,
      );
    }
  });

  test("keeps a heading with a row whose minimum fits a fresh page", () => {
    const heading = multiLineParagraph("heading", 1, 16);
    heading.attrs = { ...heading.attrs, keepNext: true };
    const { layout } = measureAndLayout([
      multiLineParagraph("spacer", 1, 66),
      heading,
      singleRowTable({
        lineCount: 2,
        heightPt: MIN_ROW_HEIGHT_PT,
        heightRule: "auto",
      }),
    ]);
    expect(
      layout.pages.at(0)?.fragments.map((fragment) => fragment.blockId),
    ).toEqual(["spacer"]);
    expect(pageTables(layout, 1)).toHaveLength(1);
  });

  test("does not mark exact-height rows as minimum-governed and preserves exact pagination", () => {
    const blocks: FlowBlock[] = [
      multiLineParagraph("spacer", 1, SPACER_LEAVING_38PT),
      singleRowTable({
        lineCount: 2,
        heightPt: MIN_ROW_HEIGHT_PT,
        heightRule: "exact",
      }),
    ];

    const { tableMeasure, layout } = measureAndLayout(blocks);

    expect(tableMeasure.rows.at(0)?.heightSource).toBeUndefined();
    expect(layout.pages).toHaveLength(2);
    expect(pageTables(layout, 0)).toHaveLength(0);
    expect(pageTables(layout, 1)).toHaveLength(1);
    expect(pageTables(layout, 1).at(0)?.topClip).toBeUndefined();
    expect(pageTables(layout, 1).at(0)?.bottomClip).toBeUndefined();
  });

  test("preserves splitting for vertically merged bands even when a member row is minimum-governed", () => {
    const mergedTable: TableBlock = {
      kind: "table",
      id: "merged-min-height-table",
      columnWidths: [CONTENT_WIDTH / 2, CONTENT_WIDTH / 2],
      rows: [
        {
          id: "r0",
          height: pointsToPixels(MIN_ROW_HEIGHT_PT),
          heightRule: "atLeast",
          cells: [
            {
              id: "c0-merged",
              rowSpan: 2,
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [multiLineParagraph("merged-p", 6)],
            },
            {
              id: "c0-side",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [multiLineParagraph("side-p0", 2)],
            },
          ],
        },
        {
          id: "r1",
          cells: [
            {
              id: "c1-side",
              padding: { top: 0, right: 0, bottom: 0, left: 0 },
              blocks: [multiLineParagraph("side-p1", 2)],
            },
          ],
        },
      ],
    };
    const blocks: FlowBlock[] = [
      multiLineParagraph("spacer", 1, SPACER_LEAVING_38PT),
      mergedTable,
    ];

    const { tableMeasure, layout } = measureAndLayout(blocks);

    expect(tableMeasure.rows.at(0)?.heightSource).toBe("minimum");
    expect(layout.pages).toHaveLength(2);
    expect(pageTables(layout, 0)).toHaveLength(1);
    expect(pageTables(layout, 1)).toHaveLength(1);
    expect(pageTables(layout, 0).at(0)?.bottomClip).toBeCloseTo(
      pointsToPixels(32),
      5,
    );
    expect(pageTables(layout, 1).at(0)?.topClip).toBeCloseTo(
      pointsToPixels(32),
      5,
    );
  });
});

describe("tableRowLines", () => {
  /** The first row's fields, of all it places. */
  const fieldLines = ({
    block,
    measure,
  }: Pick<ReturnType<typeof fieldTable>, "block" | "measure">) =>
    [...tableRowLines(tableGeometrySource(block, measure), 0)].flatMap(
      ([content, line]) =>
        content.kind === "field" ? [[content, line] as const] : [],
    );

  test.each([
    {
      leading: 10,
      exactHeight: 45,
      expected: [
        "1: 5 to 15",
        "2: 25 to 35",
        "3: clippedAway",
        "4: clippedAway",
      ],
    },
    {
      leading: -10,
      exactHeight: 60,
      expected: ["1: -5 to 25", "2: 15 to 45", "3: 35 to 65", "4: 55 to 85"],
    },
  ])(
    "a fixed-height row clips away a line by its text, with $leading px leading",
    ({ leading, exactHeight, expected }) => {
      const { block, measure } = fieldTable("t", [
        {
          cells: [fieldCell({ id: "a", pmStarts: [1, 2, 3, 4], leading })],
          exactHeight,
        },
      ]);
      const lines = fieldLines({ block, measure });
      expect(
        lines.map(([{ pmStart }, line]) =>
          line.kind === "line"
            ? `${String(pmStart)}: ${String(line.text.top)} to ${String(line.text.bottom)}`
            : `${String(pmStart)}: ${line.kind}`,
        ),
      ).toEqual([...expected]);
    },
  );

  test("a fixed-height row clips away only the lines whose text lies below it", () => {
    const { block, measure } = fieldTable("t", [
      {
        cells: [fieldCell({ id: "a", pmStarts: [1, 2, 3, 4] })],
        exactHeight: 50,
      },
    ]);
    const lines = fieldLines({ block, measure });
    expect(
      lines.map(([run, line]) =>
        line.kind === "line"
          ? [run.pmStart, line.text.top, line.text.bottom]
          : [run.pmStart, line.kind],
      ),
    ).toEqual([
      [1, 0, 20],
      [2, 20, 40],
      [3, 40, 60],
      [4, "clippedAway"],
    ]);
  });

  test("a fixed-height row clips away a line that only its bottom border band holds", () => {
    const cell = fieldCell({ id: "a", pmStarts: [1, 2, 3, 4] });
    const { block, measure } = fieldTable("t", [
      {
        cells: [
          {
            ...cell,
            block: {
              ...cell.block,
              borders: {
                bottom: { width: 24, color: "#000000", style: "solid" },
              },
            },
          },
        ],
        exactHeight: 50,
      },
    ]);
    const lines = fieldLines({ block, measure });
    expect(lines.map(([run, line]) => [run.pmStart, line.kind])).toEqual([
      [1, "line"],
      [2, "line"],
      [3, "clippedAway"],
      [4, "clippedAway"],
    ]);
  });

  test("places each field at its line's text, in its own cell", () => {
    const { block, measure } = fieldTable("t", [
      {
        cells: [
          fieldCell({ id: "a", pmStarts: [1, 2] }),
          fieldCell({ id: "b", pmStarts: [3, 4], lineHeight: 30 }),
        ],
      },
    ]);
    const lines = fieldLines({ block, measure });
    expect(
      lines.map(([run, line]) =>
        line.kind === "line"
          ? [run.pmStart, line.cellIndex, line.text.bottom]
          : [run.pmStart, line.kind],
      ),
    ).toEqual([
      [1, 0, 20],
      [2, 0, 40],
      [3, 1, 30],
      [4, 1, 60],
    ]);
  });

  test("places a field in a nested table below what precedes the table", () => {
    const nested = fieldTable("inner", [
      { cells: [fieldCell({ id: "inner-a", pmStarts: [10, 11, 12] })] },
    ]);
    const { block, measure } = fieldTable("outer", [
      { cells: [fieldCell({ id: "a", pmStarts: [1, 2], after: nested })] },
    ]);
    const lines = fieldLines({ block, measure });
    expect(
      lines.map(([run, line]) =>
        line.kind === "line"
          ? [run.pmStart, line.cellIndex, line.text.bottom]
          : [run.pmStart, line.kind],
      ),
    ).toEqual([
      [1, 0, 20],
      [2, 0, 40],
      [10, 0, 60],
      [11, 0, 80],
      [12, 0, 100],
    ]);
  });
});

describe("split-row break caching and binary search", () => {
  test("computes cell break geometry once per band across many page slices", () => {
    const countParagraphs = 200;
    const lineHeight = 20;
    const paras: ParagraphBlock[] = [];
    const cellMeasures: ParagraphMeasure[] = [];
    for (let i = 0; i < countParagraphs; i++) {
      paras.push({
        kind: "paragraph",
        id: `p-${i}`,
        runs: [{ kind: "text", text: `Line ${i}` }],
      });
      cellMeasures.push({
        kind: "paragraph",
        lines: [
          {
            fromRun: 0,
            fromChar: 0,
            toRun: 0,
            toChar: 6,
            width: 100,
            ascent: 16,
            descent: 4,
            lineHeight,
          },
        ],
        totalHeight: lineHeight,
      });
    }
    let cellBlockReads = 0;
    const countedBlocks = new Proxy(cellMeasures, {
      get(target, prop, receiver) {
        if (prop === "0") cellBlockReads++;
        return Reflect.get(target, prop, receiver);
      },
    });
    const tableBlock: TableBlock = {
      kind: "table",
      id: "split-cache-tbl",
      columnWidths: [450],
      rows: [
        {
          id: "row-0",
          cantSplit: false,
          isHeader: false,
          cells: [
            {
              id: "cell-0",
              colSpan: 1,
              rowSpan: 1,
              width: 450,
              blocks: paras,
            },
          ],
        },
      ],
    };
    const tableMeasure: TableMeasure = {
      kind: "table",
      columnWidths: [450],
      totalWidth: 450,
      totalHeight: countParagraphs * lineHeight,
      rows: [
        {
          height: countParagraphs * lineHeight,
          cells: [
            {
              width: 450,
              height: countParagraphs * lineHeight,
              blocks: countedBlocks,
            },
          ],
        },
      ],
    };
    const layout = layoutDocument([tableBlock], [tableMeasure], {
      pageSize: { w: 612, h: 792 },
      margins: { top: 72, bottom: 72, left: 72, right: 72 },
    });
    // 200 lines * 20px = 4000px across 648px pages -> 7 pages (32 lines/page, 8 on last).
    expect(layout.pages.length).toBe(7);
    expect(
      layout.pages.map((page) => {
        const frag = page.fragments.at(0);
        return frag?.kind === "table" ? [frag.topClip ?? 0, frag.height] : null;
      }),
    ).toEqual([
      [0, 640],
      [640, 640],
      [1280, 640],
      [1920, 640],
      [2560, 640],
      [3200, 640],
      [3840, 160],
    ]);
    // Without band-level caching, bandCellBreaks walks cellMeasures on every
    // page slice (+14 reads -> 28 total). Caching on the band computes
    // bandCellBreaks once (2 reads), leaving 16 total (2 initial + 2 cached +
    // 6 * 2 tableSliceOpening).
    expect(cellBlockReads).toBeLessThanOrEqual(18);
  });

  test("snapRowBreak and getRowContinuationSkip binary-search sorted break offsets", () => {
    const count = 5000;
    const rawOffsets = Array.from({ length: count }, (_, i) => (i + 1) * 20);
    const rawSkips = Array.from({ length: count }, (_, i) =>
      i % 7 === 0 ? 4 : 0,
    );
    let reads = 0;
    const countedOffsets = new Proxy(rawOffsets, {
      get(target, prop, receiver) {
        if (typeof prop === "string" && /^\d+$/.test(prop)) reads++;
        return Reflect.get(target, prop, receiver);
      },
    });
    const info = {
      rowHeights: [count * 20],
      rowTops: [0],
      bandEnds: [1],
      breakOffsets: [countedOffsets],
      oversizedBreakOffsets: [countedOffsets],
      continuationSkips: [rawSkips],
      renderedBreakHints: [[]],
    };
    expect(snapRowBreak(info, 0, 90_000, 648)).toBe(640);
    expect(getRowContinuationSkip(info, 0, 90_000)).toBe(
      rawSkips[90_000 / 20 - 1] ?? 0,
    );
    // Linear scans from index 0 would read ~9,000 elements across both calls;
    // binary search reads O(log 5000) (~13 per call).
    expect(reads).toBeLessThan(60);
  });
});
