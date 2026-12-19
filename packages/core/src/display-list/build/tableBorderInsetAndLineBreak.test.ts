import { describe, expect, test } from "bun:test";

import { toFlowBlocks } from "../../layout-bridge/convert/toFlowBlocks";
import { layoutDocument } from "../../layout-engine/index";
import { withFakeTextMeasure } from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import {
  measureParagraph,
  NO_FIELD_VALUES,
} from "../../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../../layout-engine/paragraphSpacing";
import { resolveTableSideBorderAlignment } from "../../layout-engine/tableIndentCompatibility";
import type { ParagraphBlock, TableBlock } from "../../layout-engine/types";
import { fakeDocument } from "../../layout-painter/__tests__/fakeDom";
import { testPageFields } from "../../layout-painter/__tests__/testPageFields";
import { renderTableFragment } from "../../layout-painter/renderTable";
import { toProseDoc } from "../../prosemirror/conversion/toProseDoc";
import type { Document, Table } from "../../types/document";
import type { DisplayLine, DisplayPrimitive } from "../types";
import { buildDisplayList } from "./buildDisplayList";

const paintTableBlock = (block: TableBlock) => {
  let output:
    | {
        lines: DisplayLine[];
        texts: { text: string; xPx: number }[];
        dom: HTMLElement;
        fragmentX: number;
      }
    | undefined;
  withFakeTextMeasure(() => {
    const pageSize = { w: 480, h: 640 };
    const margins = { top: 40, right: 40, bottom: 40, left: 40 };
    const measures = measureBlocks(
      resolveEffectiveParagraphSpacingTree([block]),
      pageSize.w - margins.left - margins.right,
      NO_FIELD_VALUES,
    );
    const measure = measures.at(0);
    if (measure?.kind !== "table") {
      throw new Error("Expected table measure");
    }
    const layout = layoutDocument(
      resolveEffectiveParagraphSpacingTree([block]),
      measures,
      { pageSize, margins },
    );
    const fragment = layout.pages.at(0)?.fragments.at(0);
    const page = buildDisplayList({
      layout,
      blockLookup: new Map([[String(block.id), { block, measure }]]),
    }).pages.at(0);
    if (fragment?.kind !== "table" || !page) {
      throw new Error("Expected painted table fragment");
    }
    const lines = page.primitives.filter(
      (primitive: DisplayPrimitive): primitive is DisplayLine =>
        primitive.kind === "line",
    );
    const texts = page.primitives.flatMap((primitive: DisplayPrimitive) =>
      primitive.kind === "glyphRun"
        ? [{ text: primitive.text, xPx: primitive.xPx }]
        : [],
    );
    const dom = renderTableFragment(
      fragment,
      block,
      measure,
      { ...testPageFields(), section: "body" },
      { document: fakeDocument },
    );
    output = { lines, texts, dom, fragmentX: fragment.x };
  });
  if (!output) {
    throw new Error("Expected painted table output");
  }
  return output;
};

describe("collapsed interior table cell border inset asymmetry", () => {
  const makeTwoColTable = (options: {
    bidi?: boolean;
    leftCellRightWidth: number;
    rightCellLeftWidth: number;
  }): TableBlock => ({
    kind: "table",
    id: "t-inset",
    columnWidths: [120, 120],
    ...(options.bidi ? { bidi: true } : {}),
    rows: [
      {
        id: "r0",
        cells: [
          {
            id: "c0",
            padding: { top: 0, right: 0, bottom: 0, left: 10 },
            borders: {
              right: {
                width: options.leftCellRightWidth,
                style: "solid",
                color: "#000000",
              },
            },
            blocks: [
              {
                kind: "paragraph",
                id: "p0",
                runs: [{ kind: "text", text: "Left" }],
              },
            ],
          },
          {
            id: "c1",
            padding: { top: 0, right: 0, bottom: 0, left: 10 },
            borders: {
              left:
                options.rightCellLeftWidth > 0
                  ? {
                      width: options.rightCellLeftWidth,
                      style: "solid",
                      color: "#000000",
                    }
                  : { width: 0, style: "none" },
            },
            blocks: [
              {
                kind: "paragraph",
                id: "p1",
                runs: [{ kind: "text", text: "Right" }],
              },
            ],
          },
        ],
      },
    ],
  });

  test("right cell clears only its own w:left/w:insideV width rather than the left cell's right border", () => {
    const { texts, dom, fragmentX } = paintTableBlock(
      makeTwoColTable({ leftCellRightWidth: 8, rightCellLeftWidth: 2 }),
    );
    const rightText = texts.find((entry) => entry.text === "Right");
    expect(rightText).toBeDefined();
    // Cell starts at fragmentX + 120, padLeft = 10, own left border = 2 -> 120 + 12.
    expect(rightText!.xPx).toBeCloseTo(fragmentX + 120 + 10 + 2, 3);

    const cells = dom.querySelectorAll<HTMLElement>(".layout-table-cell");
    expect(cells[1]?.style.padding).toBe("0px 0px 0px 12px");
  });

  test("right cell clears zero border inset when its own w:left is none", () => {
    const { texts, dom, fragmentX } = paintTableBlock(
      makeTwoColTable({ leftCellRightWidth: 8, rightCellLeftWidth: 0 }),
    );
    const rightText = texts.find((entry) => entry.text === "Right");
    expect(rightText).toBeDefined();
    expect(rightText!.xPx).toBeCloseTo(fragmentX + 120 + 10, 3);

    const cells = dom.querySelectorAll<HTMLElement>(".layout-table-cell");
    expect(cells[1]?.style.padding).toBe("0px 0px 0px 10px");
  });

  test("clears no collapsed interior border inset in w:bidiVisual tables", () => {
    const table: TableBlock = {
      kind: "table",
      id: "t-bidi",
      columnWidths: [120, 120],
      bidi: true,
      rows: [
        {
          id: "r0",
          cells: [
            {
              id: "c0",
              padding: { top: 0, right: 0, bottom: 0, left: 10 },
              borders: {
                left: { width: 4, style: "solid", color: "#000000" },
              },
              blocks: [
                {
                  kind: "paragraph",
                  id: "p0",
                  runs: [{ kind: "text", text: "VisualRight" }],
                },
              ],
            },
            {
              id: "c1",
              padding: { top: 0, right: 0, bottom: 0, left: 10 },
              borders: {
                right: { width: 8, style: "solid", color: "#000000" },
              },
              blocks: [
                {
                  kind: "paragraph",
                  id: "p1",
                  runs: [{ kind: "text", text: "VisualLeft" }],
                },
              ],
            },
          ],
        },
      ],
    };

    const { texts, dom, fragmentX } = paintTableBlock(table);
    const visualRight = texts.find((entry) => entry.text === "VisualRight");
    expect(visualRight).toBeDefined();
    // In bidiVisual, logical col 0 sits on the visual right at fragmentX + 120;
    // its collapsed interior left edge adds 0 border inset.
    expect(visualRight!.xPx).toBeCloseTo(fragmentX + 120 + 10, 3);

    const cells = dom.querySelectorAll<HTMLElement>(".layout-table-cell");
    expect(cells[0]?.style.padding).toBe("0px 0px 0px 10px");
  });
});

describe("compatibilityMode 15 centered simple side rules", () => {
  const convertDocTable = (
    widthType: "dxa" | "auto" | "pct",
    compatibilityMode: number,
  ): TableBlock => {
    const table: Table = {
      type: "table",
      columnWidths: [1800, 1800],
      formatting: {
        width: { type: widthType, value: widthType === "pct" ? 5000 : 3600 },
        borders: {
          left: { style: "single", size: 24, color: { rgb: "000000" } },
          right: { style: "single", size: 24, color: { rgb: "000000" } },
          insideV: { style: "single", size: 24, color: { rgb: "000000" } },
        },
      },
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              content: [
                {
                  type: "paragraph",
                  content: [
                    { type: "run", content: [{ type: "text", text: "A" }] },
                  ],
                },
              ],
            },
            {
              type: "tableCell",
              content: [
                {
                  type: "paragraph",
                  content: [
                    { type: "run", content: [{ type: "text", text: "B" }] },
                  ],
                },
              ],
            },
          ],
        },
      ],
    };
    const doc: Document = {
      package: {
        document: { content: [table] },
      },
    };
    const prose = toProseDoc(doc);
    const tableSideBorderAlignment =
      resolveTableSideBorderAlignment(compatibilityMode);
    const block = toFlowBlocks(
      prose,
      tableSideBorderAlignment === undefined
        ? undefined
        : { tableSideBorderAlignment },
    ).at(0);
    if (block?.kind !== "table") {
      throw new Error("Expected table block");
    }
    return block;
  };

  test("centers simple side rules on column grid lines for dxa and auto tables in compatibilityMode 15", () => {
    for (const widthType of ["dxa", "auto"] as const) {
      const block = convertDocTable(widthType, 15);
      expect(block.sideBorderAlignment).toBe("gridCenter");

      const { lines, dom, fragmentX } = paintTableBlock(block);
      const verticalLines = lines
        .filter((line) => Math.abs(line.x1Px - line.x2Px) < 0.01)
        .sort((a, b) => a.x1Px - b.x1Px);
      expect(verticalLines).toHaveLength(3);
      // 1800 twips = 120px per column; grid lines at fragmentX, +120, +240.
      expect(verticalLines[0]!.x1Px).toBeCloseTo(fragmentX, 3);
      expect(verticalLines[1]!.x1Px).toBeCloseTo(fragmentX + 120, 3);
      expect(verticalLines[2]!.x1Px).toBeCloseTo(fragmentX + 240, 3);

      const centeredDomRules = dom.querySelectorAll(
        ".layout-table-cell-centered-side-rule",
      );
      expect(centeredDomRules).toHaveLength(3);
    }
  });

  test("does not center side rules for pct tables or compatibilityMode 14", () => {
    const pctBlock = convertDocTable("pct", 15);
    expect(pctBlock.sideBorderAlignment).toBeUndefined();

    const mode14Block = convertDocTable("dxa", 14);
    expect(mode14Block.sideBorderAlignment).toBeUndefined();

    const { lines, fragmentX } = paintTableBlock(mode14Block);
    const verticalLines = lines
      .filter((line) => Math.abs(line.x1Px - line.x2Px) < 0.01)
      .sort((a, b) => a.x1Px - b.x1Px);
    expect(verticalLines).toHaveLength(3);
    // Inset inside the cell box rather than centered on the grid line.
    expect(verticalLines[0]!.x1Px).toBeGreaterThan(fragmentX + 1);
  });
});

describe("w:br line height and descent on lines sized by text or inline pictures", () => {
  test("does not add descent or inflate lineHeight when w:br follows an inline picture", () => {
    const imageOnly: ParagraphBlock = {
      kind: "paragraph",
      id: "img-only",
      runs: [
        {
          kind: "image",
          src: "data:image/png;base64,AA==",
          width: 80,
          height: 60,
        },
      ],
    };
    const imageWithBreak: ParagraphBlock = {
      kind: "paragraph",
      id: "img-br",
      runs: [
        {
          kind: "image",
          src: "data:image/png;base64,AA==",
          width: 80,
          height: 60,
        },
        { kind: "lineBreak" },
        { kind: "text", text: "Caption", fontSize: 10 },
      ],
    };

    withFakeTextMeasure(() => {
      const mOnly = measureParagraph(imageOnly, 300, {
        fieldValues: NO_FIELD_VALUES,
      });
      const mBreak = measureParagraph(imageWithBreak, 300, {
        fieldValues: NO_FIELD_VALUES,
      });
      expect(mOnly.lines[0]?.lineHeight).toBe(60);
      expect(mOnly.lines[0]?.descent).toBe(0);
      expect(mBreak.lines[0]?.lineHeight).toBe(60);
      expect(mBreak.lines[0]?.ascent).toBe(60);
      expect(mBreak.lines[0]?.descent).toBe(0);
    });
  });

  test("does not inflate lineHeight or descent when w:br follows small text in a larger-default paragraph", () => {
    const textOnly: ParagraphBlock = {
      kind: "paragraph",
      id: "txt-only",
      attrs: { defaultFontSize: 20 },
      runs: [{ kind: "text", text: "Small", fontSize: 8 }],
    };
    const textWithBreak: ParagraphBlock = {
      kind: "paragraph",
      id: "txt-br",
      attrs: { defaultFontSize: 20 },
      runs: [
        { kind: "text", text: "Small", fontSize: 8 },
        { kind: "lineBreak" },
        { kind: "text", text: "Next", fontSize: 8 },
      ],
    };

    withFakeTextMeasure(() => {
      const mOnly = measureParagraph(textOnly, 300, {
        fieldValues: NO_FIELD_VALUES,
      });
      const mBreak = measureParagraph(textWithBreak, 300, {
        fieldValues: NO_FIELD_VALUES,
      });
      expect(mBreak.lines[0]?.lineHeight).toBeCloseTo(
        mOnly.lines[0]!.lineHeight,
        5,
      );
      expect(mBreak.lines[0]?.descent).toBeCloseTo(mOnly.lines[0]!.descent, 5);
    });
  });
});
