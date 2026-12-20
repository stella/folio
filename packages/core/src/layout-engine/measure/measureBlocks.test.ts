import { describe, expect, test } from "bun:test";

import { pixelsToEmu } from "../../utils/units";
import { markParagraphFrameTextBox } from "../paragraphFrame";
import {
  resolveEffectiveParagraphSpacingTree,
  resolveTableSpacing,
} from "../paragraphSpacing";
import { setTextBoxGroupId } from "../textBoxGroup";
import type {
  FlowBlock,
  ImageBlock,
  ParagraphBlock,
  TableBlock,
  TextBoxBlock,
} from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import {
  measureBlock,
  measureBlocks,
  measureTableBlock,
  measureTextBoxBlock,
} from "./measureBlocks";
import { NO_FIELD_VALUES } from "./measureParagraph";
import { recordTextBoxAnchorBlockId } from "./textBoxAnchor";

const fakeMeasure = { charWidth: fixedCharWidth(5) };

const para = (id: string, text: string): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [{ kind: "text", text }],
});

const centeredMarginFloatingTable = (
  id: string,
  cellText = "cell",
): TableBlock => ({
  kind: "table",
  id,
  columnWidths: [200],
  floating: { horzAnchor: "margin", tblpXSpec: "center" },
  rows: [
    {
      id: `${id}-row`,
      cells: [{ id: `${id}-cell`, blocks: [para(`${id}-content`, cellText)] }],
    },
  ],
});

const imageBlock: ImageBlock = {
  kind: "image",
  id: "img-1",
  src: "data:image/png;base64,",
  width: 120,
  height: 40,
};

describe("measureBlock dispatch", () => {
  test("image block reports its own dimensions", () => {
    const measure = measureBlock(imageBlock, 500, NO_FIELD_VALUES);
    expect(measure.kind).toBe("image");
    if (measure.kind === "image") {
      expect(measure.width).toBe(120);
      expect(measure.height).toBe(40);
    }
  });

  test("structural breaks map to matching measure kinds", () => {
    expect(
      measureBlock({ kind: "pageBreak", id: "pb-1" }, 500, NO_FIELD_VALUES)
        .kind,
    ).toBe("pageBreak");
    expect(
      measureBlock({ kind: "columnBreak", id: "cb-1" }, 500, NO_FIELD_VALUES)
        .kind,
    ).toBe("columnBreak");
    expect(
      measureBlock({ kind: "sectionBreak", id: "sb-1" }, 500, NO_FIELD_VALUES)
        .kind,
    ).toBe("sectionBreak");
  });

  test("unknown block kind falls back to an empty paragraph measure", () => {
    const measure = measureBlock(
      { kind: "mystery" } as unknown as FlowBlock,
      500,
      NO_FIELD_VALUES,
    );
    expect(measure.kind).toBe("paragraph");
    if (measure.kind === "paragraph") {
      expect(measure.lines).toEqual([]);
      expect(measure.totalHeight).toBe(0);
    }
  });
});

describe("text box fitting", () => {
  test("measures tables as part of shape-fitted text box content", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "inner-table",
        columnWidths: [100],
        rows: [
          {
            cells: [
              {
                blocks: [para("cell-paragraph", "Cell content")],
              },
            ],
          },
        ],
      };
      const block: TextBoxBlock = {
        kind: "textBox",
        id: "box",
        width: 120,
        height: 1,
        autoFit: "shape",
        margins: { top: 2, right: 10, bottom: 2, left: 10 },
        content: [para("before", "Before"), table, para("after", "After")],
      };

      const measure = measureBlock(block, 500, NO_FIELD_VALUES);
      if (measure.kind !== "textBox") {
        throw new Error("Expected text box measure");
      }

      expect(
        measure.innerMeasures.map((innerMeasure) => innerMeasure.kind),
      ).toEqual(["paragraph", "table", "paragraph"]);
      const tableMeasure = measure.innerMeasures.at(1);
      expect(tableMeasure?.kind).toBe("table");
      if (tableMeasure?.kind !== "table") {
        return;
      }
      expect(measure.height).toBeGreaterThan(tableMeasure.totalHeight);
    }, fakeMeasure);
  });

  test("shape fitting resizes the authored height to its content", () => {
    withFakeTextMeasure(() => {
      const fixed: TextBoxBlock = {
        kind: "textBox",
        id: "fixed",
        width: 200,
        height: 1,
        margins: { top: 0, right: 0, bottom: 0, left: 0 },
        content: [para("inner", "content")],
      };
      const fittedMeasure = measureBlock(
        { ...fixed, id: "fitted", autoFit: "shape" },
        500,
        NO_FIELD_VALUES,
      );
      const fixedMeasure = measureBlock(fixed, 500, NO_FIELD_VALUES);
      const largeMeasure = measureBlock(
        { ...fixed, id: "large", height: 1_000, autoFit: "shape" },
        500,
        NO_FIELD_VALUES,
      );

      expect(fittedMeasure.kind).toBe("textBox");
      expect(fixedMeasure.kind).toBe("textBox");
      expect(largeMeasure.kind).toBe("textBox");
      if (
        fittedMeasure.kind !== "textBox" ||
        fixedMeasure.kind !== "textBox" ||
        largeMeasure.kind !== "textBox"
      ) {
        return;
      }

      expect(fittedMeasure.height).toBeGreaterThan(fixedMeasure.height);
      expect(fixedMeasure.height).toBe(1);
      expect(largeMeasure.height).toBe(fittedMeasure.height);
    }, fakeMeasure);
  });

  test("shape fitting expands no-wrap text horizontally without soft line breaks", () => {
    withFakeTextMeasure(() => {
      const measure = measureBlock(
        {
          kind: "textBox",
          id: "rtl-classification",
          width: 40,
          height: 20,
          autoFit: "shape",
          textWrap: "none",
          margins: { top: 0, right: 20, bottom: 0, left: 0 },
          content: [para("inner", "عنوان عربي")],
        },
        500,
        NO_FIELD_VALUES,
      );

      expect(measure.kind).toBe("textBox");
      if (measure.kind !== "textBox") {
        return;
      }
      expect(measure.width).toBe(70);
      const paragraph = measure.innerMeasures.at(0);
      expect(paragraph?.kind).toBe("paragraph");
      if (paragraph?.kind === "paragraph") {
        expect(paragraph.lines).toHaveLength(1);
      }
    }, fakeMeasure);
  });

  test("shape fitting includes paragraph indents in the no-wrap width", () => {
    withFakeTextMeasure(() => {
      const measure = measureBlock(
        {
          kind: "textBox",
          id: "indented-no-wrap",
          width: 40,
          autoFit: "shape",
          textWrap: "none",
          margins: { top: 0, right: 0, bottom: 0, left: 0 },
          content: [
            {
              ...para("inner", "abcdefghij"),
              attrs: { indent: { left: 100, right: 50 } },
            },
          ],
        },
        500,
        NO_FIELD_VALUES,
      );

      expect(measure.kind).toBe("textBox");
      if (measure.kind === "textBox") {
        expect(measure.width).toBe(200);
      }
    }, fakeMeasure);
  });

  test.each([undefined, "none", "normal"] as const)(
    "keeps the authored height for the %s fitting mode",
    (autoFit) => {
      withFakeTextMeasure(() => {
        const textBox: TextBoxBlock = {
          kind: "textBox",
          id: "fixed",
          width: 200,
          height: 3,
          ...(autoFit !== undefined ? { autoFit } : {}),
          content: [para("inner", "content")],
        };

        const measure = measureBlock(textBox, 500, NO_FIELD_VALUES);
        expect(measure.kind).toBe("textBox");
        if (measure.kind === "textBox") {
          expect(measure.height).toBe(3);
        }
      }, fakeMeasure);
    },
  );
});

describe("measureBlocks", () => {
  test("an instrumentation callback that throws leaves a measured block's measure in place", () => {
    withFakeTextMeasure(() => {
      const block = para(
        "throwing-callback",
        "A callback that throws never replaces this measure.",
      );
      const previous = globalThis.__folioLayoutInstrumentation;
      const errors: string[] = [];
      const outcomes: string[] = [];
      try {
        globalThis.__folioLayoutInstrumentation = {
          onMeasureBlock: () => {
            throw new Error("callback failed");
          },
          onMeasureBlockError: ({ message }) => errors.push(message),
        };
        // The callback's error surfaces as its own, not as a failed measure.
        expect(() =>
          measureBlocks(
            resolveEffectiveParagraphSpacingTree([block]),
            500,
            NO_FIELD_VALUES,
          ),
        ).toThrow("callback failed");
        expect(errors).toEqual([]);

        // The block kept the measure taken before the callback threw: the
        // next pass reuses it instead of measuring the block again.
        globalThis.__folioLayoutInstrumentation = {
          onMeasureBlock: () => outcomes.push("measured"),
          onReuseMeasure: () => outcomes.push("reused"),
          onMeasureBlockError: ({ message }) => errors.push(message),
        };
        const [measure] = measureBlocks(
          resolveEffectiveParagraphSpacingTree([block]),
          500,
          NO_FIELD_VALUES,
        );
        expect(outcomes).toEqual(["reused"]);
        expect(errors).toEqual([]);
        expect(measure?.kind).toBe("paragraph");
        if (measure?.kind === "paragraph")
          expect(measure.lines.length).toBeGreaterThan(0);
      } finally {
        globalThis.__folioLayoutInstrumentation = previous;
      }
    }, fakeMeasure);
  });

  test("returns exactly one measure per input block", () => {
    withFakeTextMeasure(() => {
      const blocks: FlowBlock[] = [
        imageBlock,
        { kind: "pageBreak", id: "pb-1" },
        imageBlock,
      ];
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        500,
        NO_FIELD_VALUES,
      );
      expect(measures).toHaveLength(blocks.length);
      expect(measures.map((m) => m.kind)).toEqual([
        "image",
        "pageBreak",
        "image",
      ]);
    }, fakeMeasure);
  });

  test("wraps from a page-centered floating table translated into content coordinates", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "page-centered-table",
        columnWidths: [200],
        floating: { horzAnchor: "page", tblpXSpec: "center" },
        rows: [
          {
            id: "row",
            cells: [{ id: "cell", blocks: [para("cell", "cell")] }],
          },
        ],
      };
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([table, para("body", "body")]),
        600,
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 800,
          pageHeight: 1_000,
          marginLeft: 40,
          marginRight: 160,
          marginBottom: 40,
        },
      );
      const bodyMeasure = measures.at(1);
      if (bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }

      expect(bodyMeasure.lines.at(0)?.leftOffset).toBeUndefined();
      expect(bodyMeasure.lines.at(0)?.rightOffset).toBe(352);
    }, fakeMeasure);
  });

  test.each([367, 311])(
    "wraps body text on the left of a right-aligned text-anchored table whose exclusion crosses the midpoint (%ipx)",
    (tableWidth) => {
      withFakeTextMeasure(() => {
        const dist = 9;
        const table: TableBlock = {
          kind: "table",
          id: `wide-right-table-${tableWidth}`,
          columnWidths: [tableWidth],
          floating: {
            horzAnchor: "text",
            vertAnchor: "text",
            tblpXSpec: "right",
            tblpY: 1,
            leftFromText: dist,
            rightFromText: dist,
          },
          rows: [
            {
              id: "row",
              cells: [{ id: "cell", blocks: [para("cell", "cell")] }],
            },
          ],
        };
        const contentWidth = 624;
        const body = para("body", "word ".repeat(30).trim());
        const measures = measureBlocks(
          resolveEffectiveParagraphSpacingTree([table, body]),
          contentWidth,
          NO_FIELD_VALUES,
          96,
          {
            pageWidth: 816,
            pageHeight: 1_056,
            marginLeft: 96,
            marginRight: 96,
            marginBottom: 96,
          },
        );
        const bodyMeasure = measures.at(1);
        if (bodyMeasure?.kind !== "paragraph") {
          throw new Error("Expected paragraph measure");
        }

        const firstLine = bodyMeasure.lines.at(0);
        expect(firstLine?.floatSkipBefore).toBeUndefined();
        expect(firstLine?.leftOffset).toBeUndefined();
        expect(firstLine?.rightOffset).toBe(tableWidth + dist);
      }, fakeMeasure);
    },
  );

  test("wraps from the physically clamped position of a page-anchored floating table", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "page-clamped-table",
        columnWidths: [200],
        floating: { horzAnchor: "page", tblpX: 760 },
        rows: [
          {
            id: "row",
            cells: [{ id: "cell", blocks: [para("cell", "cell")] }],
          },
        ],
      };
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([table, para("body", "body")]),
        600,
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 800,
          pageHeight: 1_000,
          marginLeft: 40,
          marginRight: 160,
          marginBottom: 40,
        },
      );
      const bodyMeasure = measures.at(1);
      if (bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }

      expect(bodyMeasure.lines.at(0)?.rightOffset).toBe(52);
    }, fakeMeasure);
  });

  test("wraps from a text-anchored floating table in the active column frame", () => {
    withFakeTextMeasure(() => {
      const table = centeredMarginFloatingTable("text-frame-float");
      table.floating = { horzAnchor: "text", tblpX: 10 };
      const blocks: FlowBlock[] = [
        { kind: "columnBreak", id: "second-column" },
        table,
        para("body", "body"),
      ];
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        350,
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: [100, 550, 550],
          columnIndex: [0, 1, 1],
          columnCount: 2,
        },
      );
      const bodyMeasure = measures.at(2);
      if (bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }

      expect(bodyMeasure.lines.at(0)?.leftOffset).toBe(222);
    }, fakeMeasure);
  });

  test("does not carry a column-local text-anchor reduction into the next column", () => {
    withFakeTextMeasure(() => {
      const table = centeredMarginFloatingTable("first-column-text-float");
      table.floating = { horzAnchor: "text", tblpX: 10 };
      const blocks: FlowBlock[] = [
        table,
        para("first-body", "body"),
        { kind: "columnBreak", id: "second-column" },
        para("second-body", "body"),
      ];
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        350,
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: [100, 100, 100, 550],
          columnIndex: [0, 0, 0, 1],
          columnCount: 2,
        },
      );
      const firstBody = measures.at(1);
      const secondBody = measures.at(3);
      if (firstBody?.kind !== "paragraph" || secondBody?.kind !== "paragraph") {
        throw new Error("Expected paragraph measures");
      }

      expect(firstBody.lines.at(0)?.leftOffset).toBe(222);
      expect(secondBody.lines.at(0)?.leftOffset).toBeUndefined();
      expect(secondBody.lines.at(0)?.rightOffset).toBeUndefined();
    }, fakeMeasure);
  });

  test("keeps a text-relative table Y offset tied to its anchor cursor", () => {
    withFakeTextMeasure(() => {
      const table = centeredMarginFloatingTable("text-vertical-float");
      table.floating = {
        horzAnchor: "text",
        vertAnchor: "text",
        tblpX: 10,
        tblpY: 10,
      };
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([
          para("long-prefix", "x".repeat(500)),
          table,
          para("body", "body"),
        ]),
        350,
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: 100,
          columnIndex: 0,
          columnCount: 1,
        },
      );
      const bodyMeasure = measures.at(2);
      if (bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }

      expect(bodyMeasure.lines.at(0)?.leftOffset).toBe(222);
    }, fakeMeasure);
  });

  test("projects an over-wide text-anchored table into the next column", () => {
    withFakeTextMeasure(() => {
      const table = centeredMarginFloatingTable("over-wide-text-float");
      table.columnWidths = [500];
      table.floating = { horzAnchor: "text", tblpX: 10 };
      const blocks: FlowBlock[] = [
        table,
        { kind: "columnBreak", id: "second-column" },
        para("second-body", "body"),
      ];
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        350,
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: [100, 100, 550],
          columnIndex: [0, 0, 1],
          columnCount: 2,
        },
      );
      const secondBody = measures.at(2);
      if (secondBody?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }

      expect(secondBody.lines.at(0)?.leftOffset).toBe(72);
    }, fakeMeasure);
  });

  test("reprojects one margin-anchored floating table across an explicit column break", () => {
    withFakeTextMeasure(() => {
      const blocks: FlowBlock[] = [
        centeredMarginFloatingTable("shared-float"),
        para("first-body", "body"),
        { kind: "columnBreak", id: "column-break" },
        para("second-body", "body"),
      ];
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        [350, 350, 350, 350],
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: [100, 100, 100, 550],
          columnIndex: [0, 0, 0, 1],
          columnCount: 2,
        },
      );
      const firstBody = measures.at(1);
      const secondBody = measures.at(3);
      if (firstBody?.kind !== "paragraph" || secondBody?.kind !== "paragraph") {
        throw new Error("Expected paragraph measures");
      }

      expect(firstBody.lines.at(0)?.rightOffset).toBe(62);
      expect(secondBody.lines.at(0)?.leftOffset).toBe(62);
    }, fakeMeasure);
  });

  test("drops an active floating table when a column break leaves the final column", () => {
    withFakeTextMeasure(() => {
      const blocks: FlowBlock[] = [
        { kind: "columnBreak", id: "enter-second-column" },
        centeredMarginFloatingTable("second-column-float"),
        para("second-column-body", "body"),
        { kind: "columnBreak", id: "leave-second-column" },
        para("next-page-body", "body"),
      ];
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        350,
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: [100, 550, 550, 550, 100],
          columnIndex: [0, 1, 1, 1, 0],
          columnCount: 2,
        },
      );
      const samePageBody = measures.at(2);
      const nextPageBody = measures.at(4);
      if (
        samePageBody?.kind !== "paragraph" ||
        nextPageBody?.kind !== "paragraph"
      ) {
        throw new Error("Expected paragraph measures");
      }

      expect(samePageBody.lines.at(0)?.leftOffset).toBe(62);
      expect(nextPageBody.lines.at(0)?.leftOffset).toBeUndefined();
      expect(nextPageBody.lines.at(0)?.rightOffset).toBeUndefined();
    }, fakeMeasure);
  });

  test("drops an active floating table at a paginated section break", () => {
    withFakeTextMeasure(() => {
      const blocks: FlowBlock[] = [
        centeredMarginFloatingTable("section-float"),
        { kind: "sectionBreak", id: "next-page-section", type: "nextPage" },
        para("next-section-body", "body"),
      ];
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        350,
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: [100, 100, 550],
          columnIndex: 0,
          columnCount: 2,
        },
      );
      const bodyMeasure = measures.at(2);
      if (bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }

      expect(bodyMeasure.lines.at(0)?.leftOffset).toBeUndefined();
      expect(bodyMeasure.lines.at(0)?.rightOffset).toBeUndefined();
    }, fakeMeasure);
  });

  test("drops an active floating table at an explicit page break", () => {
    withFakeTextMeasure(() => {
      const blocks: FlowBlock[] = [
        centeredMarginFloatingTable("page-float"),
        { kind: "pageBreak", id: "page-break" },
        para("next-page-body", "body"),
      ];
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        350,
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: [100, 100, 550],
          columnIndex: 0,
          columnCount: 2,
        },
      );
      const bodyMeasure = measures.at(2);
      if (bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }

      expect(bodyMeasure.lines.at(0)?.leftOffset).toBeUndefined();
      expect(bodyMeasure.lines.at(0)?.rightOffset).toBeUndefined();
    }, fakeMeasure);
  });

  test("preserves and reprojects an active floating table across a continuous section", () => {
    withFakeTextMeasure(() => {
      const blocks: FlowBlock[] = [
        centeredMarginFloatingTable("continuous-float"),
        { kind: "sectionBreak", id: "continuous-section", type: "continuous" },
        para("continuous-body", "body"),
      ];
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        350,
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: [100, 100, 550],
          columnIndex: 0,
          columnCount: 2,
        },
      );
      const bodyMeasure = measures.at(2);
      if (bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }

      expect(bodyMeasure.lines.at(0)?.leftOffset).toBe(62);
    }, fakeMeasure);
  });

  test("projects a margin table from the outgoing physical top across a continuous margin change", () => {
    withFakeTextMeasure(() => {
      const table = centeredMarginFloatingTable("outgoing-margin-float");
      table.floating = {
        horzAnchor: "margin",
        vertAnchor: "margin",
        tblpXSpec: "center",
        tblpY: 0,
      };
      const blocks: FlowBlock[] = [
        table,
        { kind: "sectionBreak", id: "margin-change", type: "continuous" },
        para("shared-page-body", "body"),
      ];
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        600,
        NO_FIELD_VALUES,
        [40, 40, 200],
        {
          pageWidth: 800,
          pageHeight: 1_000,
          marginLeft: 40,
          marginRight: 160,
          marginBottom: 40,
          contentLeft: 40,
          physicalPage: {
            pageWidth: 800,
            pageHeight: 1_000,
            marginTop: [40, 40, 40],
            marginLeft: 40,
            marginRight: 160,
            marginBottom: 40,
          },
          columnIndex: 0,
          columnCount: 1,
        },
      );
      const bodyMeasure = measures.at(2);
      if (bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }

      expect(bodyMeasure.lines.at(0)?.leftOffset).toBe(412);
    }, fakeMeasure);
  });

  test("starts a continuous section below the tallest explicit column with an active float", () => {
    withFakeTextMeasure(() => {
      const blocks: FlowBlock[] = [
        centeredMarginFloatingTable("column-region-float", "x".repeat(120)),
        para("tall-first-column", "x".repeat(500)),
        { kind: "columnBreak", id: "unequal-column-break" },
        para("short-second-column", "body"),
        {
          kind: "sectionBreak",
          id: "continuous-after-columns",
          type: "continuous",
        },
        para("continuous-body", "body"),
      ];
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        [350, 350, 350, 350, 350, 800],
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: [100, 100, 100, 550, 550, 100],
          columnIndex: [0, 0, 0, 1, 1, 0],
          columnCount: [2, 2, 2, 2, 2, 1],
        },
      );
      const firstColumn = measures.at(1);
      const secondColumn = measures.at(3);
      const continuousBody = measures.at(5);
      if (
        firstColumn?.kind !== "paragraph" ||
        secondColumn?.kind !== "paragraph" ||
        continuousBody?.kind !== "paragraph"
      ) {
        throw new Error("Expected paragraph measures");
      }

      expect(firstColumn.totalHeight).toBeGreaterThan(secondColumn.totalHeight);
      expect(continuousBody.lines.at(0)?.leftOffset).toBeUndefined();
      expect(continuousBody.lines.at(0)?.rightOffset).toBeUndefined();
    }, fakeMeasure);
  });

  test("does not widen lines for a floating table wholly outside the active column", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "outside-column",
        columnWidths: [200],
        floating: { horzAnchor: "margin", tblpXSpec: "left" },
        rows: [
          {
            id: "row",
            cells: [{ id: "cell", blocks: [para("cell", "cell")] }],
          },
        ],
      };
      const body = para("body", "x".repeat(100));
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([table, body]),
        [350, 350],
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: [550, 550],
        },
      );
      const bodyMeasure = measures.at(1);
      if (bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }

      expect(bodyMeasure.lines).toHaveLength(2);
      expect(bodyMeasure.lines.at(0)?.leftOffset).toBeUndefined();
      expect(bodyMeasure.lines.at(0)?.rightOffset).toBeUndefined();
    }, fakeMeasure);
  });

  test("clears below a floating table that covers the active column", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "full-column-cover",
        columnWidths: [400],
        floating: { horzAnchor: "margin", tblpXSpec: "left" },
        rows: [
          {
            id: "row",
            cells: [{ id: "cell", blocks: [para("cell", "cell")] }],
          },
        ],
      };
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([table, para("body", "body")]),
        [350, 350],
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: [100, 100],
        },
      );
      const tableMeasure = measures.at(0);
      const bodyMeasure = measures.at(1);
      if (tableMeasure?.kind !== "table" || bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected table and paragraph measures");
      }

      expect(bodyMeasure.lines.at(0)?.floatSkipBefore).toBe(
        tableMeasure.totalHeight,
      );
      expect(bodyMeasure.lines.at(0)?.leftOffset).toBeUndefined();
    }, fakeMeasure);
  });

  test("keeps an empty paragraph at its flow position beside a full-column float", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "empty-paragraph-float",
        columnWidths: [400],
        floating: { horzAnchor: "margin", tblpXSpec: "left" },
        rows: [
          {
            id: "row",
            cells: [{ id: "cell", blocks: [para("cell", "cell")] }],
          },
        ],
      };
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([table, para("mark-only", "")]),
        [350, 350],
        NO_FIELD_VALUES,
        0,
        {
          pageWidth: 1_000,
          pageHeight: 1_000,
          marginLeft: 100,
          marginRight: 100,
          marginBottom: 40,
          contentLeft: [100, 100],
        },
      );
      const empty = measures.at(1);
      if (empty?.kind !== "paragraph") {
        throw new Error("Expected empty paragraph measure");
      }

      expect(empty.lines.at(0)?.lineHeight).toBeGreaterThan(0);
      expect(empty.lines.at(0)?.floatSkipBefore).toBeUndefined();
    }, fakeMeasure);
  });

  test("clears an empty paragraph below a full-width floating table with negative tblpY", () => {
    withFakeTextMeasure(() => {
      const marginTop = 96;
      const tableHeight = 48;
      const protrusion = 7.56;
      const table: TableBlock = {
        kind: "table",
        id: "full-width-negative-y-float",
        columnWidths: [624],
        floating: { horzAnchor: "margin", tblpY: protrusion - tableHeight },
        rows: [
          {
            id: "row",
            height: tableHeight,
            heightRule: "exact",
            cells: [
              {
                id: "cell",
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                blocks: [para("cell", "header")],
              },
            ],
          },
        ],
      };
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([
          table,
          para("blank", ""),
          para("body", "body"),
        ]),
        624,
        NO_FIELD_VALUES,
        marginTop,
        {
          pageWidth: 816,
          pageHeight: 1_056,
          marginLeft: 96,
          marginRight: 96,
          marginBottom: 96,
          contentLeft: 96,
        },
      );
      const empty = measures.at(1);
      const body = measures.at(2);
      if (empty?.kind !== "paragraph" || body?.kind !== "paragraph") {
        throw new Error("Expected paragraph measures");
      }

      const emptyLineHeight = empty.lines.at(0)?.lineHeight ?? 0;
      expect(emptyLineHeight).toBeGreaterThan(0);
      expect(empty.lines.at(0)?.floatSkipBefore).toBeCloseTo(protrusion, 5);
      expect(empty.totalHeight).toBeCloseTo(emptyLineHeight + protrusion, 5);
      expect(body.lines.at(0)?.floatSkipBefore).toBeUndefined();
      expect(body.lines.at(0)?.leftOffset).toBeUndefined();
    }, fakeMeasure);
  });

  test("keeps paragraph-anchored bands from one textbox group active together", () => {
    withFakeTextMeasure(() => {
      const firstBand: TextBoxBlock = {
        kind: "textBox",
        id: "first-band",
        width: 300,
        height: 30,
        content: [],
        wrapType: "topAndBottom",
        position: { vertical: { relativeTo: "paragraph", posOffset: 0 } },
      };
      const secondBand: TextBoxBlock = {
        ...firstBand,
        id: "second-band",
        position: { vertical: { relativeTo: "paragraph", posOffset: 285_750 } },
      };
      setTextBoxGroupId(firstBand, "host-paragraph");
      setTextBoxGroupId(secondBand, "host-paragraph");

      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([
          firstBand,
          secondBand,
          para("after", "after"),
        ]),
        600,
        NO_FIELD_VALUES,
      );
      const paragraphMeasure = measures.at(2);
      if (paragraphMeasure?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }

      expect(paragraphMeasure.lines.at(0)?.floatSkipBefore).toBeCloseTo(60, 5);
    }, fakeMeasure);
  });

  test.each(["host", 0, 42])(
    "positions a paragraph-relative band from the top of its anchor paragraph (%s)",
    (hostId) => {
      withFakeTextMeasure(() => {
        const probe = measureBlock(
          para("probe", "probe"),
          600,
          NO_FIELD_VALUES,
        );
        if (probe.kind !== "paragraph") {
          throw new Error("Expected paragraph measure");
        }
        const line = probe.totalHeight;
        // The band starts two lines below the top of its one-line anchor
        // paragraph and is three lines tall.
        const band: TextBoxBlock = {
          kind: "textBox",
          id: "band",
          width: 300,
          height: 3 * line,
          content: [],
          wrapType: "topAndBottom",
          position: {
            vertical: {
              relativeTo: "paragraph",
              posOffset: pixelsToEmu(2 * line),
            },
          },
        };
        recordTextBoxAnchorBlockId(band, hostId);

        const measures = measureBlocks(
          resolveEffectiveParagraphSpacingTree([
            para("lead-1", "lead"),
            para("lead-2", "lead"),
            para("lead-3", "lead"),
            { ...para("host", "host"), id: hostId },
            band,
            para("above", "above"),
            para("overlaps", "overlaps"),
            para("below", "below"),
          ]),
          600,
          NO_FIELD_VALUES,
        );
        const skips = [5, 6, 7].map((index) => {
          const measure = measures.at(index);
          if (measure?.kind !== "paragraph") {
            throw new Error("Expected paragraph measure");
          }
          return measure.lines.at(0)?.floatSkipBefore ?? 0;
        });

        // The line ending where the band starts keeps its place; the next one
        // moves below the band, and the flow continues from there.
        expect(skips[0]).toBe(0);
        expect(skips[1]).toBeCloseTo(3 * line, 0);
        expect(skips[2]).toBe(0);
      }, fakeMeasure);
    },
  );

  test("keeps a page-pinned band in the page frame beside a paragraph-relative box", () => {
    withFakeTextMeasure(() => {
      const probe = measureBlock(para("probe", "probe"), 600, NO_FIELD_VALUES);
      if (probe.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }
      const line = probe.totalHeight;
      // The host holds a band pinned to the top of the text margin, which the
      // leading paragraphs already clear, and owns a paragraph-relative box
      // far below it.
      const host: ParagraphBlock = {
        kind: "paragraph",
        id: "host",
        runs: [
          { kind: "text", text: "host" },
          {
            kind: "image",
            src: "data:image/png;base64,",
            width: 300,
            height: 2 * line,
            displayMode: "block",
            wrapType: "topAndBottom",
            position: { vertical: { relativeTo: "margin", posOffset: 0 } },
          },
        ],
      };
      const box: TextBoxBlock = {
        kind: "textBox",
        id: "box",
        width: 300,
        height: line,
        content: [],
        wrapType: "topAndBottom",
        position: {
          vertical: {
            relativeTo: "paragraph",
            posOffset: pixelsToEmu(20 * line),
          },
        },
      };
      Reflect.set(box, Symbol.for("stll.textBoxAnchorBlockId"), "host");

      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([
          ...Array.from({ length: 4 }, (_, index) =>
            para(`lead-${index}`, "lead"),
          ),
          host,
          box,
        ]),
        600,
        NO_FIELD_VALUES,
        96,
        {
          pageWidth: 792,
          pageHeight: 1_056,
          marginLeft: 96,
          marginRight: 96,
          marginBottom: 96,
        },
      );
      const hostMeasure = measures.at(4);
      if (hostMeasure?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }

      expect(
        hostMeasure.lines.map((measured) => measured.floatSkipBefore ?? 0),
      ).toEqual(hostMeasure.lines.map(() => 0));
    }, fakeMeasure);
  });

  test("moves an empty paragraph mark below a full-width band it overlaps", () => {
    withFakeTextMeasure(() => {
      const probe = measureBlock(para("probe", "probe"), 600, NO_FIELD_VALUES);
      if (probe.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }
      const line = probe.totalHeight;
      const band: TextBoxBlock = {
        kind: "textBox",
        id: "band",
        width: 300,
        height: 3 * line,
        content: [],
        wrapType: "topAndBottom",
        position: {
          vertical: { relativeTo: "paragraph", posOffset: pixelsToEmu(line) },
        },
      };
      Reflect.set(band, Symbol.for("stll.textBoxAnchorBlockId"), "host");

      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([
          para("host", "host"),
          band,
          para("mark", ""),
          para("after", "after"),
        ]),
        600,
        NO_FIELD_VALUES,
      );
      const mark = measures.at(2);
      const after = measures.at(3);
      if (mark?.kind !== "paragraph" || after?.kind !== "paragraph") {
        throw new Error("Expected paragraph measures");
      }

      expect(mark.lines.at(0)?.floatSkipBefore).toBeCloseTo(3 * line, 0);
      expect(mark.totalHeight).toBeGreaterThan(3 * line);
      expect(after.lines.at(0)?.floatSkipBefore).toBeUndefined();
    }, fakeMeasure);
  });

  test("wraps a paragraph-relative side text box from the top of its anchor paragraph", () => {
    withFakeTextMeasure(() => {
      const probe = measureBlock(para("probe", "probe"), 600, NO_FIELD_VALUES);
      if (probe.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }
      const line = probe.totalHeight;
      const box: TextBoxBlock = {
        kind: "textBox",
        id: "side-box",
        width: 200,
        height: 2 * line,
        content: [],
        wrapType: "square",
        wrapText: "bothSides",
        position: {
          horizontal: { relativeTo: "column", posOffset: 0 },
          vertical: { relativeTo: "paragraph", posOffset: 0 },
        },
      };
      Reflect.set(box, Symbol.for("stll.textBoxAnchorBlockId"), "host");

      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([
          para("lead", "lead"),
          para("host", "host"),
          box,
          para("beside", "beside"),
          para("below", "below"),
        ]),
        600,
        NO_FIELD_VALUES,
      );
      const offsets = [1, 3, 4].map((index) => {
        const measure = measures.at(index);
        if (measure?.kind !== "paragraph") {
          throw new Error("Expected paragraph measure");
        }
        return measure.lines.at(0)?.leftOffset ?? 0;
      });

      // The box's two lines of height cover its anchor paragraph's line and
      // the next one; the line after that has the full width again.
      expect(offsets[0]).toBeGreaterThan(200);
      expect(offsets[1]).toBeGreaterThan(200);
      expect(offsets[2]).toBe(0);
    }, fakeMeasure);
  });

  test("reserves positioned top-and-bottom image bands without inline image height", () => {
    withFakeTextMeasure(() => {
      const anchor: ParagraphBlock = {
        kind: "paragraph",
        id: "image-band-anchor",
        attrs: { suppressEmptyParagraph: true },
        runs: [
          {
            kind: "image",
            src: "data:image/png;base64,",
            width: 300,
            height: 60,
            displayMode: "block",
            wrapType: "topAndBottom",
            position: {
              vertical: { relativeTo: "page", posOffset: pixelsToEmu(120) },
            },
          },
        ],
      };

      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([anchor, para("after", "after")]),
        600,
        NO_FIELD_VALUES,
        96,
        {
          pageWidth: 792,
          pageHeight: 1_056,
          marginLeft: 96,
          marginRight: 96,
          marginBottom: 96,
        },
      );
      const anchorMeasure = measures.at(0);
      const afterMeasure = measures.at(1);
      if (
        anchorMeasure?.kind !== "paragraph" ||
        afterMeasure?.kind !== "paragraph"
      ) {
        throw new Error("Expected paragraph measures");
      }
      expect(anchorMeasure.totalHeight).toBeLessThan(60);
      expect(afterMeasure.lines.at(0)?.floatSkipBefore).toBeGreaterThan(0);
    }, fakeMeasure);
  });

  test("reserves a paragraph frame set before measuring body text", () => {
    withFakeTextMeasure(() => {
      const frame = (id: string, x: number): TextBoxBlock => ({
        kind: "textBox",
        id,
        width: 300,
        height: 100,
        content: [],
        displayMode: "float",
        wrapType: "square",
        wrapText: "bothSides",
        position: {
          horizontal: { relativeTo: "page", posOffset: pixelsToEmu(x) },
          vertical: { relativeTo: "page", posOffset: pixelsToEmu(136) },
        },
      });
      const left = frame("left-frame", 96);
      const right = frame("right-frame", 396);
      markParagraphFrameTextBox(left);
      markParagraphFrameTextBox(right);
      setTextBoxGroupId(left, "frame-set");
      setTextBoxGroupId(right, "frame-set");

      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([
          left,
          right,
          para("body", "body"),
        ]),
        600,
        NO_FIELD_VALUES,
        96,
        {
          pageWidth: 792,
          pageHeight: 1_056,
          marginLeft: 96,
          marginRight: 96,
          marginBottom: 96,
        },
      );
      const bodyMeasure = measures.at(2);
      if (bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected body paragraph measure");
      }

      expect(bodyMeasure.lines.at(0)?.floatSkipBefore).toBeCloseTo(140, 5);
    }, fakeMeasure);
  });

  test("wraps beside a single paragraph frame", () => {
    withFakeTextMeasure(() => {
      const frame: TextBoxBlock = {
        kind: "textBox",
        id: "single-frame",
        width: 300,
        height: 100,
        content: [],
        displayMode: "float",
        wrapType: "square",
        wrapText: "bothSides",
        position: {
          horizontal: { relativeTo: "page", posOffset: pixelsToEmu(96) },
          vertical: { relativeTo: "page", posOffset: pixelsToEmu(136) },
        },
      };
      markParagraphFrameTextBox(frame);
      setTextBoxGroupId(frame, "single-frame-set");

      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([frame, para("body", "body")]),
        600,
        NO_FIELD_VALUES,
        96,
        {
          pageWidth: 792,
          pageHeight: 1_056,
          marginLeft: 96,
          marginRight: 96,
          marginBottom: 96,
        },
      );
      const bodyMeasure = measures.at(1);
      if (bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected body paragraph measure");
      }

      expect(bodyMeasure.lines.at(0)?.floatSkipBefore).toBeUndefined();
    }, fakeMeasure);
  });

  test("fits an omitted-width paragraph frame to its longest unwrapped line", () => {
    withFakeTextMeasure(() => {
      const frame: TextBoxBlock = {
        kind: "textBox",
        id: "intrinsic-frame",
        width: 0,
        widthMode: "intrinsic",
        autoFit: "shape",
        textWrap: "none",
        margins: { top: 0, right: 0, bottom: 0, left: 0 },
        content: [para("short", "short"), para("long", "longest line")],
        displayMode: "float",
        wrapType: "square",
        position: { horizontal: { relativeTo: "margin", align: "right" } },
      };
      markParagraphFrameTextBox(frame);

      const measure = measureTextBoxBlock(frame, NO_FIELD_VALUES);

      expect(measure.width).toBe(60);
    }, fakeMeasure);
  });

  test("clears a full-width table below a square-wrapped text box", () => {
    withFakeTextMeasure(() => {
      const textBox: TextBoxBlock = {
        kind: "textBox",
        id: "square-box",
        width: 300,
        height: 100,
        content: [],
        wrapType: "square",
        wrapText: "bothSides",
        position: {
          horizontal: { relativeTo: "page", posOffset: pixelsToEmu(96) },
          vertical: { relativeTo: "page", posOffset: pixelsToEmu(96) },
        },
      };
      const table: TableBlock = {
        kind: "table",
        id: "body-table",
        columnWidths: [600],
        rows: [
          {
            id: "row",
            height: 40,
            cells: [{ id: "cell", blocks: [para("cell-content", "content")] }],
          },
        ],
      };

      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([textBox, table]),
        600,
        NO_FIELD_VALUES,
        96,
        {
          pageWidth: 792,
          pageHeight: 1_056,
          marginLeft: 96,
          marginRight: 96,
          marginBottom: 96,
        },
      );
      const tableMeasure = measures.at(1);
      if (tableMeasure?.kind !== "table") {
        throw new Error("Expected table measure");
      }

      expect(tableMeasure.bandSkipBefore).toBe(100);
    }, fakeMeasure);
  });

  test("uses the anchor section width for positioned text-box exclusion", () => {
    withFakeTextMeasure(() => {
      const textBox: TextBoxBlock = {
        kind: "textBox",
        id: "outside-narrow-section",
        width: 140,
        height: 126,
        content: [],
        wrapType: "square",
        wrapText: "bothSides",
        position: {
          horizontal: { relativeTo: "page", posOffset: pixelsToEmu(440) },
          vertical: { relativeTo: "paragraph", posOffset: 0 },
        },
      };
      const blocks: FlowBlock[] = [
        para("wide-section", "wide"),
        textBox,
        para("narrow-section", "narrow body"),
      ];

      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        [720, 160, 160],
        NO_FIELD_VALUES,
        [40, 40, 40],
        {
          pageWidth: [800, 800, 800],
          pageHeight: [1_000, 1_000, 1_000],
          marginLeft: [40, 40, 40],
          marginRight: [40, 600, 600],
          marginBottom: [40, 40, 40],
        },
      );
      const bodyMeasure = measures.at(2);
      if (bodyMeasure?.kind !== "paragraph") {
        throw new Error("Expected body paragraph measure");
      }

      expect(bodyMeasure.lines.at(0)?.floatSkipBefore).toBeUndefined();
      expect(bodyMeasure.lines.at(0)?.leftOffset).toBeUndefined();
      expect(bodyMeasure.lines.at(0)?.rightOffset).toBeUndefined();
    }, fakeMeasure);
  });

  test.each([
    {
      name: "column-relative left-aligned",
      horizontal: { relativeTo: "column" as const, posOffset: 0 },
      expectedLeftOffset: 112,
      expectedRightOffset: undefined,
    },
    {
      name: "column-relative right-aligned",
      horizontal: { relativeTo: "column" as const, align: "right" as const },
      expectedLeftOffset: undefined,
      expectedRightOffset: 112,
    },
    {
      name: "horizontally implicit",
      horizontal: undefined,
      expectedLeftOffset: 112,
      expectedRightOffset: undefined,
    },
  ])(
    "wraps from a $name text box in the active column frame",
    ({ horizontal, expectedLeftOffset, expectedRightOffset }) => {
      withFakeTextMeasure(() => {
        const textBox: TextBoxBlock = {
          kind: "textBox",
          id: "second-column-box",
          width: 100,
          height: 100,
          content: [],
          wrapType: "square",
          wrapText: "bothSides",
          position: {
            ...(horizontal ? { horizontal } : {}),
            vertical: { relativeTo: "paragraph", posOffset: 0 },
          },
        };
        const blocks: FlowBlock[] = [
          { kind: "columnBreak", id: "second-column" },
          textBox,
          para("body", "body"),
        ];

        const measures = measureBlocks(
          resolveEffectiveParagraphSpacingTree(blocks),
          [200, 300, 300],
          NO_FIELD_VALUES,
          0,
          {
            pageWidth: 1_000,
            pageHeight: 1_000,
            marginLeft: 100,
            marginRight: 100,
            marginBottom: 40,
            contentLeft: [100, 350, 350],
            columnIndex: [0, 1, 1],
            columnCount: 2,
          },
        );
        const bodyMeasure = measures.at(2);
        if (bodyMeasure?.kind !== "paragraph") {
          throw new Error("Expected paragraph measure");
        }

        expect(bodyMeasure.lines.at(0)?.leftOffset).toBe(expectedLeftOffset);
        expect(bodyMeasure.lines.at(0)?.rightOffset).toBe(expectedRightOffset);
      }, fakeMeasure);
    },
  );

  test("drops an active band at a section break whose omitted type defaults to nextPage", () => {
    withFakeTextMeasure(() => {
      const band: TextBoxBlock = {
        kind: "textBox",
        id: "band",
        width: 300,
        height: 120,
        content: [],
        wrapType: "topAndBottom",
        position: { vertical: { relativeTo: "paragraph", posOffset: 285_750 } },
      };
      const blocks: FlowBlock[] = [
        band,
        para("before", "before"),
        { kind: "sectionBreak", id: "section" },
        para("after", "after"),
      ];

      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree(blocks),
        600,
        NO_FIELD_VALUES,
      );
      const afterMeasure = measures.at(3);
      if (afterMeasure?.kind !== "paragraph") {
        throw new Error("Expected paragraph after section break");
      }

      expect(afterMeasure.lines.at(0)?.floatSkipBefore).toBeUndefined();
    }, fakeMeasure);
  });

  test("per-block content widths are honoured for parallel arrays", () => {
    withFakeTextMeasure(() => {
      const paragraph: ParagraphBlock = {
        kind: "paragraph",
        id: "p-1",
        runs: [{ kind: "text", text: "hello world" }],
      };
      const measures = measureBlocks(
        resolveEffectiveParagraphSpacingTree([paragraph, paragraph]),
        [500, 300],
        NO_FIELD_VALUES,
      );
      expect(measures).toHaveLength(2);
      // Both inputs are paragraphs measured against different widths; the
      // dispatch still produces a measure for each block.
      expect(measures.every((m) => m.kind === "paragraph")).toBe(true);
    }, fakeMeasure);
  });
});

describe("measureTableBlock row height", () => {
  test("stacks the effective spacing of contextual-spacing paragraphs in a cell", () => {
    withFakeTextMeasure(() => {
      const cellParagraph = (
        id: string,
        contextualSpacing: boolean,
      ): ParagraphBlock => ({
        kind: "paragraph",
        id,
        runs: [{ kind: "text", text: id }],
        attrs: {
          styleId: "ListParagraph",
          contextualSpacing,
          spacing: { after: 10 },
        },
      });
      const build = (contextualSpacing: boolean): TableBlock => ({
        kind: "table",
        id: "t",
        columnWidths: [240],
        rows: [
          {
            id: "r0",
            cells: [
              {
                id: "c0",
                blocks: [
                  cellParagraph("first", contextualSpacing),
                  cellParagraph("second", contextualSpacing),
                ],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
              },
            ],
          },
        ],
      });

      const authored = measureTableBlock(
        resolveTableSpacing(build(false)),
        240,
        NO_FIELD_VALUES,
      );
      const contextual = measureTableBlock(
        resolveTableSpacing(build(true)),
        240,
        NO_FIELD_VALUES,
      );
      const authoredCell = authored.rows[0]!.cells[0]!;
      const contextualCell = contextual.rows[0]!.cells[0]!;

      // w:contextualSpacing drops the space between the two same-style
      // paragraphs; the last paragraph keeps its space after inside the cell.
      expect(authoredCell.height - contextualCell.height).toBe(10);
      expect(authored.rows[0]!.height - contextual.rows[0]!.height).toBe(10);
    }, fakeMeasure);
  });

  test("measures a row-spanning cell against the combined spanned-row height", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [120, 120],
        rows: [
          {
            id: "r0",
            height: 30,
            cells: [
              {
                id: "span",
                rowSpan: 2,
                blocks: [para("span-1", "First"), para("span-2", "Second")],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
              },
              { id: "r0-cell", blocks: [para("r0-p", "Row zero")] },
            ],
          },
          {
            id: "r1",
            height: 30,
            cells: [{ id: "r1-cell", blocks: [para("r1-p", "Row one")] }],
          },
        ],
      };

      const measure = measureTableBlock(table, 240, NO_FIELD_VALUES);

      expect(measure.rows.map((row) => row.height)).toEqual([30, 30]);
      expect(measure.totalHeight).toBe(60);
    }, fakeMeasure);
  });

  test("adds a row-spanning content deficit to the last non-exact row", () => {
    withFakeTextMeasure(() => {
      const spanningBlocks = Array.from({ length: 6 }, (_, index) =>
        para(`span-${index}`, `Line ${index}`),
      );
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [120, 120],
        rows: [
          {
            id: "r0",
            height: 20,
            heightRule: "exact",
            cells: [
              {
                id: "span",
                rowSpan: 2,
                blocks: spanningBlocks,
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
              },
              { id: "r0-cell", blocks: [para("r0-p", "Row zero")] },
            ],
          },
          {
            id: "r1",
            height: 20,
            cells: [{ id: "r1-cell", blocks: [para("r1-p", "Row one")] }],
          },
        ],
      };

      const measure = measureTableBlock(table, 240, NO_FIELD_VALUES);
      const spanningCellHeight = measure.rows[0]!.cells[0]!.height;

      expect(measure.rows[0]!.height).toBe(20);
      expect(measure.rows[1]!.height).toBe(spanningCellHeight - 20);
      expect(measure.totalHeight).toBe(spanningCellHeight);
    }, fakeMeasure);
  });

  test("resolves overlapping merged cell height constraints independently of column order", () => {
    withFakeTextMeasure(() => {
      const sizedCell = (id: string, height: number, rowSpan?: number) => ({
        id,
        ...(rowSpan !== undefined ? { rowSpan } : {}),
        padding: { top: 0, right: 0, bottom: 0, left: 0 },
        blocks: [
          {
            kind: "image" as const,
            id: `${id}-img`,
            src: "data:image/png;base64,",
            width: 20,
            height,
          },
        ],
      });

      const threeRowCases = [
        {
          name: "inner merge already satisfies outer merge height",
          innerHeight: 100,
          outerHeight: 90,
          expectedRows: [20, 80, 20],
        },
        {
          name: "outer merge still needs extra height beyond inner merge",
          innerHeight: 100,
          outerHeight: 150,
          expectedRows: [20, 80, 50],
        },
        {
          name: "exact middle row pushes inner deficit to row 0 without inflating row 2",
          innerHeight: 100,
          outerHeight: 90,
          row1HeightRule: "exact" as const,
          expectedRows: [80, 20, 20],
        },
        {
          name: "hidden trailing row stays zero while outer deficit lands on row 1",
          innerHeight: 60,
          outerHeight: 100,
          row2Hidden: true,
          expectedRows: [20, 80, 0],
        },
        {
          name: "cell spacing preserves order independence across overlapping spans",
          innerHeight: 100,
          outerHeight: 90,
          cellSpacing: 2,
          expectedRows: [26, 80, 26],
        },
      ];

      for (const testCase of threeRowCases) {
        const build = (outerFirst: boolean): TableBlock => {
          const outer = sizedCell("outer", testCase.outerHeight, 3);
          const inner = sizedCell("inner", testCase.innerHeight, 2);
          return {
            kind: "table",
            id: `t-${testCase.name}`,
            columnWidths: [100, 100],
            ...(testCase.cellSpacing !== undefined
              ? { cellSpacing: testCase.cellSpacing }
              : {}),
            rows: [
              {
                id: "r0",
                height: 20,
                cells: outerFirst ? [outer, inner] : [inner, outer],
              },
              {
                id: "r1",
                height: 20,
                ...(testCase.row1HeightRule !== undefined
                  ? { heightRule: testCase.row1HeightRule }
                  : {}),
                cells: [],
              },
              {
                id: "r2",
                height: 20,
                ...(testCase.row2Hidden ? { hidden: true } : {}),
                cells: [sizedCell("r2-cell", 20)],
              },
            ],
          };
        };

        const outerFirst = measureTableBlock(build(true), 200, NO_FIELD_VALUES);
        const innerFirst = measureTableBlock(
          build(false),
          200,
          NO_FIELD_VALUES,
        );
        const expectedTotal = testCase.expectedRows.reduce(
          (sum, height) => sum + height,
          0,
        );

        expect(outerFirst.rows.map((row) => row.height)).toEqual(
          testCase.expectedRows,
        );
        expect(innerFirst.rows.map((row) => row.height)).toEqual(
          testCase.expectedRows,
        );
        expect(outerFirst.totalHeight).toBe(expectedTotal);
        expect(innerFirst.totalHeight).toBe(expectedTotal);
      }

      // Four rows with a trailing exact row: three overlapping merges
      // targeting rows 1 and 2 must produce identical heights across all 6
      // column permutations of row 0.
      const exactTail = measureTableBlock(
        {
          kind: "table",
          id: "fixed-tail",
          columnWidths: [100],
          rows: [
            { id: "free", height: 13, cells: [sizedCell("single", 13)] },
            {
              id: "middle",
              height: 17,
              heightRule: "exact",
              cells: [sizedCell("tall", 100, 2)],
            },
            { id: "end", height: 23, heightRule: "exact", cells: [] },
          ],
        },
        100,
        NO_FIELD_VALUES,
      );
      expect(exactTail.rows.map((row) => row.height)).toEqual([13, 17, 23]);

      const row0Permutations = [
        ["outer", "inner", "single"],
        ["outer", "single", "inner"],
        ["inner", "outer", "single"],
        ["inner", "single", "outer"],
        ["single", "outer", "inner"],
        ["single", "inner", "outer"],
      ] as const;

      for (const order of row0Permutations) {
        const row0Cells = order.map((kind) => {
          if (kind === "outer") {
            return sizedCell("outer", 130, 4);
          }
          if (kind === "inner") {
            return sizedCell("inner", 80, 2);
          }
          return sizedCell("r0-single", 20);
        });
        const table: TableBlock = {
          kind: "table",
          id: `t-4row-${order.join("-")}`,
          columnWidths: [100, 100, 100],
          rows: [
            { id: "r0", height: 20, cells: row0Cells },
            { id: "r1", height: 20, cells: [sizedCell("mid", 120, 3)] },
            { id: "r2", height: 20, cells: [sizedCell("r2-single", 20)] },
            {
              id: "r3",
              height: 20,
              heightRule: "exact",
              cells: [sizedCell("r3-single", 20)],
            },
          ],
        };

        const measure = measureTableBlock(table, 300, NO_FIELD_VALUES);
        expect(measure.rows.map((row) => row.height)).toEqual([20, 60, 40, 20]);
        expect(measure.totalHeight).toBe(140);
      }
    }, fakeMeasure);
  });

  test("counts a collapsed top border only on the first row", () => {
    withFakeTextMeasure(() => {
      const borderedCell = (id: string) => ({
        id,
        blocks: [para(`${id}-p`, "One line")],
        padding: { top: 0, right: 0, bottom: 0, left: 0 },
        borders: { top: { width: 2 }, bottom: { width: 2 } },
      });
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [120],
        rows: [
          { id: "r0", cells: [borderedCell("first")] },
          { id: "r1", cells: [borderedCell("second")] },
        ],
      };

      const measure = measureTableBlock(table, 120, NO_FIELD_VALUES);
      const firstContentHeight = measure.rows[0]?.cells[0]?.height ?? 0;
      const secondContentHeight = measure.rows[1]?.cells[0]?.height ?? 0;

      expect(measure.rows[0]?.height).toBe(firstContentHeight + 4);
      expect(measure.rows[1]?.height).toBe(secondContentHeight + 2);
    }, fakeMeasure);
  });

  test("does not add styled zero-width hairlines to row height", () => {
    withFakeTextMeasure(() => {
      const hairline = { width: 0, style: "solid" };
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [120],
        rows: [
          {
            id: "r0",
            cells: [
              {
                id: "cell",
                blocks: [para("p", "One line")],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                borders: { top: hairline, bottom: hairline },
              },
            ],
          },
        ],
      };

      const measure = measureTableBlock(table, 120, NO_FIELD_VALUES);
      const cellHeight = measure.rows.at(0)?.cells.at(0)?.height;

      expect(measure.rows.at(0)?.height).toBe(cellHeight);
    }, fakeMeasure);
  });

  test("counts an interior top border when the cell above leaves the edge open", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [120],
        rows: [
          {
            id: "r0",
            cells: [
              {
                id: "first",
                blocks: [para("first-p", "One line")],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
              },
            ],
          },
          {
            id: "r1",
            cells: [
              {
                id: "second",
                blocks: [para("second-p", "One line")],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                borders: { top: { width: 2 } },
              },
            ],
          },
        ],
      };

      const measure = measureTableBlock(table, 120, NO_FIELD_VALUES);
      const contentHeight = measure.rows[1]?.cells[0]?.height ?? 0;

      expect(measure.rows[1]?.height).toBe(contentHeight + 2);
    }, fakeMeasure);
  });

  test("maxes per-cell content+border, not summed independent maxes", () => {
    withFakeTextMeasure(() => {
      // Cell A: more content (two paragraphs), thin border.
      // Cell B: less content (one paragraph), thick border.
      // The buggy formula (maxContent + maxBorder) takes A's content and B's
      // border from different cells and over-allocates; the correct one maxes
      // each cell's own content+padding+border.
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [120, 120],
        rows: [
          {
            id: "r0",
            cells: [
              {
                id: "a",
                blocks: [para("a1", "Tall cell line one."), para("a2", "two")],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                borders: { top: { width: 1 }, bottom: { width: 1 } }, // 2
              },
              {
                id: "b",
                blocks: [para("b1", "Short.")],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                borders: { top: { width: 20 }, bottom: { width: 20 } }, // 40
              },
            ],
          },
        ],
      };

      const measure = measureTableBlock(table, 240, NO_FIELD_VALUES);
      const row = measure.rows[0]!;
      const cellA = row.cells[0]!;
      const cellB = row.cells[1]!;

      // The tallest-content cell (A) is not the tallest-border cell (B).
      expect(cellA.height).toBeGreaterThan(cellB.height);

      const correct = Math.max(cellA.height + 2, cellB.height + 40);
      const summedMaxes = Math.max(cellA.height, cellB.height) + 40;

      expect(row.height).toBe(correct);
      // The fix avoids the over-allocation the old summed-maxes formula produced.
      expect(row.height).toBeLessThan(summedMaxes);
    }, fakeMeasure);
  });

  test("adds cell padding and borders on top of an atLeast/auto minimum height", () => {
    withFakeTextMeasure(() => {
      // A short single-line cell whose content is well under an explicit
      // (atLeast) row height, but which carries vertical padding and horizontal
      // borders. The explicit value is the content floor; cell insets add to it.
      const border = 6;
      const paddingTop = 7;
      const paddingBottom = 9;
      const tallMinHeight = 400;
      const build = (rule: "atLeast" | undefined): TableBlock => ({
        kind: "table",
        id: "t",
        columnWidths: [120],
        rows: [
          {
            id: "r0",
            height: tallMinHeight,
            ...(rule ? { heightRule: rule } : {}),
            cells: [
              {
                id: "a",
                blocks: [para("a1", "One line")],
                padding: {
                  top: paddingTop,
                  right: 0,
                  bottom: paddingBottom,
                  left: 0,
                },
                // First row: top+bottom both collapse in, so 2 * border.
                borders: { top: { width: border }, bottom: { width: border } },
              },
            ],
          },
        ],
      });

      for (const rule of ["atLeast", undefined] as const) {
        const measure = measureTableBlock(build(rule), 120, NO_FIELD_VALUES);
        const contentHeight = measure.rows[0]?.cells[0]?.height ?? 0;
        expect(contentHeight).toBeLessThan(tallMinHeight); // content is the shorter term
        expect(measure.rows[0]?.height).toBe(
          tallMinHeight + paddingTop + paddingBottom + 2 * border,
        );
        expect(measure.rows[0]?.height).toBeGreaterThan(tallMinHeight);
      }
    }, fakeMeasure);
  });

  test("does not double-count borders when content already exceeds the minimum height", () => {
    withFakeTextMeasure(() => {
      // Guard against over-correction: when content+border already exceeds the
      // explicit minimum, the row is content+border (the border is not added a
      // second time), matching the no-explicit-height case.
      const border = 4;
      const cell = () => ({
        id: "a",
        blocks: [para("a1", "One line")],
        padding: { top: 0, right: 0, bottom: 0, left: 0 },
        borders: { top: { width: border }, bottom: { width: border } },
      });
      const withMin: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [120],
        rows: [{ id: "r0", height: 1, heightRule: "atLeast", cells: [cell()] }],
      };
      const noMin: TableBlock = {
        kind: "table",
        id: "t2",
        columnWidths: [120],
        rows: [{ id: "r0", cells: [cell()] }],
      };

      const withMinHeight =
        measureTableBlock(withMin, 120, NO_FIELD_VALUES).rows[0]?.height ?? 0;
      const noMinHeight =
        measureTableBlock(noMin, 120, NO_FIELD_VALUES).rows[0]?.height ?? 0;
      const contentHeight =
        measureTableBlock(noMin, 120, NO_FIELD_VALUES).rows[0]?.cells[0]
          ?.height ?? 0;

      expect(withMinHeight).toBe(contentHeight + 2 * border);
      expect(withMinHeight).toBe(noMinHeight);
    }, fakeMeasure);
  });

  test("exact height rule stays exact and ignores cell borders", () => {
    withFakeTextMeasure(() => {
      // Cell borders do not extend an exact row height.
      const exactHeight = 300;
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [120],
        rows: [
          {
            id: "r0",
            height: exactHeight,
            heightRule: "exact",
            cells: [
              {
                id: "a",
                blocks: [para("a1", "One line")],
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                borders: { top: { width: 8 }, bottom: { width: 8 } },
              },
            ],
          },
        ],
      };

      expect(
        measureTableBlock(table, 120, NO_FIELD_VALUES).rows[0]?.height,
      ).toBe(exactHeight);
    }, fakeMeasure);
  });

  test("adds only the largest bottom cell margin to an exact row height", () => {
    withFakeTextMeasure(() => {
      const authoredHeight = 40;
      const table: TableBlock = {
        kind: "table",
        id: "exact-row",
        columnWidths: [60, 60],
        rows: [
          {
            id: "r0",
            height: authoredHeight,
            heightRule: "exact",
            cells: [
              {
                id: "a",
                blocks: [para("a", "One line")],
                padding: { top: 22, right: 0, bottom: 8, left: 0 },
              },
              {
                id: "b",
                blocks: [para("b", "One line")],
                padding: { top: 0, right: 0, bottom: 20, left: 0 },
              },
            ],
          },
        ],
      };

      expect(
        measureTableBlock(table, 120, NO_FIELD_VALUES).rows.at(0)?.height,
      ).toBe(authoredHeight + 20);
      expect(
        measureTableBlock(
          { ...table, cellSpacing: 2 },
          120,
          NO_FIELD_VALUES,
        ).rows.at(0)?.height,
      ).toBe(authoredHeight + 20 + 6);
    }, fakeMeasure);
  });

  test("counts a merged cell's bottom margin on the exact row where it ends", () => {
    withFakeTextMeasure(() => {
      const exactHeight = 40;
      const table: TableBlock = {
        kind: "table",
        id: "merged-exact-rows",
        columnWidths: [60],
        rows: [
          {
            id: "r0",
            height: exactHeight,
            heightRule: "exact",
            cells: [
              {
                id: "a",
                rowSpan: 2,
                blocks: [para("a-p", "One line")],
                padding: { top: 0, right: 0, bottom: 15, left: 0 },
              },
            ],
          },
          { id: "r1", height: exactHeight, heightRule: "exact", cells: [] },
        ],
      };

      expect(
        measureTableBlock(table, 120, NO_FIELD_VALUES).rows.map(
          (row) => row.height,
        ),
      ).toEqual([exactHeight, exactHeight + 15]);
    }, fakeMeasure);
  });

  test("hidden rows remain addressable but contribute zero height", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [120],
        rows: [
          {
            id: "visible",
            cells: [{ id: "a", blocks: [para("p1", "visible")] }],
          },
          {
            id: "hidden",
            hidden: true,
            height: 40,
            cells: [
              {
                id: "b",
                blocks: [para("p2", "hidden but measured as absent")],
              },
            ],
          },
        ],
      };

      const measure = measureTableBlock(table, 120, NO_FIELD_VALUES);

      expect(measure.rows).toHaveLength(2);
      expect(measure.rows[0]?.height).toBeGreaterThan(0);
      expect(measure.rows[1]?.height).toBe(0);
      expect(measure.totalHeight).toBe(measure.rows[0]?.height);
    }, fakeMeasure);
  });

  test("collapses adjacent paragraph spacing within a cell", () => {
    withFakeTextMeasure(() => {
      const first = para("first", "First");
      first.attrs = { spacing: { after: 8 } };
      const second = para("second", "Second");
      second.attrs = { spacing: { before: 8 } };
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [240],
        rows: [
          {
            id: "row",
            cells: [
              {
                id: "cell",
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                blocks: [first, second],
              },
            ],
          },
        ],
      };

      const measure = measureTableBlock(table, 240, NO_FIELD_VALUES);
      const cell = measure.rows.at(0)?.cells.at(0);
      const firstMeasure = cell?.blocks.at(0);
      const secondMeasure = cell?.blocks.at(1);
      if (
        firstMeasure?.kind !== "paragraph" ||
        secondMeasure?.kind !== "paragraph"
      ) {
        throw new Error("Expected paragraph measures");
      }
      const summedParagraphHeights =
        firstMeasure.totalHeight + secondMeasure.totalHeight;

      expect(cell?.height).toBe(summedParagraphHeights - 8);
      expect(measure.rows.at(0)?.height).toBe(cell?.height);
    }, fakeMeasure);
  });

  test("image-only table cell paragraphs use the image visual height", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [240],
        rows: [
          {
            id: "logo-row",
            cells: [
              {
                id: "logo-cell",
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                blocks: [
                  {
                    kind: "paragraph",
                    id: "logo",
                    runs: [
                      {
                        kind: "image",
                        src: "data:image/png;base64,",
                        width: 80,
                        height: 40,
                      },
                    ],
                    attrs: {
                      defaultFontFamily: "Calibri",
                      defaultFontSize: 11,
                    },
                  },
                ],
              },
            ],
          },
        ],
      };

      const measure = measureTableBlock(table, 240, NO_FIELD_VALUES);
      const row = measure.rows[0];
      const cell = row?.cells[0];
      const paragraph = cell?.blocks[0];

      expect(paragraph?.kind).toBe("paragraph");
      if (paragraph?.kind !== "paragraph") {
        throw new Error("Expected paragraph measure");
      }
      expect(paragraph.totalHeight).toBe(40);
      expect(cell?.height).toBe(40);
      expect(cell?.height).toBe(paragraph.totalHeight);
      expect(row?.height).toBe(cell?.height);
    }, fakeMeasure);
  });
});

describe("measureTableBlock preferred width", () => {
  const tableWithPreferredWidth = (
    widthType?: TableBlock["widthType"],
  ): TableBlock => ({
    kind: "table",
    id: "t",
    columnWidths: [60],
    width: 750,
    ...(widthType ? { widthType } : {}),
    rows: [
      {
        id: "r",
        cells: [
          {
            id: "c",
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            blocks: [para("p", "content")],
          },
        ],
      },
    ],
  });

  test("preserves an autofit grid that exceeds the preferred dxa width", () => {
    withFakeTextMeasure(() => {
      const measure = measureTableBlock(
        tableWithPreferredWidth("dxa"),
        500,
        NO_FIELD_VALUES,
      );

      expect(measure.columnWidths).toEqual([60]);
      expect(measure.totalWidth).toBe(60);
    }, fakeMeasure);
  });

  test("uses dxa preferred-width semantics when the width type is omitted", () => {
    withFakeTextMeasure(() => {
      const measure = measureTableBlock(
        tableWithPreferredWidth(),
        500,
        NO_FIELD_VALUES,
      );

      expect(measure.columnWidths).toEqual([60]);
      expect(measure.totalWidth).toBe(60);
    }, fakeMeasure);
  });

  test("continues to scale a fixed grid to its explicit dxa width", () => {
    withFakeTextMeasure(() => {
      const table = tableWithPreferredWidth("dxa");
      table.layout = "fixed";
      const measure = measureTableBlock(table, 500, NO_FIELD_VALUES);

      expect(measure.columnWidths).toEqual([50]);
      expect(measure.totalWidth).toBe(50);
    }, fakeMeasure);
  });
});

describe("measureTableBlock AutoFit minimum content width", () => {
  const table = {
    kind: "table",
    id: "approval-table",
    widthType: "auto",
    columnWidths: [25, 95],
    rows: [
      {
        id: "approval-row",
        cells: [
          {
            id: "status-cell",
            padding: { top: 0, right: 3, bottom: 0, left: 3 },
            blocks: [
              {
                kind: "paragraph",
                id: "approval-label",
                runs: [
                  { kind: "text", text: "Counter" },
                  { kind: "text", text: "signed today", italic: true },
                ],
              },
            ],
          },
          {
            id: "note-cell",
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            blocks: [para("note", "By order of the court")],
          },
        ],
      },
    ],
  } satisfies TableBlock;

  test.each([
    table,
    { ...table, widthType: "dxa", width: 1800 },
  ] satisfies TableBlock[])(
    "moves spare width to a word split across formatted runs",
    (autoFitTable) => {
      withFakeTextMeasure(() => {
        const measure = measureTableBlock(autoFitTable, 120, NO_FIELD_VALUES);
        expect(measure.columnWidths).toEqual([71, 49]);
        expect(measure.totalWidth).toBe(120);
      }, fakeMeasure);
    },
  );

  test("a fixed grid keeps its authored widths", () => {
    withFakeTextMeasure(() => {
      const measure = measureTableBlock(
        { ...table, layout: "fixed" },
        120,
        NO_FIELD_VALUES,
      );
      expect(measure.columnWidths).toEqual([25, 95]);
    }, fakeMeasure);
  });

  test("reserves space for a fixed nested table when a neighboring column grows", () => {
    const padding = { top: 0, right: 0, bottom: 0, left: 0 };
    const nested = {
      kind: "table",
      id: "fixed-nested",
      layout: "fixed",
      columnWidths: [100],
      rows: [{ id: "nested-row", cells: [{ id: "nested-cell", blocks: [] }] }],
    } satisfies TableBlock;
    const outer = {
      kind: "table",
      id: "outer",
      columnWidths: [100, 100],
      rows: [
        {
          id: "outer-row",
          cells: [
            {
              id: "word-cell",
              padding,
              blocks: [para("word", "a".repeat(30))],
            },
            { id: "table-cell", padding, blocks: [nested] },
          ],
        },
      ],
    } satisfies TableBlock;
    withFakeTextMeasure(() => {
      expect(
        measureTableBlock(outer, 200, NO_FIELD_VALUES).columnWidths,
      ).toEqual([150, 100]);
    }, fakeMeasure);
  });
});

describe("measureTableBlock AutoFit table indent", () => {
  const rowText =
    "Row 001 alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu";

  const indentedAutoFitTable = (
    overrides: Partial<TableBlock> = {},
  ): TableBlock => ({
    kind: "table",
    id: "indented-autofit-table",
    widthType: "auto",
    layout: "autofit",
    indent: 48,
    columnWidths: [144, 48],
    rows: [
      {
        id: "r0",
        cells: [
          {
            id: "c0",
            preferredWidth: { type: "auto", value: 0 },
            padding: { top: 0, right: 12, bottom: 0, left: 12 },
            blocks: [para("p0", "ID 001")],
          },
          {
            id: "c1",
            preferredWidth: { type: "auto", value: 0 },
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            blocks: [
              {
                ...para("p1", rowText),
                attrs: { indent: { left: 12, right: 12, firstLine: 12 } },
              },
            ],
          },
        ],
      },
    ],
    ...overrides,
  });

  const secondCellLines = (table: TableBlock): string[] => {
    const paragraph = measureTableBlock(table, 440, NO_FIELD_VALUES)
      .rows.at(0)
      ?.cells.at(1)
      ?.blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph measure");
    }
    return paragraph.lines.map((line) =>
      rowText.slice(line.fromChar, line.toChar).trimEnd(),
    );
  };

  test("reduces auto-fit intrinsic width by a positive leading table indent", () => {
    withFakeTextMeasure(() => {
      const indented = indentedAutoFitTable();
      const unindented = indentedAutoFitTable({ indent: 0 });

      expect(
        measureTableBlock(indented, 440, NO_FIELD_VALUES).totalWidth,
      ).toBeCloseTo(392, 5);
      expect(secondCellLines(indented)).toEqual([
        "Row 001 alpha beta gamma delta epsilon zeta eta theta iota",
        "kappa lambda mu",
      ]);

      expect(
        measureTableBlock(unindented, 440, NO_FIELD_VALUES).totalWidth,
      ).toBeCloseTo(440, 5);
      expect(secondCellLines(unindented)).toEqual([
        "Row 001 alpha beta gamma delta epsilon zeta eta theta iota kappa",
        "lambda mu",
      ]);
    }, fakeMeasure);
  });

  test("uses the same inline budget to seed a missing automatic grid", () => {
    withFakeTextMeasure(() => {
      const table = indentedAutoFitTable({ columnWidths: [] });
      expect(
        measureTableBlock(table, 440, NO_FIELD_VALUES).columnWidths,
      ).toEqual([196, 196]);
    }, fakeMeasure);
  });

  test("does not deduct table indent when justification ignores it", () => {
    withFakeTextMeasure(() => {
      expect(
        measureTableBlock(
          indentedAutoFitTable({ justification: "center" }),
          440,
          NO_FIELD_VALUES,
        ).totalWidth,
      ).toBeCloseTo(440, 5);
      expect(
        measureTableBlock(
          indentedAutoFitTable({ justification: "right" }),
          440,
          NO_FIELD_VALUES,
        ).totalWidth,
      ).toBeCloseTo(440, 5);
    }, fakeMeasure);
  });
});

describe("measureTableBlock w:tblCellSpacing", () => {
  const spacedCell = (id: string) => ({
    id,
    padding: { top: 0, right: 0, bottom: 0, left: 0 },
    blocks: [para(`${id}-p`, "x")],
  });

  const spacedTable = (): TableBlock => ({
    kind: "table",
    id: "spaced",
    columnWidths: [100, 100],
    cellSpacing: 2,
    rows: [
      { id: "r0", height: 40, cells: [spacedCell("a"), spacedCell("b")] },
      {
        id: "r1",
        height: 20,
        heightRule: "exact",
        cells: [spacedCell("c"), spacedCell("d")],
      },
      { id: "r2", height: 40, cells: [spacedCell("e"), spacedCell("f")] },
    ],
  });

  test("measures cell content inside the spaced cell box", () => {
    withFakeTextMeasure(() => {
      const measure = measureTableBlock(spacedTable(), 500, NO_FIELD_VALUES);

      expect(measure.rows[0]!.cells.map((cell) => cell.width)).toEqual([
        94, 94,
      ]);
      expect(measure.totalWidth).toBe(200);
    }, fakeMeasure);
  });

  test("adds the spacing around each row's cell boxes to the row pitch", () => {
    withFakeTextMeasure(() => {
      const measure = measureTableBlock(spacedTable(), 500, NO_FIELD_VALUES);

      // A minimum-height row keeps its full box: 40 plus the spacing above and
      // below (doubled at the table edge). An exact row spends one unit of its
      // stated height on the spacing.
      expect(measure.rows.map((row) => row.height)).toEqual([46, 22, 46]);
      expect(measure.totalHeight).toBe(114);
    }, fakeMeasure);
  });

  test("leaves an unspaced table's rows at their stated heights", () => {
    withFakeTextMeasure(() => {
      const table = spacedTable();
      delete table.cellSpacing;
      const measure = measureTableBlock(table, 500, NO_FIELD_VALUES);

      expect(measure.rows.map((row) => row.height)).toEqual([40, 20, 40]);
      expect(measure.rows[0]!.cells.map((cell) => cell.width)).toEqual([
        100, 100,
      ]);
    }, fakeMeasure);
  });
});

describe("measureTableBlock row grid offsets", () => {
  test("starts cell measurement after omitted leading columns", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [40, 60, 80],
        rows: [
          {
            id: "r",
            gridBefore: 1,
            cells: [
              {
                id: "first",
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                blocks: [para("first-p", "first")],
              },
              {
                id: "second",
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                blocks: [para("second-p", "second")],
              },
            ],
          },
        ],
      };

      const measure = measureTableBlock(table, 180, NO_FIELD_VALUES);

      expect(measure.rows.at(0)?.cells.map((cell) => cell.width)).toEqual([
        60, 80,
      ]);
    }, fakeMeasure);
  });
});

describe("measureTableBlock w:noWrap column pinning", () => {
  // Column content width is 60px (no padding) and each char is 5px, so this
  // three-word phrase (75px unbroken) must wrap when the column is pinned and
  // must stay on one line when the cell is allowed to keep noWrap.
  const OVERFLOW_TEXT = "wordone wordtwo wordthree";
  const FIT_TEXT = "hi";

  const noWrapTable = (opts: {
    text: string;
    widthType?: TableBlock["widthType"];
    layout?: TableBlock["layout"];
  }): TableBlock => ({
    kind: "table",
    id: "t",
    columnWidths: [60],
    ...(opts.widthType ? { widthType: opts.widthType } : {}),
    ...(opts.layout ? { layout: opts.layout } : {}),
    rows: [
      {
        id: "r",
        cells: [
          {
            id: "c",
            noWrap: true,
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            blocks: [para("p", opts.text)],
          },
        ],
      },
    ],
  });

  test("resolves nested grids against the padded cell even when text cannot wrap", () => {
    withFakeTextMeasure(() => {
      for (const widthType of ["auto", "pct"] as const) {
        const nested: TableBlock = {
          kind: "table",
          id: "nested",
          widthType,
          width: widthType === "pct" ? 5000 : 0,
          rows: [
            {
              id: "inner-row",
              cells: [{ id: "inner-cell", blocks: [para("nested-text", "A")] }],
            },
          ],
        };
        const table: TableBlock = {
          kind: "table",
          id: "outer",
          columnWidths: [200],
          rows: [
            {
              id: "outer-row",
              cells: [
                {
                  id: "outer-cell",
                  noWrap: true,
                  padding: { left: 12, right: 8, top: 0, bottom: 0 },
                  blocks: [nested],
                },
              ],
            },
          ],
        };
        const cell = measureTableBlock(table, 500, NO_FIELD_VALUES)
          .rows.at(0)
          ?.cells.at(0);
        const child = cell?.blocks.at(0);
        expect(child?.kind === "table" && child.totalWidth).toBe(180);
      }
    }, fakeMeasure);
  });

  const cellLineCount = (table: TableBlock): number => {
    const paragraph = measureTableBlock(table, 500, NO_FIELD_VALUES).rows[0]
      ?.cells[0]?.blocks[0];
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph measure");
    }
    return paragraph.lines.length;
  };

  test("wraps an overflowing noWrap cell when an explicit dxa width pins the column", () => {
    withFakeTextMeasure(() => {
      expect(
        cellLineCount(noWrapTable({ text: OVERFLOW_TEXT, widthType: "dxa" })),
      ).toBeGreaterThan(1);
    }, fakeMeasure);
  });

  test("wraps an overflowing noWrap cell under a fixed table layout", () => {
    withFakeTextMeasure(() => {
      expect(
        cellLineCount(noWrapTable({ text: OVERFLOW_TEXT, layout: "fixed" })),
      ).toBeGreaterThan(1);
    }, fakeMeasure);
  });

  test("keeps an overflowing noWrap cell on one line in an auto-width table", () => {
    withFakeTextMeasure(() => {
      // Auto layout: Word would widen the column, so noWrap stays single-line.
      expect(
        cellLineCount(noWrapTable({ text: OVERFLOW_TEXT, widthType: "auto" })),
      ).toBe(1);
    }, fakeMeasure);
  });

  test("keeps a fitting noWrap cell on one line even when the column is pinned", () => {
    withFakeTextMeasure(() => {
      expect(
        cellLineCount(noWrapTable({ text: FIT_TEXT, widthType: "dxa" })),
      ).toBe(1);
    }, fakeMeasure);
  });
});

describe("measureTableBlock floating cell content", () => {
  test("does not add a floating text box to the table row height", () => {
    withFakeTextMeasure(() => {
      const table: TableBlock = {
        kind: "table",
        id: "t",
        columnWidths: [200],
        rows: [
          {
            id: "r",
            cells: [
              {
                id: "c",
                padding: { top: 0, right: 0, bottom: 0, left: 0 },
                blocks: [
                  para("anchor", "anchor"),
                  {
                    kind: "textBox",
                    id: "floating-box",
                    width: 180,
                    height: 120,
                    content: [],
                    displayMode: "float",
                    position: {
                      vertical: { relativeTo: "paragraph", posOffset: 0 },
                    },
                  },
                ],
              },
            ],
          },
        ],
      };

      const measure = measureTableBlock(table, 200, NO_FIELD_VALUES);
      const paragraph = measure.rows.at(0)?.cells.at(0)?.blocks.at(0);
      if (paragraph?.kind !== "paragraph") {
        throw new Error("Expected anchor paragraph measure");
      }

      expect(measure.rows.at(0)?.height).toBe(paragraph.totalHeight);
    }, fakeMeasure);
  });
});

describe("measureBlocks error instrumentation", () => {
  test("routes a block-measurement failure through the instrumentation hook", () => {
    type MeasureBlockErrorEvent = {
      blockIndex: number;
      blockKind: FlowBlock["kind"];
      message: string;
    };
    const events: MeasureBlockErrorEvent[] = [];
    const previous = globalThis.__folioLayoutInstrumentation;
    globalThis.__folioLayoutInstrumentation = {
      onMeasureBlockError: (event: MeasureBlockErrorEvent) => {
        events.push(event);
      },
    };

    try {
      withFakeTextMeasure(
        () => {
          const measures = measureBlocks(
            resolveEffectiveParagraphSpacingTree([para("p", "will throw")]),
            600,
            NO_FIELD_VALUES,
          );

          // Pagination still gets a usable fallback measure instead of crashing.
          expect(measures).toHaveLength(1);
          const measure = measures[0]!;
          expect(measure.kind).toBe("paragraph");
          if (measure.kind === "paragraph") {
            expect(measure.totalHeight).toBe(20);
            expect(measure.lines).toEqual([]);
          }
        },
        {
          charWidth: () => {
            throw new Error("measure boom");
          },
        },
      );
    } finally {
      globalThis.__folioLayoutInstrumentation = previous;
    }

    // The swallowed failure is now traceable, not silent.
    expect(events).toEqual([
      { blockIndex: 0, blockKind: "paragraph", message: "measure boom" },
    ]);
  });

  test("advances page cursors after returning the fallback measure", () => {
    withFakeTextMeasure(
      () => {
        const failing = para("failing", "will throw!");
        const band: TextBoxBlock = {
          kind: "textBox",
          id: "band",
          width: 300,
          height: 60,
          content: [],
          wrapType: "topAndBottom",
          position: { vertical: { relativeTo: "margin", posOffset: 0 } },
        };
        const after = para("after", "after");

        const measures = measureBlocks(
          resolveEffectiveParagraphSpacingTree([failing, band, after]),
          600,
          NO_FIELD_VALUES,
          96,
        );
        const fallback = measures.at(0);
        const afterMeasure = measures.at(2);

        expect(fallback?.kind).toBe("paragraph");
        expect(afterMeasure?.kind).toBe("paragraph");
        if (fallback?.kind !== "paragraph") {
          throw new Error("Expected fallback paragraph measure");
        }
        if (afterMeasure?.kind !== "paragraph") {
          throw new Error("Expected paragraph after band");
        }

        expect(fallback.totalHeight).toBe(20);
        expect(afterMeasure.lines.at(0)?.floatSkipBefore).toBeCloseTo(40, 5);
      },
      {
        charWidth: (char) => {
          if (char === "!") {
            throw new Error("measure boom");
          }
          return 5;
        },
      },
    );
  });
});
