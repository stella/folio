import { describe, expect, test } from "bun:test";

import { DEFAULT_TEXTBOX_MARGINS } from "../types";
import type {
  ImageRun,
  ParagraphBlock,
  ParagraphMeasure,
  TableCell,
  TableCellMeasure,
  TextBoxBlock,
  TextBoxMeasure,
} from "../types";
import { getTableCellFloatingImages } from "./tableCellFloating";
import {
  createTableCellFlowState,
  finishTableCellFlow,
  NO_CELL_FLOW_GAPS,
  NO_TABLE_CELL_GAPS,
  placeTableCellBlock,
} from "./tableCellFlow";

const paragraph = (
  id: string,
  text: string,
  spacing: { before?: number; after?: number } = {},
): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: text.length > 0 ? [{ kind: "text", text }] : [],
  attrs: { spacing, styleId: "CellText" },
});

const measure = (contentHeight: number, spacing = 0): ParagraphMeasure => ({
  kind: "paragraph",
  lines: [
    {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 1,
      width: 10,
      ascent: contentHeight * 0.8,
      descent: contentHeight * 0.2,
      lineHeight: contentHeight,
    },
  ],
  totalHeight: contentHeight + spacing,
});

const suppressedMeasure: ParagraphMeasure = {
  kind: "paragraph",
  lines: [
    {
      fromRun: 0,
      fromChar: 0,
      toRun: 0,
      toChar: 0,
      width: 0,
      ascent: 0,
      descent: 0,
      lineHeight: 0,
    },
  ],
  totalHeight: 0,
};

const textBox = (displayMode: "block" | "float"): TextBoxBlock => ({
  kind: "textBox",
  id: `box-${displayMode}`,
  width: 20,
  height: 20,
  content: [],
  displayMode,
});

const textBoxMeasure: TextBoxMeasure = {
  kind: "textBox",
  width: 20,
  height: 20,
  cornerRadius: 0,
  contentInsets: DEFAULT_TEXTBOX_MARGINS,
  innerMeasures: [],
};

describe("table cell block flow", () => {
  test("collapses adjacent paragraph spacing to the larger side", () => {
    const state = createTableCellFlowState(NO_CELL_FLOW_GAPS);
    placeTableCellBlock(
      state,
      paragraph("first", "first", { after: 8 }),
      measure(10, 8),
    );
    const second = placeTableCellBlock(
      state,
      paragraph("second", "second", { before: 8 }),
      measure(10, 8),
    );

    expect(second.top).toBe(10);
    expect(second.leadingSpacing).toBe(8);
    expect(finishTableCellFlow(state)).toBe(28);
  });

  test("uses the paragraph box before leading spacing as its anchor origin", () => {
    const image: ImageRun = {
      kind: "image",
      src: "floating.png",
      width: 20,
      height: 20,
      displayMode: "float",
      wrapType: "square",
      position: { vertical: { relativeTo: "paragraph", posOffset: 0 } },
    };
    const cell: TableCell = {
      id: "cell",
      blocks: [
        paragraph("first", "first", { after: 8 }),
        {
          kind: "paragraph",
          id: "anchor",
          runs: [image],
          attrs: { spacing: { before: 12 } },
        },
      ],
    };
    const cellMeasure: TableCellMeasure = {
      blocks: [measure(10, 8), measure(10, 12)],
      width: 100,
      height: 32,
    };
    let pageResolverCalled = false;

    const images = getTableCellFloatingImages(
      cell,
      { ...cellMeasure, gaps: NO_TABLE_CELL_GAPS },
      100,
      (_run, paragraphY) => {
        pageResolverCalled = true;
        return { side: "left", x: 0, y: paragraphY };
      },
    );

    expect(pageResolverCalled).toBe(false);
    expect(images.at(0)?.y).toBe(10);
  });

  test("delegates anchors that explicitly escape the table cell", () => {
    const image: ImageRun = {
      kind: "image",
      src: "floating.png",
      width: 20,
      height: 20,
      displayMode: "float",
      wrapType: "square",
      layoutInCell: false,
      position: { vertical: { relativeTo: "paragraph", posOffset: 0 } },
    };
    const cell: TableCell = {
      id: "cell",
      blocks: [{ kind: "paragraph", id: "anchor", runs: [image] }],
    };
    const cellMeasure: TableCellMeasure = {
      blocks: [measure(10)],
      width: 100,
      height: 10,
    };

    const images = getTableCellFloatingImages(
      cell,
      { ...cellMeasure, gaps: NO_TABLE_CELL_GAPS },
      100,
      (_run, paragraphY) => ({
        side: "right",
        x: -40,
        y: paragraphY + 5,
      }),
    );

    expect(images.at(0)).toMatchObject({ x: -40, y: 5, side: "right" });
  });

  test("omits page-scoped anchors when no page position resolver is given", () => {
    const image: ImageRun = {
      kind: "image",
      src: "floating.png",
      width: 20,
      height: 20,
      displayMode: "float",
      wrapType: "square",
      layoutInCell: false,
      position: { vertical: { relativeTo: "paragraph", posOffset: 0 } },
    };
    const cell: TableCell = {
      id: "cell",
      blocks: [{ kind: "paragraph", id: "anchor", runs: [image] }],
    };
    const cellMeasure: TableCellMeasure = {
      blocks: [measure(10)],
      width: 100,
      height: 10,
    };

    // Callers without page geometry (row-break measurement, selection rects)
    // must agree with the painter: an anchor that escapes the cell cannot be
    // approximated as cell-scoped, so it drops out of this cell's geometry.
    const images = getTableCellFloatingImages(
      cell,
      { ...cellMeasure, gaps: NO_TABLE_CELL_GAPS },
      100,
    );

    expect(images).toHaveLength(0);
  });

  test("resolves default table-cell anchor offsets from the cell content origin", () => {
    const image: ImageRun = {
      kind: "image",
      src: "floating.png",
      width: 20,
      height: 20,
      displayMode: "float",
      wrapType: "square",
      position: {
        horizontal: { relativeTo: "margin", posOffset: -914_400 },
        vertical: { relativeTo: "paragraph", posOffset: 0 },
      },
    };
    const cell: TableCell = {
      id: "cell",
      blocks: [{ kind: "paragraph", id: "anchor", runs: [image] }],
    };
    const cellMeasure: TableCellMeasure = {
      blocks: [measure(10)],
      width: 100,
      height: 10,
    };
    let pageResolverCalled = false;

    const images = getTableCellFloatingImages(
      cell,
      { ...cellMeasure, gaps: NO_TABLE_CELL_GAPS },
      100,
      () => {
        pageResolverCalled = true;
        return { side: "left", x: -96, y: 0 };
      },
    );

    expect(pageResolverCalled).toBe(false);
    expect(images.at(0)).toMatchObject({ x: -96, y: 0, side: "left" });
  });

  test("keeps consecutive authored empty paragraphs as independent spacers", () => {
    const state = createTableCellFlowState(NO_CELL_FLOW_GAPS);
    placeTableCellBlock(
      state,
      paragraph("body", "body", { after: 8 }),
      measure(10, 8),
    );
    placeTableCellBlock(
      state,
      paragraph("blank-1", "", { before: 8, after: 8 }),
      measure(10, 16),
    );
    const secondBlank = placeTableCellBlock(
      state,
      paragraph("blank-2", "", { before: 8, after: 8 }),
      measure(10, 16),
    );

    expect(secondBlank.leadingSpacing).toBe(16);
    expect(finishTableCellFlow(state)).toBe(62);
  });

  test("includes final authored paragraph spacing in the cell height", () => {
    const state = createTableCellFlowState(NO_CELL_FLOW_GAPS);
    placeTableCellBlock(
      state,
      paragraph("body", "body", { after: 8 }),
      measure(10, 8),
    );

    expect(state.height).toBe(10);
    expect(finishTableCellFlow(state)).toBe(18);
  });

  test("suppresses automatic paragraph spacing at table-cell boundaries", () => {
    const state = createTableCellFlowState(NO_CELL_FLOW_GAPS);
    const block = paragraph("body", "body", { before: 14, after: 14 });
    block.attrs = {
      ...block.attrs,
      automaticSpacing: { before: true, after: true },
    };

    const placement = placeTableCellBlock(state, block, measure(10, 28));

    expect(placement.leadingSpacing).toBe(0);
    expect(finishTableCellFlow(state)).toBe(10);
  });

  test("keeps automatic space after the final numbered paragraph in a cell", () => {
    const plain = paragraph("plain", "Plain text", { after: 14 });
    plain.attrs = { ...plain.attrs, automaticSpacing: { after: true } };
    const numbered: ParagraphBlock = {
      ...plain,
      id: "numbered",
      attrs: {
        ...plain.attrs,
        listNumbering: { numId: 4, ilvl: 0 },
      },
    };
    const plainFlow = createTableCellFlowState(NO_CELL_FLOW_GAPS);
    const numberedFlow = createTableCellFlowState(NO_CELL_FLOW_GAPS);

    placeTableCellBlock(plainFlow, plain, measure(10, 14));
    placeTableCellBlock(numberedFlow, numbered, measure(10, 14));

    expect(finishTableCellFlow(plainFlow)).toBe(10);
    expect(finishTableCellFlow(numberedFlow)).toBe(24);
  });

  test("preserves automatic paragraph spacing inside a table cell", () => {
    const state = createTableCellFlowState(NO_CELL_FLOW_GAPS);
    const first = paragraph("first", "first", { after: 14 });
    first.attrs = { ...first.attrs, automaticSpacing: { after: true } };
    const second = paragraph("second", "second", { before: 14 });
    second.attrs = { ...second.attrs, automaticSpacing: { before: true } };

    placeTableCellBlock(state, first, measure(10, 14));
    const placement = placeTableCellBlock(state, second, measure(10, 14));

    expect(placement.leadingSpacing).toBe(14);
    expect(finishTableCellFlow(state)).toBe(34);
  });

  test("keeps a floating text box outside cell flow and preserves the leading boundary", () => {
    const state = createTableCellFlowState(NO_CELL_FLOW_GAPS);
    const automatic = paragraph("body", "body", { before: 14 });
    automatic.attrs = {
      ...automatic.attrs,
      automaticSpacing: { before: true },
    };

    const floatingPlacement = placeTableCellBlock(
      state,
      textBox("float"),
      textBoxMeasure,
    );
    const paragraphPlacement = placeTableCellBlock(
      state,
      automatic,
      measure(10, 14),
    );

    expect(floatingPlacement.contentHeight).toBe(0);
    expect(paragraphPlacement.leadingSpacing).toBe(0);
    expect(finishTableCellFlow(state)).toBe(10);
  });

  test("an in-flow text box consumes the cell boundary", () => {
    const state = createTableCellFlowState(NO_CELL_FLOW_GAPS);
    const automatic = paragraph("body", "body", { before: 14 });
    automatic.attrs = {
      ...automatic.attrs,
      automaticSpacing: { before: true },
    };

    const boxPlacement = placeTableCellBlock(
      state,
      textBox("block"),
      textBoxMeasure,
    );
    const paragraphPlacement = placeTableCellBlock(
      state,
      automatic,
      measure(10, 14),
    );

    expect(boxPlacement.contentHeight).toBe(20);
    expect(paragraphPlacement.leadingSpacing).toBe(14);
    expect(finishTableCellFlow(state)).toBe(44);
  });

  test("keeps a suppressed empty paragraph at zero height", () => {
    const state = createTableCellFlowState(NO_CELL_FLOW_GAPS);
    const block = paragraph("marker", "", { before: 8, after: 8 });
    block.attrs = { ...block.attrs, suppressEmptyParagraphHeight: true };

    expect(
      placeTableCellBlock(state, block, suppressedMeasure).leadingSpacing,
    ).toBe(0);
    expect(finishTableCellFlow(state)).toBe(0);
  });

  test("collapses surrounding spacing across a suppressed empty paragraph", () => {
    const state = createTableCellFlowState(NO_CELL_FLOW_GAPS);
    placeTableCellBlock(
      state,
      paragraph("first", "first", { after: 8 }),
      measure(10, 8),
    );
    const marker = paragraph("marker", "", { before: 8, after: 8 });
    marker.attrs = { ...marker.attrs, suppressEmptyParagraphHeight: true };
    const markerPlacement = placeTableCellBlock(
      state,
      marker,
      suppressedMeasure,
    );
    const third = placeTableCellBlock(
      state,
      paragraph("third", "third", { before: 8 }),
      measure(10, 8),
    );

    expect(markerPlacement).toEqual({
      top: 10,
      contentTop: 10,
      contentHeight: 0,
      leadingSpacing: 0,
    });
    expect(third.leadingSpacing).toBe(8);
    expect(finishTableCellFlow(state)).toBe(28);
  });
});
