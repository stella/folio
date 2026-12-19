import { describe, expect, test } from "bun:test";

import { layoutDocument } from "./index";
import { withFakeTextMeasure } from "./measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "./measure/measureBlocks";
import { NO_FIELD_VALUES } from "./measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "./paragraphSpacing";
import type { ParagraphBlock, TableBlock, TableRow } from "./types";

const para = (id: string, text: string): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [{ kind: "text", text }],
});

const layoutTwoRowTable = (
  row0: TableRow,
  row1: TableRow,
  pageHeight = 160,
) => {
  const table: TableBlock = {
    kind: "table",
    id: "t1",
    columnWidths: [200],
    rows: [row0, row1],
  };
  let pages: ReturnType<typeof layoutDocument>["pages"] = [];
  let row1MeasuredHeight = 0;
  withFakeTextMeasure(() => {
    const measures = measureBlocks(
      resolveEffectiveParagraphSpacingTree([table]),
      200,
      NO_FIELD_VALUES,
    );
    const tableMeasure = measures.at(0);
    if (tableMeasure?.kind !== "table") {
      throw new Error("Expected table measure");
    }
    row1MeasuredHeight = tableMeasure.rows[1]?.height ?? 0;
    const result = layoutDocument(
      resolveEffectiveParagraphSpacingTree([table]),
      measures,
      {
        pageSize: { w: 300, h: pageHeight },
        margins: { top: 20, right: 20, bottom: 20, left: 20 },
      },
    );
    pages = result.pages;
  });
  return { pages, row1MeasuredHeight };
};

describe("continued exact-height table row bottom-border band", () => {
  test("drops the previous row's bottom-border band when an exact-height row opens a continued fragment without its own top border", () => {
    const { pages, row1MeasuredHeight } = layoutTwoRowTable(
      {
        id: "r0",
        height: 100,
        heightRule: "exact",
        cells: [
          {
            id: "c0",
            blocks: [para("p0", "Row 0")],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            borders: {
              bottom: { width: 6, style: "solid", color: "#000000" },
            },
          },
        ],
      },
      {
        id: "r1",
        height: 50,
        heightRule: "exact",
        cells: [
          {
            id: "c1",
            blocks: [para("p1", "Row 1")],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            borders: {
              top: { width: 0, style: "none" },
            },
          },
        ],
      },
    );

    expect(pages).toHaveLength(2);
    const continued = pages[1]?.fragments[0];
    expect(continued?.kind).toBe("table");
    if (continued?.kind !== "table") return;
    expect(continued.continuesFromPrev).toBe(true);
    expect(continued.fromRow).toBe(1);
    expect(row1MeasuredHeight).toBe(50);
    expect(continued.height).toBe(44);
  });

  test("keeps a continued exact-height row's band when giving it up would leave the row no height", () => {
    const { pages } = layoutTwoRowTable(
      {
        id: "r0",
        height: 115,
        heightRule: "exact",
        cells: [
          {
            id: "c0",
            blocks: [para("p0", "Row 0")],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            borders: {
              bottom: { width: 12, style: "solid", color: "#000000" },
            },
          },
        ],
      },
      {
        id: "r1",
        height: 8,
        heightRule: "exact",
        cells: [
          {
            id: "c1",
            blocks: [para("p1", "Row 1")],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            borders: {
              top: { width: 0, style: "none" },
            },
          },
        ],
      },
    );

    expect(pages).toHaveLength(2);
    const continued = pages[1]?.fragments[0];
    expect(continued?.kind).toBe("table");
    if (continued?.kind !== "table") return;
    expect(continued.fromRow).toBe(1);
    expect(continued.height).toBe(8);
    // No page carries an empty table fragment.
    expect(
      pages.flatMap(({ fragments }) =>
        fragments.filter(
          (fragment) => fragment.kind === "table" && fragment.height <= 0,
        ),
      ),
    ).toEqual([]);
  });

  test("preserves exact-height row height when the continued row declares its own top border or w:insideH", () => {
    const { pages } = layoutTwoRowTable(
      {
        id: "r0",
        height: 100,
        heightRule: "exact",
        cells: [
          {
            id: "c0",
            blocks: [para("p0", "Row 0")],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            borders: {
              bottom: { width: 6, style: "solid", color: "#000000" },
            },
          },
        ],
      },
      {
        id: "r1",
        height: 50,
        heightRule: "exact",
        cells: [
          {
            id: "c1",
            blocks: [para("p1", "Row 1")],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            borders: {
              top: { width: 2, style: "solid", color: "#000000" },
            },
          },
        ],
      },
    );

    expect(pages).toHaveLength(2);
    const continued = pages[1]?.fragments[0];
    expect(continued?.kind).toBe("table");
    if (continued?.kind !== "table") return;
    expect(continued.height).toBe(50);
  });

  test("leaves atLeast rows unchanged when opening a continued fragment", () => {
    const { pages, row1MeasuredHeight } = layoutTwoRowTable(
      {
        id: "r0",
        height: 115,
        heightRule: "exact",
        cells: [
          {
            id: "c0",
            blocks: [para("p0", "Row 0")],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            borders: {
              bottom: { width: 6, style: "solid", color: "#000000" },
            },
          },
        ],
      },
      {
        id: "r1",
        height: 50,
        heightRule: "atLeast",
        cells: [
          {
            id: "c1",
            blocks: [para("p1", "Row 1")],
            padding: { top: 0, right: 0, bottom: 0, left: 0 },
            borders: {
              top: { width: 0, style: "none" },
            },
          },
        ],
      },
    );

    expect(pages).toHaveLength(2);
    const continued = pages[1]?.fragments[0];
    expect(continued?.kind).toBe("table");
    if (continued?.kind !== "table") return;
    expect(continued.height).toBe(row1MeasuredHeight);
  });
});
