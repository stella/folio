import { describe, expect, test } from "bun:test";
/**
 * A `w:br w:type="page"` belongs to the main story's flow. Inside a table
 * cell it does not break the page, wherever it stands in the cell and however
 * deeply the table nests: the row stays where the table's own pagination puts
 * it, and the break adds no line to the cell.
 */
import type { Node as PMNode } from "prosemirror-model";

import { layoutDocument } from "../../layout-engine/index";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../../layout-engine/paragraphSpacing";
import type {
  Layout,
  LayoutOptions,
  PageMargins,
} from "../../layout-engine/types";
import { schema } from "../../prosemirror/schema";
import { toFlowBlocks } from "./toFlowBlocks";

const PAGE_SIZE = { w: 816, h: 1056 };
const MARGINS: PageMargins = { top: 96, right: 96, bottom: 96, left: 96 };
const CONTENT_WIDTH = PAGE_SIZE.w - MARGINS.left - MARGINS.right;
const LAYOUT_OPTIONS: LayoutOptions = { pageSize: PAGE_SIZE, margins: MARGINS };

const text = (value: string) =>
  schema.node("paragraph", null, [schema.text(value)]);
const breakThen = (value: string) =>
  schema.node("paragraph", null, [
    schema.node("pageBreakRun"),
    schema.text(value),
  ]);
const textThenBreak = (value: string) =>
  schema.node("paragraph", null, [
    schema.text(value),
    schema.node("pageBreakRun"),
  ]);
const row = (...content: PMNode[]) =>
  schema.node("tableRow", null, [schema.node("tableCell", null, content)]);
const table = (...rows: PMNode[]) => schema.node("table", null, rows);

const layOut = (doc: PMNode): Layout => {
  let layout: Layout | undefined;
  withFakeTextMeasure(
    () => {
      const blocks = toFlowBlocks(doc);
      layout = layoutDocument(
        resolveEffectiveParagraphSpacingTree(blocks),
        measureBlocks(
          resolveEffectiveParagraphSpacingTree(blocks),
          CONTENT_WIDTH,
          NO_FIELD_VALUES,
        ),
        LAYOUT_OPTIONS,
      );
    },
    { charWidth: fixedCharWidth(5) },
  );
  if (!layout) {
    throw new Error("Expected a layout");
  }
  return layout;
};

describe("w:br w:type=page inside a table cell", () => {
  test.each([
    {
      name: "opening a middle row's cell",
      doc: () =>
        schema.node("doc", null, [
          text("before"),
          table(row(text("A")), row(breakThen("B")), row(text("C"))),
          text("after"),
        ]),
    },
    {
      name: "opening the first row of a table after an empty paragraph",
      doc: () =>
        schema.node("doc", null, [
          table(row(text("A")), row(text("B"))),
          schema.node("paragraph"),
          table(row(breakThen("C")), row(text("D"))),
        ]),
    },
    {
      name: "alone in a paragraph that opens the cell",
      doc: () =>
        schema.node("doc", null, [
          text("before"),
          table(
            row(text("A")),
            row(schema.node("paragraph", null, [schema.node("pageBreakRun")])),
          ),
        ]),
    },
    {
      name: "ending a cell paragraph",
      doc: () =>
        schema.node("doc", null, [
          text("before"),
          table(row(textThenBreak("A")), row(text("B"))),
        ]),
    },
    {
      name: "opening a nested table's cell",
      doc: () =>
        schema.node("doc", null, [
          text("before"),
          table(
            row(text("A")),
            row(table(row(breakThen("B"))), schema.node("paragraph")),
          ),
        ]),
    },
  ])("does not break the page when $name", ({ doc }) => {
    const layout = layOut(doc());

    expect(layout.pages).toHaveLength(1);
  });

  test("adds no line to the cell", () => {
    const withBreak = layOut(
      schema.node("doc", null, [table(row(breakThen("A")))]),
    );
    const without = layOut(schema.node("doc", null, [table(row(text("A")))]));

    const tableHeight = (layout: Layout) =>
      layout.pages[0]?.fragments.find((fragment) => fragment.kind === "table")
        ?.height;
    expect(tableHeight(withBreak)).toBeDefined();
    expect(tableHeight(withBreak)).toBe(tableHeight(without));
  });
});
