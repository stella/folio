import { describe, expect, test } from "bun:test";
import type { Node as PMNode } from "prosemirror-model";

import type { TableBlock } from "../../layout-engine/types";
import { schema } from "../../prosemirror/schema";
import { toFlowBlocks } from "./toFlowBlocks";

const cell = (text: string): PMNode =>
  schema.node("tableCell", { borders: null }, [
    schema.node("paragraph", null, [schema.text(text)]),
  ]);

const tableDoc = (originalFormatting: unknown): PMNode =>
  schema.node("doc", null, [
    schema.node(
      "table",
      { columnWidths: [2000, 3000], _originalFormatting: originalFormatting },
      [schema.node("tableRow", null, [cell("A"), cell("B")])],
    ),
  ]);

const firstTable = (doc: PMNode): TableBlock => {
  const block = toFlowBlocks(doc).find((b) => b.kind === "table");
  if (!block) {
    throw new Error("Expected a table block");
  }
  return block;
};

describe("toFlowBlocks table bidiVisual", () => {
  test("carries w:bidiVisual onto the table block (eigenpal/docx-editor#940)", () => {
    expect(firstTable(tableDoc({ bidi: true })).bidi).toBe(true);
  });

  test("leaves bidi unset for an ordinary LTR table", () => {
    expect(firstTable(tableDoc(null)).bidi).toBeUndefined();
    expect(firstTable(tableDoc({})).bidi).toBeUndefined();
  });
});

describe("toFlowBlocks table indent compatibility", () => {
  test("carries the document's text-edge indent policy onto every table block", () => {
    const block = toFlowBlocks(tableDoc(null), {
      tableIndentCompatibility: { type: "legacy" },
    }).find((b) => b.kind === "table");

    expect(block?.indentCompatibility).toEqual({ type: "legacy" });
  });

  test("keeps the policy off a table nested in a cell", () => {
    const inner = tableDoc(null).firstChild;
    if (!inner) {
      throw new Error("Expected a nested table");
    }
    const outer = schema.node("doc", null, [
      schema.node("table", { columnWidths: [5000] }, [
        schema.node("tableRow", null, [
          schema.node("tableCell", { borders: null }, [
            inner,
            schema.node("paragraph"),
          ]),
        ]),
      ]),
    ]);
    const block = toFlowBlocks(outer, {
      tableIndentCompatibility: { type: "legacy" },
    }).find((b) => b.kind === "table");
    const nested = block?.rows
      .at(0)
      ?.cells.at(0)
      ?.blocks.find((b) => b.kind === "table");

    expect(block?.indentCompatibility).toEqual({ type: "legacy" });
    expect(nested).toBeDefined();
    expect(nested?.indentCompatibility).toBeUndefined();
  });

  test("leaves the policy unset when the document uses border-edge indents", () => {
    expect(firstTable(tableDoc(null)).indentCompatibility).toBeUndefined();
  });

  test("drops the policy for a table whose indent measurement cannot be applied", () => {
    const block = toFlowBlocks(
      tableDoc({ indent: { value: 108, type: "pct" } }),
      {
        tableIndentCompatibility: { type: "legacy" },
      },
    ).find((b) => b.kind === "table");

    expect(block?.indent).toBeUndefined();
    expect(block?.indentCompatibility).toBeUndefined();
  });

  test("keeps the policy for a table with a usable indent measurement", () => {
    const block = toFlowBlocks(
      tableDoc({ indent: { value: 108, type: "dxa" } }),
      {
        tableIndentCompatibility: { type: "legacy" },
      },
    ).find((b) => b.kind === "table");

    expect(block?.indent).toBeCloseTo(7.2, 3);
    expect(block?.indentCompatibility).toEqual({ type: "legacy" });
  });
});

describe("toFlowBlocks table cell spacing", () => {
  const spacingOf = (cellSpacing: unknown): number | undefined =>
    firstTable(tableDoc({ cellSpacing })).cellSpacing;

  test("carries an absolute w:tblCellSpacing onto the table block in pixels", () => {
    expect(spacingOf({ value: 36, type: "dxa" })).toBeCloseTo(2.4, 3);
  });

  test("ignores spacing without an absolute length", () => {
    expect(spacingOf({ value: 50, type: "pct" })).toBeUndefined();
    expect(spacingOf({ value: 0, type: "dxa" })).toBeUndefined();
    expect(firstTable(tableDoc(null)).cellSpacing).toBeUndefined();
  });
});
