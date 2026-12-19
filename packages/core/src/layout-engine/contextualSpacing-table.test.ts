/**
 * Contextual spacing must be applied inside table cells too, not only at the
 * top level of the document. Without recursion into cells, two same-style
 * paragraphs in a cell keep their before/after spacing, so the measured cell
 * height diverges from what the painter renders. Regression for
 * eigenpal/docx-editor#699.
 */

import { describe, expect, test } from "bun:test";

import { resolveEffectiveParagraphSpacingTree } from "./paragraphSpacing";
import type {
  FlowBlock,
  ParagraphBlock,
  TableBlock,
  TextBoxBlock,
} from "./types";

function bullet(id: string, styleId: string): ParagraphBlock {
  return {
    kind: "paragraph",
    id,
    runs: [{ kind: "text", text: id }],
    attrs: {
      spacing: { before: 5, after: 13 },
      contextualSpacing: true,
      styleId,
    },
  };
}

const cellParagraphs = (blocks: FlowBlock[]): FlowBlock[] => {
  const [resolved] = resolveEffectiveParagraphSpacingTree(blocks);
  if (resolved?.kind === "table") {
    return resolved.rows[0]?.cells[0]?.blocks ?? [];
  }
  return resolved?.kind === "textBox" ? resolved.content : [];
};

const spacingOf = (block: FlowBlock | undefined) =>
  block?.kind === "paragraph" ? block.attrs?.spacing : undefined;

function tableWith(...paragraphs: ParagraphBlock[]): TableBlock {
  return {
    kind: "table",
    id: "t",
    rows: [{ id: "r", cells: [{ id: "c", blocks: paragraphs }] }],
  };
}

describe("contextual spacing in table cells and text boxes", () => {
  test("suppresses spacing between same-style contextual paragraphs in a cell", () => {
    const a = bullet("a", "ListBullet");
    const b = bullet("b", "ListBullet");
    const blocks: FlowBlock[] = [tableWith(a, b)];

    const [first, second] = cellParagraphs(blocks);

    expect(spacingOf(first)?.after).toBe(0);
    expect(spacingOf(second)?.before).toBe(0);
  });

  test("does not suppress spacing across differing styles in a cell", () => {
    const a = bullet("a", "ListBullet");
    const b = bullet("b", "Normal");
    const blocks: FlowBlock[] = [tableWith(a, b)];

    const [first, second] = cellParagraphs(blocks);

    expect(spacingOf(first)?.after).toBe(13);
    expect(spacingOf(second)?.before).toBe(5);
  });

  test("suppresses spacing between same-style contextual paragraphs in a text box", () => {
    const a = bullet("a", "ListBullet");
    const b = bullet("b", "ListBullet");
    const textBox: TextBoxBlock = {
      kind: "textBox",
      id: "tb",
      width: 200,
      content: [a, b],
    };
    const blocks: FlowBlock[] = [textBox];

    const [first, second] = cellParagraphs(blocks);

    expect(spacingOf(first)?.after).toBe(0);
    expect(spacingOf(second)?.before).toBe(0);
  });
});
