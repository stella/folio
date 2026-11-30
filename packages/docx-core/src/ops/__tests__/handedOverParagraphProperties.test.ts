/**
 * A deletion that moves paragraph properties from one paragraph to another
 * compares and records what each paragraph states, never the indentation a
 * list level projects onto it.
 */

import { describe, expect, test } from "bun:test";

import {
  type BlockContent,
  type Document,
  type Paragraph,
  type ParagraphFormatting,
  paragraphNumberingReference,
} from "../../model/document";
import { applyDocumentOp } from "../apply";
import { registerParagraphPropertySnapshot } from "../paragraphPropertySnapshot";
import { type DeleteBlocksOp, DOCUMENT_OP_TYPES, OP_STORIES } from "../types";

const STATED: ParagraphFormatting = {
  styleId: "Level2",
  numPr: paragraphNumberingReference({ numId: 2, ilvl: 1 }),
  spaceAfter: 60,
};
/** What a reader projects: the list level's indentation over the stated properties. */
const PROJECTED: ParagraphFormatting = {
  ...STATED,
  indentLeft: 1701,
  indentFirstLine: -850,
  hangingIndent: true,
};

const listParagraph = (paraId: string, text: string): Paragraph => {
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId,
    formatting: { ...PROJECTED },
    content: [{ type: "run", content: [{ type: "text", text }] }],
  };
  registerParagraphPropertySnapshot({ paragraph, snapshot: { ...STATED } });
  return paragraph;
};
const inCell = (content: BlockContent[]): Document => ({
  package: {
    document: {
      content: [
        {
          type: "table",
          rows: [{ type: "tableRow", cells: [{ type: "tableCell", content }] }],
        },
        { type: "paragraph", paraId: "000000FF", content: [] },
      ],
    },
  },
});
const cellParagraphs = (document: Document): Paragraph[] => {
  const [table] = document.package.document.content;
  if (table?.type !== "table") throw new Error("expected a table");
  return (table.rows[0]?.cells[0]?.content ?? []).filter(
    (block): block is Paragraph => block.type === "paragraph",
  );
};
const trackedDeletion = (blockIds: readonly string[]): DeleteBlocksOp => ({
  type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
  story: OP_STORIES.MAIN,
  blockIds,
  revision: { id: 100, author: "Reviewer", date: "2026-02-03T04:05:06Z" },
  newIds: { revision: Array.from({ length: 16 }, (_, index) => 101 + index) },
});

describe("paragraph properties a deletion hands on", () => {
  test("a cell's only list paragraph keeps its properties without a change record", () => {
    const deleted = applyDocumentOp(
      inCell([listParagraph("00000001", "Gone.")]),
      trackedDeletion(["00000001"]),
    ).unwrap();
    const [kept] = cellParagraphs(deleted.document);
    expect(kept?.propertyChanges).toBeUndefined();
  });

  test("a cell's last list paragraph takes the stated properties of the one before", () => {
    const first = listParagraph("00000001", "Stays.");
    const last = listParagraph("00000002", "Gone.");
    last.formatting = {
      styleId: "Level3",
      numPr: paragraphNumberingReference({ numId: 2, ilvl: 2 }),
      spaceAfter: 60,
      indentLeft: 2552,
      indentFirstLine: -851,
      hangingIndent: true,
    };
    registerParagraphPropertySnapshot({
      paragraph: last,
      snapshot: {
        styleId: "Level3",
        numPr: paragraphNumberingReference({ numId: 2, ilvl: 2 }),
        spaceAfter: 60,
      },
    });
    const deleted = applyDocumentOp(
      inCell([first, last]),
      trackedDeletion(["00000002"]),
    ).unwrap();
    const taker = cellParagraphs(deleted.document).at(-1);
    expect(taker?.formatting).toEqual(STATED);
    expect(taker?.propertyChanges?.at(0)?.previousFormatting).toEqual({
      styleId: "Level3",
      numPr: paragraphNumberingReference({ numId: 2, ilvl: 2 }),
      spaceAfter: 60,
    });
  });
});
