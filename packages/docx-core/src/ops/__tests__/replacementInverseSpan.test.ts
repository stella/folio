/**
 * The inverse of a block replacement leaves out the paragraphs it did not
 * change, and undo and redo still give the document back exactly.
 */
import { describe, expect, test } from "bun:test";

import type {
  BlockContent,
  Document,
  Paragraph,
  Section,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { captureSectionView } from "../blocks";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  type ReplaceBlocksOp,
} from "../types";

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});
const first = paragraph("00000001", "First");
const second = paragraph("00000002", "Second");
const third = paragraph("00000003", "Third");
const added = paragraph("00000010", "Added");
const changed = paragraph("00000002", "Changed");

const pending: Paragraph = {
  ...paragraph("00000004", "Pending"),
  pPrMark: { kind: "del", info: { id: 7, author: "Editor" } },
};

const documentOf = (
  content: BlockContent[],
  sections?: Section[],
): Document => ({
  package: {
    document: { content, ...(sections === undefined ? {} : { sections }) },
  },
});

const replacing = (
  expected: Paragraph[],
  blocks: Paragraph[],
  rest: Partial<ReplaceBlocksOp> = {},
): ReplaceBlocksOp => ({
  type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
  story: OP_STORIES.MAIN,
  expected,
  blocks,
  ...rest,
});

/** Undo, redo and undo again, each giving its document back. */
const expectRoundTrip = (document: Document, op: DocumentOp) => {
  const applied = applyDocumentOp(document, op).unwrap();
  const undone = applyDocumentOps(applied.document, applied.inverse).unwrap();
  expect(undone.document).toStrictEqual(document);
  const redone = applyDocumentOps(undone.document, undone.inverse).unwrap();
  expect(redone.document).toStrictEqual(applied.document);
  expect(
    applyDocumentOps(redone.document, redone.inverse).unwrap().document,
  ).toStrictEqual(document);
  return applied;
};

describe("the inverse of a block replacement", () => {
  test.each([
    {
      name: "an addition before a paragraph",
      op: replacing([second], [added, second]),
      inverse: replacing([added], []),
    },
    {
      name: "an addition after a paragraph",
      op: replacing([first], [first, added]),
      inverse: replacing([added], []),
    },
    {
      name: "a change between unchanged paragraphs",
      op: replacing([first, second, third], [first, changed, third]),
      inverse: replacing([changed], [second]),
    },
    {
      name: "a removal, which keeps the paragraph it goes back beside",
      op: replacing([first, second], [first]),
      inverse: replacing([first], [first, second]),
    },
  ])("names only what changed: $name", ({ op, inverse }) => {
    const applied = expectRoundTrip(documentOf([first, second, third]), op);
    expect(applied.inverse).toStrictEqual([inverse]);
  });

  test("an addition that changes the section metadata is undone and redone", () => {
    const before = [{ properties: { pageWidth: 12_240 }, content: [first] }];
    const after = [{ properties: { pageWidth: 11_906 }, content: [first] }];
    expectRoundTrip(
      documentOf([first], before),
      replacing([first], [first, added], {
        sectionView: {
          expected: captureSectionView(before),
          restore: captureSectionView(after),
        },
      }),
    );
  });

  test("an addition in a cell that ends with a table is undone and redone", () => {
    const tableOf = (content: BlockContent[]): BlockContent =>
      ({
        type: "table",
        rows: [{ type: "tableRow", cells: [{ type: "tableCell", content }] }],
      }) as BlockContent;
    expectRoundTrip(
      documentOf([tableOf([first, tableOf([second])]), third]),
      replacing([first], [added, first]),
    );
  });

  test("an addition after a paragraph whose imported mark ends the story is undone and redone", () => {
    expectRoundTrip(
      documentOf([first, pending]),
      replacing([pending], [pending, added]),
    );
  });
});
