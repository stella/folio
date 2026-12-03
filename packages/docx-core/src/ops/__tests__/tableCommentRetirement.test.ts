import { expect, test } from "bun:test";

import type { Document, Paragraph } from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { DOCUMENT_OP_TYPES, OP_STORIES, REVISION_DECISIONS } from "../types";

const BEFORE = "00000001";
const AFTER = "00000002";
const CELL = "00000003";

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const original: Document = {
  package: {
    document: {
      content: [paragraph(BEFORE, "Before."), paragraph(AFTER, "After.")],
    },
  },
};

const stamp = (id: number, author = "Author") => ({
  id,
  author,
  date: "2026-02-03T04:05:06Z",
});

const at = (blockId: string, offset: number) => ({
  story: OP_STORIES.MAIN,
  blockId,
  offset,
});

test.each(["direct", "withdraw", "tracked"] as const)(
  "a %s table deletion retires only fully covered threads and undoes exactly",
  (mode) => {
    const inserted = applyDocumentOp(original, {
      type: DOCUMENT_OP_TYPES.INSERT_TABLE,
      story: OP_STORIES.MAIN,
      at: { type: "after", blockId: BEFORE },
      table: {
        type: "table",
        rows: [
          {
            type: "tableRow",
            cells: [{ type: "tableCell", content: [paragraph(CELL, "Cell.")] }],
          },
        ],
      },
      ...(mode === "withdraw"
        ? { revision: stamp(1), newIds: { revision: [10, 11] } }
        : {}),
    }).unwrap().document;
    const commented = applyDocumentOps(inserted, [
      {
        type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
        comment: {
          id: 2,
          author: "Reader",
          content: [paragraph("00000004", "Inside.")],
        },
        anchor: { kind: "range", from: at(CELL, 0), to: at(CELL, 5) },
      },
      {
        type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
        comment: {
          id: 3,
          author: "Reader",
          content: [paragraph("00000005", "Across.")],
        },
        anchor: { kind: "range", from: at(BEFORE, 0), to: at(CELL, 5) },
      },
    ]).unwrap().document;
    const deleted = applyDocumentOp(commented, {
      type: DOCUMENT_OP_TYPES.DELETE_TABLE,
      story: OP_STORIES.MAIN,
      blockId: CELL,
      ...(mode === "direct"
        ? {}
        : {
            revision: stamp(4, mode === "tracked" ? "Other" : "Author"),
            newIds: { revision: [20, 21, 22] },
          }),
    }).unwrap();
    const commentIds = (document: Document) =>
      document.package.document.comments?.map(({ id }) => id);
    if (mode === "tracked") {
      expect(commentIds(deleted.document)).toEqual([2, 3]);
      const accepted = applyDocumentOp(deleted.document, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: deleted.revisions,
        decision: REVISION_DECISIONS.ACCEPT,
      }).unwrap().document;
      expect(commentIds(accepted)).toEqual([3]);
    } else {
      expect(commentIds(deleted.document)).toEqual([3]);
    }
    const restored = applyDocumentOps(
      deleted.document,
      deleted.inverse,
    ).unwrap();
    expect(restored.document).toStrictEqual(commented);
  },
);
