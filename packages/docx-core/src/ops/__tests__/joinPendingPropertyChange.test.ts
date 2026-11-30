/**
 * A direct join keeps the first paragraph's properties and the second's
 * mark, with the second's pending property change. That change then records
 * the joined paragraph's properties as its current ones, as a direct edit of
 * the paragraph records them, so a saved and reopened file reads the same
 * change; one that now returns to its baseline is gone. Undo gives the
 * second paragraph its change back as it was.
 */
import { expect, test } from "bun:test";

import type { Document, Paragraph } from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { normalizeForOps } from "../contract";
import { DOCUMENT_OP_TYPES, type DocumentOp, OP_STORIES } from "../types";

const text = (value: string) => [
  { type: "run" as const, content: [{ type: "text" as const, text: value }] },
];

const documentWith = (first: Paragraph, second: Paragraph): Document =>
  normalizeForOps({
    package: { document: { content: [first, second] } },
  } as Document);

const join: DocumentOp = {
  type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
  story: OP_STORIES.MAIN,
  blockId: "00000001",
  nextBlockId: "00000002",
};

const joined = (document: Document) => {
  const edit = applyDocumentOp(document, join).unwrap();
  const replayed: DocumentOp[] = JSON.parse(JSON.stringify(edit.inverse));
  expect(
    applyDocumentOps(edit.document, replayed).unwrap().document,
  ).toStrictEqual(document);
  const [paragraph] = edit.document.package.document.content;
  if (paragraph?.type !== "paragraph") throw new Error("No joined paragraph.");
  return paragraph;
};

const change = (
  previousFormatting: Paragraph["formatting"],
  currentFormatting: Paragraph["formatting"],
) => ({
  type: "paragraphPropertyChange" as const,
  info: { id: 5, author: "Reviewer", date: "2026-01-05T10:00:00Z" },
  ...(previousFormatting === undefined ? {} : { previousFormatting }),
  ...(currentFormatting === undefined ? {} : { currentFormatting }),
});

test("a pending change back at its baseline after the join is gone", () => {
  const paragraph = joined(
    documentWith(
      { type: "paragraph", paraId: "00000001", content: text("Lead ") },
      {
        type: "paragraph",
        paraId: "00000002",
        formatting: { alignment: "both" },
        propertyChanges: [change(undefined, { alignment: "both" })],
        content: text("tail"),
      },
    ),
  );
  expect(paragraph.formatting).toBeUndefined();
  expect(paragraph.propertyChanges).toBeUndefined();
});

test("a pending change records the joined paragraph's properties", () => {
  const paragraph = joined(
    documentWith(
      {
        type: "paragraph",
        paraId: "00000001",
        formatting: { alignment: "center" },
        content: text("Lead "),
      },
      {
        type: "paragraph",
        paraId: "00000002",
        formatting: { alignment: "both" },
        propertyChanges: [
          change({ alignment: "right" }, { alignment: "both" }),
        ],
        content: text("tail"),
      },
    ),
  );
  expect(paragraph.formatting).toEqual({ alignment: "center" });
  expect(paragraph.propertyChanges).toEqual([
    change({ alignment: "right" }, { alignment: "center" }),
  ]);
});
