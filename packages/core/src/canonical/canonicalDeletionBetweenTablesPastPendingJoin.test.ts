/**
 * Two paragraphs between two tables, the first with its break already
 * pending deletion, both deleted tracked on the canonical session: the first
 * goes whole once accepted, so the second keeps its break and the tables
 * apart, in one batch and one deletion at a time alike, with or without a
 * block-level bookmark between the two.
 */
import { expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import type { BlockContent, Document } from "../types/document";

const words = (paraId: string, text: string): BlockContent => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const table = (paraId: string): BlockContent => ({
  type: "table",
  columnWidths: [2400],
  rows: [
    {
      type: "tableRow",
      cells: [{ type: "tableCell", content: [words(paraId, "Cell")] }],
    },
  ],
});

const document = (boundary: boolean): Document => ({
  package: {
    document: {
      content: [
        words("00000001", "Opening"),
        table("00000002"),
        {
          ...words("00000003", "Joined"),
          pPrMark: { kind: "del", info: { id: 1, author: "Earlier" } },
        } as BlockContent,
        ...(boundary
          ? [{ type: "bookmarkStart", id: 90, name: "between" } as BlockContent]
          : []),
        words("00000004", "Kept apart"),
        table("00000005"),
        words("00000006", "Closing"),
      ],
      finalSectionProperties: { pageWidth: 12240, pageHeight: 15840 },
    },
  },
});

const open = async (boundary: boolean) =>
  FolioDocxReviewer.fromBuffer(await createDocx(document(boundary)), {
    author: "Editor",
    session: "canonical",
  });

const deletions: FolioDocumentOperation[] = [
  { id: "first", type: "deleteBlock", blockId: "00000003" },
  { id: "second", type: "deleteBlock", blockId: "00000004" },
];

const apply = (
  reviewer: FolioDocxReviewer,
  operations: FolioDocumentOperation[],
) =>
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations,
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  ).skipped;

/** The accepted body's blocks: a table as one entry, a paragraph by id. */
const accepted = (reviewer: FolioDocxReviewer) => {
  reviewer.acceptAll();
  return reviewer.toDocument().package.document.content.flatMap((block) => {
    if (block.type === "table") return ["[table]"];
    return block.type === "paragraph" ? [block.paraId] : [];
  });
};

const EXPECTED = ["00000001", "[table]", "00000004", "[table]", "00000006"];

test.each([false, true])(
  "the paragraph after one going with its break keeps two tables apart (bookmark between: %p)",
  async (boundary) => {
    const batch = await open(boundary);
    expect(apply(batch, deletions)).toEqual([]);
    expect(accepted(batch)).toEqual(EXPECTED);

    const oneAtATime = await open(boundary);
    for (const operation of deletions)
      expect(apply(oneAtATime, [operation])).toEqual([]);
    expect(accepted(oneAtATime)).toEqual(EXPECTED);
  },
);
