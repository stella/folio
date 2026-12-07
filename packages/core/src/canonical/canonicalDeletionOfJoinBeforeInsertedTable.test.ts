/**
 * A tracked deletion of the paragraph a pending join runs into, right before
 * a table the same author inserted after it, removes only that paragraph's
 * words, as the batch that deletes it and puts the table after it does. Where
 * the table took over the paragraph's break, its own mark is that author's
 * pending insertion and stays: the joined words keep a paragraph before the
 * table. Where the paragraph keeps its own break, it goes, and the joined
 * words run into the table's first cell.
 */
import { describe, expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";

const IDS = ["0000000A", "0000000B", "0000000C"] as const;

const open = async (markdown: string) => {
  const document = fromMarkdown(markdown);
  document.package.document.content.forEach((block, index) => {
    const id = IDS[index];
    if (block.type === "paragraph" && id !== undefined) block.paraId = id;
  });
  const prepared = await prepareCanonicalDocxInput(await createDocx(document));
  if (prepared.isErr()) throw prepared.error;
  return FolioDocxReviewer.fromBuffer(prepared.value.slice().buffer, {
    author: "Editor",
    session: "canonical",
  });
};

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
    { undefinedReferences: "refuse" },
  ).skipped;

const MERGE: FolioDocumentOperation = {
  id: "merge",
  type: "mergeBlockWithNext",
  blockId: "0000000A",
  separator: " ",
};
const DELETE: FolioDocumentOperation = {
  id: "delete",
  type: "deleteBlock",
  blockId: "0000000B",
};
const TABLE: FolioDocumentOperation = {
  id: "table",
  type: "insertTable",
  blockId: "0000000B",
  rows: [
    ["Term", "Value"],
    ["Period", "12 months"],
  ],
};

const accepted = (reviewer: FolioDocxReviewer) => {
  expect(reviewer.acceptAll().skipped).toEqual([]);
  return reviewer
    .getContent()
    .map(({ text, table }) => (table === undefined ? text : `[${text}]`));
};

const DOCUMENTS = {
  "ending the story": {
    markdown: "One\n\nTwo",
    opening: ["One ", "[Term]"],
  },
  "before another paragraph": {
    markdown: "One\n\nTwo\n\nThree",
    opening: ["[One Term]"],
  },
} as const;

describe("a tracked deletion of a joined paragraph before its author's table", () => {
  for (const [where, { markdown, opening }] of Object.entries(DOCUMENTS))
    test(`keeps the joined words once accepted, as the batch does (${where})`, async () => {
      const together = await open(markdown);
      expect(apply(together, [MERGE])).toEqual([]);
      expect(apply(together, [DELETE, TABLE])).toEqual([]);

      const apart = await open(markdown);
      expect(apply(apart, [MERGE])).toEqual([]);
      expect(apply(apart, [TABLE])).toEqual([]);
      expect(apply(apart, [DELETE])).toEqual([]);

      const result = accepted(apart);
      expect(result).toEqual(accepted(together));
      expect(result.slice(0, opening.length + 3)).toEqual([
        ...opening,
        "[Value]",
        "[Period]",
        "[12 months]",
      ]);
    });
});
