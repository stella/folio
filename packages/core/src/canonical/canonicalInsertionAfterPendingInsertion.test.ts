/**
 * A block put after a wordless paragraph whose break is pending removal
 * copies that paragraph, also when an earlier pending insertion stands at the
 * end of its join: that one keeps its own properties for itself. One batch
 * and one call at a time agree. A paragraph put there directly has no pending
 * change of its own, so the join reads as that paragraph.
 */
import { expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";

type Mode = "direct" | "tracked-changes";

const apply = (
  reviewer: FolioDocxReviewer,
  mode: Mode,
  operations: FolioDocumentOperation[],
) =>
  expect(
    reviewer.applyDocumentOperations(
      { version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION, mode, operations },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    ).skipped,
  ).toEqual([]);

/** A bullet before a table, its words gone and its break pending removal. */
const openWithEmptiedBullet = async () => {
  const markdown =
    "First.\n\n- Bullet.\n\n| Term | Value |\n| --- | --- |\n\nEnd.";
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await createDocx(fromMarkdown(markdown)),
    { author: "Editor", session: "canonical" },
  );
  const bullet = reviewer.getContent().find(({ text }) => text === "Bullet.");
  if (bullet === undefined) throw new Error("Missing fixture");
  apply(reviewer, "tracked-changes", [
    { id: "delete", type: "deleteBlock", blockId: bullet.id },
  ]);
  const words = reviewer.getChanges().find(({ type }) => type === "deletion");
  if (words === undefined) throw new Error("Missing deletion");
  reviewer.acceptChange(words.id);
  return { reviewer, blockId: bullet.id };
};

test.each([
  ["tracked-changes", "one batch", "listItem"],
  ["tracked-changes", "two calls", "listItem"],
  ["direct", "one batch", "heading"],
  ["direct", "two calls", "heading"],
] as const)(
  "%s, %s: the second block put after an emptied bullet is a %s",
  async (mode, calls, kind) => {
    const { reviewer, blockId } = await openWithEmptiedBullet();
    const heading: FolioDocumentOperation = {
      id: "heading",
      type: "insertAfterBlock",
      blockId,
      text: "Heading.",
      styleId: "Heading2",
    };
    const plain: FolioDocumentOperation = {
      id: "plain",
      type: "insertAfterBlock",
      blockId,
      text: "Written.",
    };
    if (calls === "one batch") apply(reviewer, mode, [heading, plain]);
    else {
      apply(reviewer, mode, [heading]);
      apply(reviewer, mode, [plain]);
    }
    reviewer.acceptAll();
    expect(
      reviewer
        .getContent()
        .slice(0, 3)
        .map((block) => [block.text, block.kind]),
    ).toEqual([
      ["First.", "paragraph"],
      ["Heading.", "heading"],
      ["Written.", kind],
    ]);
  },
);
