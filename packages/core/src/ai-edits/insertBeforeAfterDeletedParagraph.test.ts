/**
 * A block put before a paragraph stands right before it, after a paragraph
 * whose deletion is pending there. Rejecting that deletion leaves it where
 * it was put, and accepting it leaves the same words in every mode.
 */
import { expect, test } from "bun:test";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { FolioDocxReviewer } from "./headless";

const CELL = "Cell.";

const open = async (followed: "paragraph" | "table") => {
  const last =
    followed === "table" ? `| ${CELL} | Other. |\n| --- | --- |` : "Next.";
  const earlier = await FolioDocxReviewer.fromBuffer(
    await createDocx(
      fromMarkdown(["First.", "Pending.", last, "End."].join("\n\n")),
    ),
    { author: "Earlier" },
  );
  const pending = earlier.getContent().find(({ text }) => text === "Pending.");
  if (pending === undefined) throw new Error("Missing fixture");
  apply(earlier, "tracked-changes", {
    id: "delete",
    type: "deleteBlock",
    blockId: pending.id,
  });
  return FolioDocxReviewer.fromBuffer(await earlier.toBuffer(), {
    author: "Reviewer",
  });
};

const apply = (
  reviewer: FolioDocxReviewer,
  mode: "direct" | "tracked-changes" | "suggested",
  operation: FolioDocumentOperation,
) =>
  expect(
    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: [operation],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    ).skipped,
  ).toEqual([]);

const words = (reviewer: FolioDocxReviewer) =>
  reviewer
    .getContent()
    .map(({ text }) => text)
    .filter((text) => text !== "" && text !== "Other.");

for (const mode of ["direct", "tracked-changes", "suggested"] as const)
  for (const followed of ["paragraph", "table"] as const)
    test(`${mode}: a paragraph put before a ${followed} stays after the pending deletion before it`, async () => {
      const next = followed === "table" ? CELL : "Next.";
      const written = async () => {
        const reviewer = await open(followed);
        const anchor = reviewer.getContent().find(({ text }) => text === next);
        if (anchor === undefined) throw new Error("Missing fixture");
        apply(reviewer, mode, {
          id: "insert",
          type: "insertBeforeBlock",
          blockId: anchor.id,
          text: "Written.",
        });
        return reviewer;
      };
      const kept = await written();
      for (const change of kept.getChanges())
        if (change.author === "Earlier") kept.rejectChange(change.id);
      expect(words(kept)).toEqual([
        "First.",
        "Pending.",
        "Written.",
        next,
        "End.",
      ]);
      const removed = await written();
      removed.acceptAll();
      expect(words(removed)).toEqual(["First.", "Written.", next, "End."]);
    });
