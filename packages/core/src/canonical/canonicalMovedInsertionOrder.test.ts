/**
 * An insertion put before a paragraph the batch deletes, before a table,
 * lands after that paragraph directly, so the deletion has a paragraph to
 * run into. It still runs where it was put, as the same tracked insertion
 * does: the batch's edit of the paragraph's properties ordered before it is
 * in its copy in both modes, and the deletion runs after it, in every input
 * order.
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

const MARKDOWN = [
  "# Schedule",
  "The prices below apply.",
  "| Item | Price |\n| --- | --- |\n| Widget | 10 |",
  "Closing words.",
].join("\n\n");

const open = async () =>
  FolioDocxReviewer.fromBuffer(await createDocx(fromMarkdown(MARKDOWN)), {
    author: "Editor",
    session: "canonical",
  });

const permutations = <T>(items: readonly T[]): T[][] =>
  items.length <= 1
    ? [[...items]]
    : items.flatMap((item, index) =>
        permutations(items.toSpliced(index, 1)).map((rest) =>
          rest.toSpliced(0, 0, item),
        ),
      );

/** The accepted body's inserted paragraph, as kind and label. */
const inserted = async (mode: Mode, operations: FolioDocumentOperation[]) => {
  const reviewer = await open();
  const { skipped } = reviewer.applyDocumentOperations(
    { version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION, mode, operations },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(skipped).toEqual([]);
  reviewer.acceptAll();
  const block = reviewer.getContent().find(({ text }) => text === "Warranty");
  return [block?.kind, block?.displayLabel ?? null];
};

test("a moved insertion copies its paragraph as both modes order it", async () => {
  const probe = await open();
  const target = probe.getContent()[1]?.id;
  if (target === undefined) throw new Error("Missing fixture");
  const operations: FolioDocumentOperation[] = [
    { id: "i", type: "insertBeforeBlock", blockId: target, text: "Warranty" },
    { id: "d", type: "deleteBlock", blockId: target },
    {
      id: "p",
      type: "setBlockParagraphProperties",
      blockId: target,
      properties: { numbering: { kind: "newList", format: "bullet" } },
    },
  ];
  // As requested, the property edit runs before the insertion: a bullet.
  expect(await inserted("direct", operations)).toEqual(["listItem", "•"]);
  for (const order of permutations(operations))
    expect(await inserted("direct", order)).toEqual(
      await inserted("tracked-changes", order),
    );
});
