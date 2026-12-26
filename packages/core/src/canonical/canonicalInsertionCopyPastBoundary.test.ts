/**
 * A paragraph put before one whose mark a tracked merge listed before it
 * takes copies the properties of the paragraph that merge runs into, past
 * range boundaries standing between the two, as the join accepting makes
 * crosses them. Listed before the merge, it copies the paragraph as it stood,
 * and once accepted reads as the direct batch does.
 */
import { expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import type { BlockContent, Paragraph, Run } from "../types/document";

const INFO = { author: "Earlier", date: "2026-01-02T03:04:05Z" };

const paragraph = (
  paraId: string,
  content: Paragraph["content"],
  pPrMark?: Paragraph["pPrMark"],
): Paragraph => ({
  type: "paragraph",
  paraId,
  content,
  ...(pPrMark === undefined ? {} : { pPrMark }),
});

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const SHAPES: Record<string, BlockContent[]> = {
  "a bookmark ending between them": [
    paragraph("00000001", [run("Opening.")]),
    paragraph("00000002", [
      { type: "bookmarkStart", id: 11, name: "Clause" },
      run("Merged clause."),
    ]),
    { type: "bookmarkEnd", id: 11 },
    paragraph("00000003", [run("Closing.")]),
  ],
  "a moved paragraph whose range ends between them": [
    paragraph("00000001", [run("Opening.")]),
    paragraph(
      "00000002",
      [
        { type: "bookmarkStart", id: 11, name: "Moved" },
        {
          type: "moveTo",
          info: { id: 4, ...INFO },
          content: [run("Merged clause.")],
        },
      ],
      { kind: "moveTo", info: { id: 3, ...INFO } },
    ),
    { type: "bookmarkEnd", id: 11 },
    paragraph("00000003", [run("Closing.")]),
  ],
};

/** Each paragraph's words and stated numbering once everything is accepted. */
const accepted = async (
  content: BlockContent[],
  mode: "direct" | "tracked-changes",
  groups: readonly FolioDocumentOperation[][],
): Promise<string[]> => {
  const bytes = await createDocx({ package: { document: { content } } });
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
    author: "Editor",
    session: "canonical",
  });
  for (const operations of groups) {
    const { skipped } = reviewer.applyDocumentOperations(
      { version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION, mode, operations },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(skipped).toEqual([]);
  }
  reviewer.acceptAll();
  return reviewer
    .snapshot()
    .blocks.map(
      (block) =>
        `${block.text} ${"statedNumbering" in block ? block.statedNumbering.kind : "-"}`,
    );
};

const INSERT: FolioDocumentOperation = {
  id: "insert",
  type: "insertBeforeBlock",
  blockId: "00000002",
  text: "Inserted.",
};
const MERGE: FolioDocumentOperation = {
  id: "merge",
  type: "mergeBlockWithNext",
  blockId: "00000002",
  mergedParagraphProperties: { numbering: { kind: "none" } },
};

test.each(Object.entries(SHAPES))(
  "a tracked insertion listed after a merge, with %s, copies the merged properties",
  async (_shape, content) => {
    const batch = await accepted(content, "tracked-changes", [[MERGE, INSERT]]);
    expect(batch).toContain("Inserted. none");
    expect(batch).toEqual(
      await accepted(content, "tracked-changes", [[MERGE], [INSERT]]),
    );
  },
);

test.each(Object.entries(SHAPES))(
  "an insertion listed before a merge, with %s, copies the paragraph as it stood",
  async (_shape, content) => {
    const direct = await accepted(content, "direct", [[INSERT, MERGE]]);
    expect(direct).toContain("Inserted. inherit");
    expect(
      await accepted(content, "tracked-changes", [[INSERT, MERGE]]),
    ).toEqual(direct);
  },
);
