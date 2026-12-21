/**
 * A batch that merges a paragraph whose words are all pending deletion and
 * puts a paragraph before it leaves what its operations do one at a time, in
 * batch order: the merge writes its separator into the blank paragraph, so
 * the insertion reads it as keeping words and copies it as merged.
 */

import { describe, expect, test } from "bun:test";

import type { FolioDocumentOperation } from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { FolioDocxReviewer } from "./headless";

const TRACKED = {
  undefinedReferences: "refuse",
  mode: "tracked-changes",
} as const;

/** `markdown` with its first block's words deleted, tracked, and reopened. */
const blanked = async (markdown: string) => {
  const earlier = await FolioDocxReviewer.fromBuffer(
    await createDocx(fromMarkdown(markdown)),
    { author: "Earlier" },
  );
  const [first] = earlier.snapshot().blocks;
  if (first === undefined) throw new Error("the fixture has no blocks");
  earlier.applyOperations(
    [{ id: "blank", type: "deleteBlock", blockId: first.id }],
    { ...TRACKED, snapshot: earlier.snapshot() },
  );
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await earlier.toBuffer(),
    { author: "Reviewer" },
  );
  return { reviewer, id: first.id };
};

/** Each block's words, kind, style and list label. */
const view = (reviewer: FolioDocxReviewer) =>
  reviewer.snapshot().blocks.map((block) =>
    "styleId" in block
      ? {
          text: block.text,
          kind: block.kind,
          styleId: block.styleId,
          label: block.displayLabel,
        }
      : { text: block.text, kind: block.kind },
  );

type Merge = Extract<FolioDocumentOperation, { type: "mergeBlockWithNext" }>;

type Case = {
  name: string;
  markdown: string;
  merge: Omit<Merge, "id" | "type" | "blockId">;
};

const CASES: Case[] = [
  {
    name: "a heading",
    markdown: "# Heading words.\n\nBody words.\n\nClosing words.",
    merge: { separator: " " },
  },
  {
    name: "a list item stating the merged paragraph's numbering",
    markdown: "1. Item words.\n\nBody words.\n\nClosing words.",
    merge: {
      separator: " ",
      mergedParagraphProperties: {
        numbering: { kind: "newList", format: "bullet" },
      },
    },
  },
];

describe("a merge of a blank paragraph and an insertion before it", () => {
  for (const { name, markdown, merge } of CASES)
    test(`${name}: the batch does what one at a time does`, async () => {
      const operations = (id: string): FolioDocumentOperation[] => [
        { ...merge, id: "merge", type: "mergeBlockWithNext", blockId: id },
        {
          id: "insert",
          type: "insertBeforeBlock",
          blockId: id,
          text: "Inserted words.",
        },
      ];
      const batch = await blanked(markdown);
      expect(
        batch.reviewer.applyOperations(operations(batch.id), {
          ...TRACKED,
          snapshot: batch.reviewer.snapshot(),
        }).skipped,
      ).toEqual([]);
      const single = await blanked(markdown);
      for (const operation of operations(single.id))
        expect(
          single.reviewer.applyOperations([operation], {
            ...TRACKED,
            snapshot: single.reviewer.snapshot(),
          }).skipped,
        ).toEqual([]);
      expect(view(batch.reviewer)).toEqual(view(single.reviewer));
      const accepted = async (reviewer: FolioDocxReviewer) => {
        const copy = await FolioDocxReviewer.fromBuffer(
          await reviewer.toBuffer(),
          { author: "Reviewer" },
        );
        copy.acceptAll();
        return view(copy);
      };
      expect(await accepted(batch.reviewer)).toEqual(
        await accepted(single.reviewer),
      );
    });
});
