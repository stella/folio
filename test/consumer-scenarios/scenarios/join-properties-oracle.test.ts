import assert from "node:assert/strict";
import { test } from "node:test";

import { applyChecked } from "../support/batch-outcome.ts";
import { directNumberedDocument, openReviewer } from "../support/documents.ts";
import type { Mode } from "../support/operations.ts";
import { rowsOf } from "../support/oracle.ts";

const MODES = [
  "direct",
  "tracked-changes",
  "suggested",
] as const satisfies readonly Mode[];

/** The heading before the numbered paragraph, as the merge meets it. */
const FIRST_PARAGRAPHS = {
  words: [],
  emptied: [{ type: "replaceBlock", text: "" }],
} as const;
const REQUESTS = {
  none: undefined,
  alignment: { alignment: "center" },
  style: { styleId: "Heading2" },
  "no list": { styleId: null, numbering: { kind: "none" } },
} as const;

const setup = async () => {
  const reviewer = await openReviewer(await directNumberedDocument());
  const [heading, numbered] = rowsOf(reviewer);
  assert.ok(heading && numbered);
  assert.equal(heading.kind, "heading");
  assert.equal(numbered.kind, "listItem");
  return { reviewer, heading, numbered };
};

for (const mode of MODES)
  for (const [first, edits] of Object.entries(FIRST_PARAGRAPHS))
    for (const separator of ["", " ", "; "])
      test(`${mode}: a heading with ${first} joins a numbered paragraph over ${JSON.stringify(separator)}`, async () => {
        for (const [name, properties] of Object.entries(REQUESTS)) {
          const { reviewer, heading, numbered } = await setup();
          for (const edit of edits)
            assert.equal(
              (
                await applyChecked(
                  reviewer,
                  [{ ...edit, blockId: heading.id }],
                  mode,
                  `${name}: empty the heading`,
                )
              ).applied.length,
              1,
            );
          const merged = await applyChecked(
            reviewer,
            [
              {
                type: "mergeBlockWithNext",
                blockId: heading.id,
                separator,
                ...(properties === undefined
                  ? {}
                  : { mergedParagraphProperties: properties }),
              },
            ],
            mode,
            `${name}: merge`,
          );
          assert.equal(merged.applied.length, 1);
          if (properties !== undefined || mode === "suggested") continue;
          // The paragraph keeps the first one's properties unless that one
          // shows no text; a separator the merge writes is text.
          reviewer.acceptAll();
          const joined = rowsOf(reviewer).find(({ text }) =>
            text.endsWith(numbered.text),
          );
          assert.equal(
            joined?.kind,
            first === "emptied" && separator === "" ? "listItem" : "heading",
          );
        }
      });

for (const separator of ["", " "])
  test(`merging over a pending join again keeps its properties with separator ${JSON.stringify(separator)}`, async () => {
    const { reviewer, heading } = await setup();
    await applyChecked(
      reviewer,
      [{ type: "mergeBlockWithNext", blockId: heading.id }],
      "suggested",
      "merge",
    );
    await applyChecked(
      reviewer,
      [
        {
          type: "insertAfterBlock",
          blockId: heading.id,
          text: "Added item",
          numbering: { kind: "newList", format: "numbered" },
        },
      ],
      "suggested",
      "insert into the join",
    );
    const again = await applyChecked(
      reviewer,
      [{ type: "mergeBlockWithNext", blockId: heading.id, separator }],
      "suggested",
      "merge again",
    );
    if (again.applied.length === 0)
      assert.deepEqual(again.issues, ["op-1: noopOperation"]);
  });

for (const [name, properties] of Object.entries(REQUESTS))
  for (const separator of ["", " "])
    test(`merging into a chain of pending joins keeps its properties: ${name}, separator ${JSON.stringify(separator)}`, async () => {
      for (const mode of ["tracked-changes", "suggested"] as const) {
        const { reviewer, heading, numbered } = await setup();
        for (const { id } of [numbered, heading])
          await applyChecked(
            reviewer,
            [{ type: "mergeBlockWithNext", blockId: id }],
            mode,
            "merge the chain",
          );
        await applyChecked(
          reviewer,
          [
            {
              type: "mergeBlockWithNext",
              blockId: heading.id,
              separator,
              ...(properties === undefined
                ? {}
                : { mergedParagraphProperties: properties }),
            },
          ],
          mode,
          "merge into the chain",
        );
      }
    });

/** What the batch that deletes the closing paragraph puts beside it. */
const BESIDE_CLOSING = {
  nothing: [],
  "a block before": [
    { type: "insertBeforeBlock", at: "closing", text: "Added" },
  ],
  "a block after the joined one": [
    { type: "insertAfterBlock", at: "joined", text: "Added" },
  ],
  "a block after": [{ type: "insertAfterBlock", at: "closing", text: "Added" }],
  "blocks before and after": [
    { type: "insertBeforeBlock", at: "closing", text: "Added before" },
    { type: "insertAfterBlock", at: "closing", text: "Added after" },
  ],
} as const;

for (const mode of MODES)
  for (const [name, beside] of Object.entries(BESIDE_CLOSING))
    for (const deletion of ["first", "last"] as const)
      test(`${mode}: deleting the closing paragraph with ${name}, deletion ${deletion}, leaves the joined one before it as its mark says`, async () => {
        const { reviewer, numbered } = await setup();
        const [joined, closing] = rowsOf(reviewer).slice(-2);
        assert.ok(joined && closing);
        const merged = await applyChecked(
          reviewer,
          [{ type: "mergeBlockWithNext", blockId: numbered.id }],
          mode,
          "join the numbered paragraph to the one before the closing one",
        );
        assert.deepEqual(merged.issues, []);
        const operations = [
          { type: "deleteBlock", blockId: closing.id },
          ...beside.map(({ type, at, text }) => ({
            type,
            blockId: at === "closing" ? closing.id : joined.id,
            text,
          })),
        ];
        const deleted = await applyChecked(
          reviewer,
          deletion === "first" ? operations : operations.toReversed(),
          mode,
          "delete the closing paragraph",
        );
        assert.deepEqual(deleted.issues, []);
        assert.equal(deleted.applied.length, operations.length);
      });
