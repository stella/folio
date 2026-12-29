import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { paragraphsDocx, textRun } from "../__tests__/operationBatchDocuments";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { FolioDocxReviewer } from "./headless";

const words = fc
  .array(fc.constantFrom("A", "B", "C", "🚀"), { minLength: 1, maxLength: 8 })
  .map((letters) => letters.join(""));

type Scenario = {
  prefix: string;
  tail: string;
  last: string;
  reverse: boolean;
  mode: "direct" | "suggested";
  carried: boolean;
  added: "none" | "prefix" | "last";
};

const check = async ({
  prefix,
  tail,
  last,
  reverse,
  mode,
  carried,
  added,
}: Scenario) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await paragraphsDocx([[textRun(prefix + tail)], [textRun(last)]]),
    { session: "canonical" },
  );
  const apply = (
    operations: FolioDocumentOperation[],
    kind: Scenario["mode"] = "direct",
  ) =>
    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: kind,
        operations,
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
  const blockId = "10000000";
  const lastId = "10000001";
  if (carried)
    expect(
      apply([
        {
          type: "commentOnBlock",
          id: "original",
          blockId,
          comment: { text: "Original" },
        },
      ]).skipped,
    ).toEqual([]);
  expect(
    apply([{ type: "splitBlock", id: "split", blockId, offset: prefix.length }])
      .skipped,
  ).toEqual([]);
  const operations = reviewer
    .snapshot()
    .blocks.slice(1)
    .map(({ id }): FolioDocumentOperation => ({
      type: "deleteBlock",
      id,
      blockId: id,
    }));
  expect(operations).toHaveLength(2);
  if (reverse) operations.reverse();
  if (added !== "none")
    operations.unshift({
      type: "commentOnBlock",
      id: "new",
      blockId: added === "last" ? lastId : blockId,
      comment: { text: "New" },
    });
  // A new comment on the final paragraph claims it before its deletion.
  const keepsLast = added === "last";
  expect(
    apply(operations, mode).skipped.map(({ id, reason }) => ({ id, reason })),
  ).toEqual(keepsLast ? [{ id: lastId, reason: "removedContent" }] : []);
  for (const id of new Set(
    reviewer.exportPendingSuggestions().map(({ suggestionId }) => suggestionId),
  ))
    expect(reviewer.acceptSuggestion(id)).toBe(true);
  expect(reviewer.acceptAll().skipped).toEqual([]);
  const saved = await FolioDocxReviewer.fromBuffer(await reviewer.toBuffer(), {
    session: "canonical",
  });
  expect(saved.getContent().map(({ text }) => text)).toEqual(
    keepsLast ? [prefix, last] : [prefix],
  );
  expect(
    saved.getComments().map(({ text, anchoredText }) => [text, anchoredText]),
  ).toEqual([
    ...(carried ? [["Original", prefix]] : []),
    ...(added === "none" ? [] : [["New", keepsLast ? last : prefix]]),
  ]);
};

test(
  "deleting a split comment's tail and the final paragraph keeps only the commented prefix",
  async () => {
    await assertProperty(
      fc.property(
        words,
        words,
        words,
        fc.boolean(),
        async (prefix, tail, last, reverse) =>
          check({
            prefix,
            tail,
            last,
            reverse,
            mode: "direct",
            carried: true,
            added: "none",
          }),
      ),
      {
        id: "deleting a split comment's tail and the final paragraph keeps only the commented prefix",
        numRuns: 32,
        // #4596, seed 966588524, minimized by value (digest ea1318b9).
        examples: [["A", "B", "C", false]],
      },
    );
  },
  propertyTestTimeout(30_000),
);

for (const mode of ["direct", "suggested"] as const)
  for (const carried of [true, false])
    for (const added of ["none", "prefix", "last"] as const)
      for (const reverse of [true, false])
        test(`${mode}, carried comment ${String(carried)}, new comment on ${added}, final deletion ${reverse ? "first" : "last"}`, async () => {
          await check({
            prefix: "A",
            tail: "B",
            last: "CD",
            reverse,
            mode,
            carried,
            added,
          });
        });
