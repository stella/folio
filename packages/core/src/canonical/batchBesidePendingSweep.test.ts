/**
 * Every pair of block edits on bodies whose paragraphs were blank or had a
 * mark pending before the batch, counted by how the batch differs from its
 * edits one at a time in the order listed. The counts are pinned: one that
 * goes up or down is a difference no family has accounted for.
 *
 * Only a batch that leaves the same answers and the same blocks, comments and
 * pending changes in another order, beside such a paragraph, is the known
 * family; every other way to differ is a fault the fold removes.
 */

import { expect, setDefaultTimeout, test } from "bun:test";

import {
  BESIDE_PENDING_FAMILY,
  editsBesidePending,
} from "../../../../test/consumer-scenarios/support/listed-order-families";
import { propertyTestTimeout } from "../../../../test/property-testing";
import {
  createPendingPairDocument,
  operationBefore,
  PAIR_FIRST_EDITS,
  PAIR_SECOND_EDITS,
  pairAsBatch,
  pairDifference,
  pairInTurn,
  PENDING_DOCUMENTS,
  type PendingDocument,
  sameButOrder,
} from "../__tests__/listedOrderPairs";

setDefaultTimeout(propertyTestTimeout(3_600_000));

const MODES = ["tracked-changes", "suggested", "direct"] as const;
/** The edits that reshape blocks; text edits address words a pending change may hold. */
const KINDS: ReadonlySet<string> = new Set([
  "delete",
  "merge",
  "properties",
  "insertBefore",
  "insertAfter",
  "tableBefore",
  "tableAfter",
  "replace",
  "empty",
  "find",
  "comment",
  "split",
]);
/**
 * PR CI sweeps these two: together they hold the family and every way to
 * differ. The extended property proofs sweep all of them (`LISTED_ORDER_SWEEP=all`).
 */
const PR_DOCUMENTS = [
  "deletedB",
  "splitB",
] as const satisfies readonly PendingDocument[];
const SWEEP_ALL = "all";

/** How a batch of two edits differs from them one at a time in the order listed. */
type Outcome =
  | "order"
  | "orderNoFamily"
  | "content"
  | "keepsUnmapped"
  | "refuses"
  | "applies"
  | "reason";

const sweep = async (documents: readonly PendingDocument[]) => {
  const counts: Record<string, number> = {};
  for (const name of documents) {
    const { bytes, rows, unsettled } = await createPendingPairDocument(name);
    for (const mode of MODES)
      for (const first of PAIR_FIRST_EDITS)
        for (const second of PAIR_SECOND_EDITS) {
          if (!KINDS.has(first.kind) || !KINDS.has(second.kind)) continue;
          const edits = [first, second] as const;
          const run = { bytes, container: "body", mode, edits } as const;
          const difference = await pairDifference(run);
          if (difference === null) continue;
          const documentOutcome = async (): Promise<Outcome> => {
            const turn = await pairInTurn(run);
            if (
              "unmapped" in turn ||
              !sameButOrder(await pairAsBatch(run), turn)
            )
              return "content";
            return editsBesidePending({
              operations: edits.map(operationBefore),
              rows,
              unsettled,
              struckTables: new Set(),
            })
              ? "order"
              : "orderNoFamily";
          };
          const outcome: Outcome =
            difference === "document" ? await documentOutcome() : difference;
          const key = `${name} ${mode} ${outcome}`;
          counts[key] = (counts[key] ?? 0) + 1;
        }
  }
  return counts;
};

const isPendingDocument = (name: string): name is PendingDocument =>
  Object.hasOwn(PENDING_DOCUMENTS, name);

test(`pairs beside a blank or pending paragraph match single-call replay (${BESIDE_PENDING_FAMILY})`, async () => {
  const documents =
    process.env["LISTED_ORDER_SWEEP"] === SWEEP_ALL
      ? Object.keys(PENDING_DOCUMENTS).filter(isPendingDocument)
      : PR_DOCUMENTS;
  const counts = await sweep(documents);
  console.log(`LISTED_ORDER_SWEEP ${JSON.stringify(counts)}`);
  expect(counts).toEqual({});
});

// The family's own pair now holds under listed-order execution.
test("a batch beside a paragraph pending deletion keeps the order listed", async () => {
  const { bytes } = await createPendingPairDocument("deletedB");
  const edits = [
    PAIR_FIRST_EDITS.find(({ name }) => name === "insertBeforeB"),
    PAIR_SECOND_EDITS.find(({ name }) => name === "tableBeforeC"),
  ] as const;
  const [first, second] = edits;
  if (first === undefined || second === undefined)
    throw new TypeError("No such edit");
  expect(
    await pairDifference({
      bytes,
      container: "body",
      mode: "tracked-changes",
      edits: [first, second],
    }),
  ).toBeNull();
});
