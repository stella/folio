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
  LISTED_ORDER_FAMILIES,
} from "../../../../test/consumer-scenarios/support/listed-order-families";
import { propertyTestTimeout } from "../../../../test/property-testing";
import {
  createPendingPairDocument,
  holdsPair,
  operationBefore,
  PAIR_FIRST_EDITS,
  PAIR_SECOND_EDITS,
  pairAsBatch,
  pairDifference,
  type PairEdit,
  pairInTurn,
  PENDING_DOCUMENTS,
  type PendingDocument,
  refusesSecondAsStale,
  sameButOrder,
} from "../__tests__/listedOrderPairs";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";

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

const isStaleAlone = async (
  bytes: ArrayBuffer,
  mode: (typeof MODES)[number],
  edit: PairEdit,
) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
    author: "Reviewer",
  });
  const { skipped } = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [operationBefore(edit)],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  return skipped.at(0)?.reason === "staleRange";
};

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
          if (
            LISTED_ORDER_FAMILIES.some(
              (family) =>
                family.difference === difference &&
                holdsPair(
                  family,
                  ["body", mode, edits],
                  rows.map(({ id }) => id),
                ),
            )
          )
            continue;
          // A split at an offset the document no longer holds is refused
          // whatever comes before it: when the first edit removed its block,
          // listed order cannot name it, and a batch that refuses it as stale
          // and does what the first edit does alone differs in name only.
          if (
            difference === "keepsUnmapped" &&
            (await isStaleAlone(bytes, mode, second)) &&
            (await refusesSecondAsStale(run))
          )
            continue;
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

/** What the sweep of every document counted, by document, mode and outcome. */
const PINNED: Readonly<Record<string, number>> = {
  "deletedA tracked-changes order": 6,
  "deletedA tracked-changes content": 1,
  "deletedA tracked-changes applies": 4,
  "deletedA tracked-changes reason": 2,
  "deletedA suggested reason": 2,
  "deletedA direct order": 8,
  "deletedA direct applies": 2,
  "deletedB tracked-changes order": 13,
  "deletedB tracked-changes content": 10,
  "deletedB tracked-changes refuses": 5,
  "deletedB tracked-changes applies": 10,
  "deletedB tracked-changes reason": 2,
  "deletedB suggested order": 2,
  "deletedB suggested content": 7,
  "deletedB suggested refuses": 4,
  "deletedB suggested applies": 5,
  "deletedB suggested reason": 2,
  "deletedB direct order": 13,
  "deletedB direct content": 6,
  "deletedB direct refuses": 2,
  "deletedB direct applies": 2,
  "deletedB direct reason": 1,
  "deletedC tracked-changes order": 1,
  "deletedC tracked-changes content": 7,
  "deletedC tracked-changes refuses": 10,
  "deletedC tracked-changes applies": 4,
  "deletedC tracked-changes reason": 8,
  "deletedC suggested order": 1,
  "deletedC suggested content": 1,
  "deletedC suggested refuses": 8,
  "deletedC suggested applies": 5,
  "deletedC suggested reason": 8,
  "deletedC direct order": 6,
  "deletedC direct content": 8,
  "deletedC direct refuses": 8,
  "deletedC direct reason": 1,
  "joinedA tracked-changes order": 14,
  "joinedA tracked-changes content": 8,
  "joinedA tracked-changes applies": 4,
  "joinedA tracked-changes reason": 8,
  "joinedA suggested content": 4,
  "joinedA suggested applies": 1,
  "joinedA suggested reason": 5,
  "joinedA direct order": 15,
  "joinedA direct content": 6,
  "joinedA direct refuses": 1,
  "joinedA direct applies": 2,
  "joinedA direct reason": 2,
  "joinedB tracked-changes order": 8,
  "joinedB tracked-changes content": 3,
  "joinedB tracked-changes refuses": 13,
  "joinedB tracked-changes applies": 5,
  "joinedB tracked-changes reason": 8,
  "joinedB suggested order": 2,
  "joinedB suggested content": 1,
  "joinedB suggested refuses": 6,
  "joinedB suggested applies": 4,
  "joinedB suggested reason": 4,
  "joinedB direct order": 10,
  "joinedB direct content": 10,
  "joinedB direct refuses": 3,
  "joinedB direct applies": 2,
  "joinedB direct reason": 2,
  "splitB tracked-changes content": 1,
  "splitB tracked-changes refuses": 2,
  "splitB tracked-changes applies": 2,
  "splitB tracked-changes keepsUnmapped": 22,
  "splitB suggested order": 1,
  "blankA tracked-changes order": 2,
  "blankA tracked-changes content": 5,
  "blankA tracked-changes applies": 1,
  "blankA tracked-changes reason": 2,
  "blankA suggested content": 4,
  "blankA suggested applies": 1,
  "blankA suggested reason": 2,
  "blankA direct content": 2,
  "blankB tracked-changes order": 2,
  "blankB tracked-changes content": 16,
  "blankB tracked-changes refuses": 2,
  "blankB tracked-changes applies": 2,
  "blankB tracked-changes reason": 4,
  "blankB suggested order": 1,
  "blankB suggested content": 10,
  "blankB suggested refuses": 3,
  "blankB suggested applies": 2,
  "blankB suggested reason": 3,
  "blankB direct content": 2,
  "blankB direct refuses": 1,
  "blankB direct reason": 1,
  "blankC tracked-changes content": 1,
  "blankC tracked-changes refuses": 4,
  "blankC tracked-changes reason": 3,
  "blankC suggested content": 1,
  "blankC suggested refuses": 5,
  "blankC suggested reason": 2,
  "blankC direct content": 1,
  "blankC direct refuses": 2,
  "blankDeletedB tracked-changes order": 8,
  "blankDeletedB tracked-changes content": 25,
  "blankDeletedB tracked-changes refuses": 4,
  "blankDeletedB tracked-changes applies": 9,
  "blankDeletedB tracked-changes reason": 1,
  "blankDeletedB suggested order": 2,
  "blankDeletedB suggested content": 13,
  "blankDeletedB suggested refuses": 4,
  "blankDeletedB suggested applies": 5,
  "blankDeletedB direct order": 11,
  "blankDeletedB direct content": 15,
  "blankDeletedB direct refuses": 5,
  "blankDeletedB direct applies": 2,
  "blankDeletedB direct reason": 2,
};

test(`pairs beside a blank or pending paragraph differ only as counted (${BESIDE_PENDING_FAMILY})`, async () => {
  const documents =
    process.env["LISTED_ORDER_SWEEP"] === SWEEP_ALL
      ? Object.keys(PENDING_DOCUMENTS).filter(isPendingDocument)
      : PR_DOCUMENTS;
  const counts = await sweep(documents);
  console.log(`LISTED_ORDER_SWEEP ${JSON.stringify(counts)}`);
  const pinned = Object.fromEntries(
    Object.entries(PINNED).filter(([key]) =>
      documents.some((name) => key.startsWith(`${name} `)),
    ),
  );
  expect(counts).toEqual(pinned);
});

// The family's own pair: it holds once the batch keeps the order listed, and
// then the family, `editsBesidePending` and the counts above go.
test.failing(
  "a batch beside a paragraph pending deletion keeps the order listed",
  async () => {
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
  },
);
