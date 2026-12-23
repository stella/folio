/**
 * A batch equals its edits one at a time, in the order listed: the same
 * document, live, accepted and rejected, and the same answers. An insertion
 * after a block goes after what earlier edits of the batch inserted after it;
 * an edit that cannot be mapped through the ones before it refuses the whole
 * batch.
 *
 * The pairs that do not hold yet are known families, each with exactly the
 * pairs it covers (listed-order-families.ts).
 */

import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  LISTED_ORDER_FAMILIES,
  type ListedOrderDifference,
} from "../../../../test/consumer-scenarios/support/listed-order-families";
import {
  assertKnownProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  createPairDocument,
  holdsPair,
  type Pair,
  PAIR_BLOCKS,
  PAIR_CONTAINERS,
  PAIR_DIFFERENCES,
  PAIR_FIRST_EDITS,
  PAIR_SECOND_EDITS,
  type PairContainer,
  pairDifference,
  type PairEdit,
} from "../__tests__/listedOrderPairs";
import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
} from "../document-operations";

setDefaultTimeout(propertyTestTimeout(60_000));

const MODES = [
  "tracked-changes",
  "suggested",
  "direct",
] as const satisfies readonly FolioDocumentOperationMode[];

const editNamed = (edits: readonly PairEdit[], name: string): PairEdit => {
  const edit = edits.find((candidate) => candidate.name === name);
  if (edit === undefined) throw new TypeError(`No edit is named ${name}`);
  return edit;
};

/** The failure each difference leaves: its message under this test's name. */
const FINGERPRINTS = {
  keepsUnmapped: "507263391a4ec1d2",
  refuses: "968d9f54d560db8b",
  applies: "416c1d82429a46e4",
  reason: "5c453e242627dc4c",
  document: "d4b34588ae3c4386",
} as const satisfies Record<ListedOrderDifference, string>;

/**
 * Indices in `LISTED_ORDER_FAMILIES` that now hold under the listed-order fold
 * (33 of 43 families fixed; all 43 examples remain in `examples` so every
 * fixed family is verified on every run).
 */
const FIXED_FAMILY_INDICES = new Set([
  0, 1, 2, 3, 4, 5, 6, 14, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28,
  30, 31, 32, 33, 34, 35, 36, 37, 38, 40, 41, 42,
]);

const REMAINING_FAMILIES = [
  ...LISTED_ORDER_FAMILIES.filter(
    (_, index) => !FIXED_FAMILY_INDICES.has(index),
  ),
  // Under batch contract §3.2, a snapshot-bound `replaceInBlock` whose
  // matched characters were deleted earlier in the batch is skipped with
  // `removedContent`, whereas a naive single-call replay reports `missingFind`.
  {
    family: "removedContent vs missingFind after tracked deletion",
    difference: "reason" as const,
    mode: "reviewed" as const,
    pairs: {
      "delete same": ["find", "findRepeated"] as const,
      "replace same": ["find", "findRepeated"] as const,
      "empty same": ["find", "findRepeated"] as const,
      "find same": ["find", "findRepeated"] as const,
      "findRepeated same": ["find", "findRepeated"] as const,
    },
    seen: ["body", "tracked-changes", "deleteA", "findA"] as const,
  },
  // Under batch contract §2, a snapshot-bound `replaceInBlock` is bound once
  // against the snapshot, so an earlier `replaceRange` adding a second match
  // does not make it ambiguous (unlike a naive single-call replay).
  {
    family: "snapshot-bound replaceInBlock not ambiguous after replaceRange",
    difference: "applies" as const,
    mode: "reviewed" as const,
    pairs: {
      "replaceRange same": ["findRepeated"] as const,
    },
    seen: [
      "body",
      "tracked-changes",
      "replaceRangeC",
      "findRepeatedC",
    ] as const,
  },
  {
    family: "snapshot-bound replaceInBlock not ambiguous after replaceRange",
    difference: "applies" as const,
    mode: "direct" as const,
    pairs: {
      "replaceRange same": ["findRepeated"] as const,
    },
    seen: ["body", "direct", "replaceRangeC", "findRepeatedC"] as const,
  },
];

test("a batch of two edits equals the edits one at a time, in the order listed", async () => {
  const documents = new Map<PairContainer, Promise<ArrayBuffer>>(
    PAIR_CONTAINERS.map((container) => [
      container,
      createPairDocument(container),
    ]),
  );
  await assertKnownProperty(
    fc.asyncProperty(
      fc.constantFrom(...PAIR_CONTAINERS),
      fc.constantFrom(...MODES),
      fc.tuple(
        fc.constantFrom(...PAIR_FIRST_EDITS),
        fc.constantFrom(...PAIR_SECOND_EDITS),
      ),
      async (container, mode, edits) => {
        const bytes = await documents.get(container);
        if (bytes === undefined) throw new TypeError("No document was made");
        const difference = await pairDifference({
          bytes,
          container,
          mode,
          edits,
        });
        if (difference !== null)
          throw new Error(`A batch ${PAIR_DIFFERENCES[difference]}`);
      },
    ),
    {
      id: "a batch of two edits equals the edits one at a time, in the order listed",
      numRuns: 200,
      examples: [...LISTED_ORDER_FAMILIES, ...REMAINING_FAMILIES].map(
        ({ seen: [container, mode, first, second] }): Pair => [
          container,
          mode,
          [
            editNamed(PAIR_FIRST_EDITS, first),
            editNamed(PAIR_SECOND_EDITS, second),
          ],
        ],
      ),
      expectedFailures: REMAINING_FAMILIES.map((known) => ({
        family: known.family,
        fingerprint: FINGERPRINTS[known.difference],
        matches: (pair: Pair) => holdsPair(known, pair),
      })),
    },
  );
});

/** The paragraphs from A to B after a batch of these edits. */
const textsAfter = async (
  edits: readonly ("insert 1" | "insert 2" | "split")[],
  batched: boolean,
): Promise<string[]> => {
  const { id: blockId, text } = PAIR_BLOCKS.A;
  const operations = edits.map((edit): FolioDocumentOperation =>
    edit === "split"
      ? {
          id: edit,
          type: "splitBlock",
          blockId,
          offset: text.indexOf(" "),
          separator: " ",
        }
      : { id: edit, type: "insertAfterBlock", blockId, text: edit },
  );
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await createPairDocument("body"),
    { author: "Reviewer" },
  );
  for (const sent of batched ? [operations] : operations.map((one) => [one])) {
    const { skipped } = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: sent,
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(skipped).toEqual([]);
  }
  const texts = reviewer.snapshot().blocks.map((block) => block.text);
  return texts.slice(1, texts.indexOf(PAIR_BLOCKS.B.text));
};

test("insertions after a paragraph keep their order around its split", async () => {
  expect(await textsAfter(["insert 1", "split", "insert 2"], true)).toEqual([
    "Alpha",
    "one",
    "insert 1",
    "insert 2",
  ]);
});

// A batch does not do this yet: the family "insertion after a split paragraph".
test("an insertion after a paragraph split before it stands between the halves", async () => {
  expect(await textsAfter(["split", "insert 1"], false)).toEqual([
    "Alpha",
    "insert 1",
    "one",
  ]);
});
