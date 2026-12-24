/**
 * A batch equals its edits one at a time, in the order listed: the same
 * document, live, accepted and rejected, and the same answers.
 */

import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  createPairDocument,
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

/** One pair of every kind of dependency between two edits. */
const PINNED_PAIRS = [
  ["body", "direct", "commentA", "commentA"],
  ["body", "tracked-changes", "commentA", "commentA"],
  ["body", "direct", "mergeA", "deleteB"],
  ["body", "tracked-changes", "mergeA", "deleteB"],
  ["body", "direct", "mergeSpacedA", "formatRangeA"],
  ["body", "tracked-changes", "mergeSpacedA", "replaceA"],
  ["body", "tracked-changes", "replaceA", "mergeSpacedA"],
  ["body", "direct", "deleteA", "deleteA"],
  ["body", "direct", "deleteA", "splitA"],
  ["body", "tracked-changes", "deleteA", "splitA"],
  ["body", "direct", "splitA", "insertAfterA"],
  ["body", "direct", "splitA", "tableAfterA"],
  ["body", "tracked-changes", "splitA", "insertAfterA"],
  ["body", "tracked-changes", "splitA", "tableAfterA"],
  ["footnote", "direct", "deleteA", "insertBeforeB"],
  ["body", "direct", "deleteC", "insertBeforeC"],
  ["body", "direct", "deleteC", "tableAfterC"],
  ["cell", "direct", "tableBeforeB", "deleteB"],
  ["body", "tracked-changes", "deleteA", "insertBeforeB"],
  ["cell", "tracked-changes", "deleteB", "tableBeforeB"],
  ["body", "direct", "propertiesA", "insertBeforeA"],
  ["body", "tracked-changes", "propertiesA", "insertBeforeA"],
  ["body", "direct", "insertBeforeB", "insertAfterA"],
  ["body", "direct", "insertBeforeB", "tableAfterA"],
  ["body", "tracked-changes", "insertBeforeB", "insertAfterA"],
  ["body", "tracked-changes", "insertBeforeB", "tableAfterA"],
  ["body", "direct", "mergeAlignedA", "propertiesB"],
  ["body", "tracked-changes", "mergeA", "mergeB"],
  ["body", "suggested", "mergeA", "propertiesB"],
  ["body", "direct", "replaceA", "findA"],
  ["body", "direct", "tableAfterA", "mergeA"],
  ["body", "tracked-changes", "deleteA", "deleteA"],
  ["body", "suggested", "deleteA", "commentA"],
  ["body", "tracked-changes", "tableAfterA", "mergeA"],
  ["body", "direct", "mergeA", "splitA"],
  ["body", "direct", "mergeA", "tableBeforeB"],
  ["body", "tracked-changes", "deleteA", "mergeSpacedA"],
  ["body", "tracked-changes", "deleteA", "commentA"],
  ["body", "tracked-changes", "mergeA", "tableAfterA"],
  ["body", "direct", "mergeA", "findRepeatedB"],
  ["body", "tracked-changes", "deleteA", "propertiesA"],
  ["body", "tracked-changes", "mergeB", "tableAfterC"],
  ["body", "tracked-changes", "mergeA", "propertiesB"],
] as const satisfies readonly (readonly [
  PairContainer,
  FolioDocumentOperationMode,
  string,
  string,
])[];

const editNamed = (edits: readonly PairEdit[], name: string): PairEdit => {
  const edit = edits.find((candidate) => candidate.name === name);
  if (edit === undefined) throw new TypeError(`No edit is named ${name}`);
  return edit;
};

test("a batch of two edits equals the edits one at a time, in the order listed", async () => {
  const documents = new Map<PairContainer, Promise<ArrayBuffer>>(
    PAIR_CONTAINERS.map((container) => [
      container,
      createPairDocument(container),
    ]),
  );
  await assertProperty(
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
      examples: PINNED_PAIRS.map(([container, mode, first, second]): Pair => [
        container,
        mode,
        [
          editNamed(PAIR_FIRST_EDITS, first),
          editNamed(PAIR_SECOND_EDITS, second),
        ],
      ]),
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

test("an insertion after a paragraph split before it stands between the halves", async () => {
  expect(await textsAfter(["split", "insert 1"], false)).toEqual([
    "Alpha",
    "insert 1",
    "one",
  ]);
});
