/**
 * An `atomic` batch in which every operation applies gives what the same
 * batch gives without `atomic`, moves included: a pair of halves that cannot
 * run as one move runs as plain operations in both.
 */

import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import { checkCoverageSample } from "../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
} from "../document-operations";
import { createDocx } from "../docx/rezip";

setDefaultTimeout(propertyTestTimeout(120_000));

const BLOCK_IDS = ["10000001", "10000002", "10000003", "10000004"] as const;
const MODES = [
  "tracked-changes",
  "direct",
  "suggested",
] as const satisfies readonly FolioDocumentOperationMode[];

const createParagraphs = (): Promise<ArrayBuffer> =>
  createDocx({
    package: {
      document: {
        content: BLOCK_IDS.map((paraId, index) => ({
          type: "paragraph",
          paraId,
          content: [
            {
              type: "run",
              content: [{ type: "text", text: `Clause ${String(index)}.` }],
            },
          ],
        })),
      },
    },
  });

type Move = {
  source: string;
  anchor: string;
  side: "insertBeforeBlock" | "insertAfterBlock";
  sourceFirst: boolean;
};

const PLAIN_KINDS = [
  "comment",
  "merge",
  "delete",
  "replace",
  "properties",
  "insert",
] as const;
type Plain = { kind: (typeof PLAIN_KINDS)[number]; blockId: string };

const plainOperation = (
  { kind, blockId }: Plain,
  id: string,
): FolioDocumentOperation => {
  switch (kind) {
    case "comment":
      return { id, type: "commentOnBlock", blockId, comment: { text: "?" } };
    case "merge":
      return { id, type: "mergeBlockWithNext", blockId };
    case "delete":
      return { id, type: "deleteBlock", blockId };
    case "replace":
      return { id, type: "replaceBlock", blockId, text: "Rewritten." };
    case "properties":
      return {
        id,
        type: "setBlockParagraphProperties",
        blockId,
        properties: { alignment: "center" },
      };
    case "insert":
      return { id, type: "insertAfterBlock", blockId, text: "Added." };
    default: {
      const unreachable: never = kind;
      return unreachable;
    }
  }
};

type Listed = { move: Move; between: Plain[]; after: Plain[] };

const operationsOf = ({
  move,
  between,
  after,
}: Listed): FolioDocumentOperation[] => {
  const moveId = "move";
  const taken: FolioDocumentOperation = {
    id: "from",
    type: "deleteBlock",
    blockId: move.source,
    moveId,
  };
  const put: FolioDocumentOperation = {
    id: "to",
    type: move.side,
    blockId: move.anchor,
    text: `Clause ${String(BLOCK_IDS.findIndex((id) => id === move.source))}.`,
    moveId,
  };
  const plain = (listed: readonly Plain[], place: string) =>
    listed.map((edit, index) =>
      plainOperation(edit, `${place}-${String(index)}`),
    );
  return [
    move.sourceFirst ? taken : put,
    ...plain(between, "between"),
    move.sourceFirst ? put : taken,
    ...plain(after, "after"),
  ];
};

const apply = async (
  bytes: ArrayBuffer,
  mode: FolioDocumentOperationMode,
  operations: readonly FolioDocumentOperation[],
  atomic: boolean,
) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
    session: "canonical",
  });
  const read = () =>
    JSON.stringify(
      reviewer.toDocument().package.document.content,
      (key, value: unknown) =>
        key === "paraId" || key === "textId" || key === "suggestionId"
          ? undefined
          : value,
    );
  const opened = read();
  const { applied, skipped, normalizations } = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      atomic,
      operations: [...operations],
    },
    {
      snapshot: reviewer.snapshot(),
      undefinedReferences: "refuse",
      revisionStamp: { date: "2026-01-02T03:04:00.000Z", idSeed: 1000 },
    },
  );
  return {
    applied: applied.map(({ id, revisionIds }) => ({ id, revisionIds })),
    skipped,
    normalizations,
    document: read(),
    changed: read() !== opened,
  };
};

const plainArbitrary = fc.record({
  kind: fc.constantFrom(...PLAIN_KINDS),
  blockId: fc.constantFrom(...BLOCK_IDS),
});
const listedArbitrary: fc.Arbitrary<Listed> = fc.record({
  move: fc.record({
    source: fc.constantFrom(...BLOCK_IDS),
    anchor: fc.constantFrom(...BLOCK_IDS),
    side: fc.constantFrom("insertBeforeBlock", "insertAfterBlock"),
    sourceFirst: fc.boolean(),
  }),
  between: fc.array(plainArbitrary, { maxLength: 2 }),
  after: fc.array(plainArbitrary, { maxLength: 1 }),
});

/** A comment, and a merge, on the moved paragraph between the halves. */
const APART = (["comment", "merge", "delete"] as const).flatMap((kind) =>
  [true, false].map((sourceFirst): Listed => ({
    move: {
      source: BLOCK_IDS[0],
      anchor: BLOCK_IDS[1],
      side: "insertBeforeBlock",
      sourceFirst,
    },
    between: [{ kind, blockId: BLOCK_IDS[0] }],
    after: [],
  })),
);

type Tally = { moved: number; apart: number; refused: number };

const createAtomicProperty = (bytes: ArrayBuffer, tally: Tally) =>
  fc.asyncProperty(
    listedArbitrary,
    fc.constantFrom(...MODES),
    async (listed, mode) => {
      const operations = operationsOf(listed);
      const plain = await apply(bytes, mode, operations, false);
      const atomic = await apply(bytes, mode, operations, true);
      if (plain.skipped.length === 0) {
        expect(atomic).toEqual(plain);
        if (plain.normalizations?.some(({ code }) => code === "unpairedMove"))
          tally.apart += 1;
        else tally.moved += 1;
        return;
      }
      tally.refused += 1;
      expect(atomic.applied).toEqual([]);
      expect(atomic.changed).toBe(false);
      expect(atomic.skipped.map(({ id }) => id).toSorted()).toEqual(
        operations.map(({ id }) => id).toSorted(),
      );
    },
  );

test("an atomic batch with a move that skips nothing equals the batch without atomic", async () => {
  const bytes = await createParagraphs();
  const tally = { moved: 0, apart: 0, refused: 0 };
  await assertProperty(createAtomicProperty(bytes, tally), {
    id: "atomic-batch-with-moves",
    numRuns: 100,
    examples: APART.flatMap((listed) =>
      MODES.map((mode): [Listed, FolioDocumentOperationMode] => [listed, mode]),
    ),
  });
});

test("the atomic batches reach moves, pairs run apart and refusals", async () => {
  const bytes = await createParagraphs();
  const tally = { moved: 0, apart: 0, refused: 0 };
  await checkCoverageSample(createAtomicProperty(bytes, tally), 120);
  expect(tally.moved).toBeGreaterThan(5);
  expect(tally.apart).toBeGreaterThan(3);
  expect(tally.refused).toBeGreaterThan(5);
});
