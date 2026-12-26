/**
 * Content a batch adds is as safe from its later operations as content the
 * document held before: where a single call is refused because accepting all
 * would lose it, the batch refuses the same operation and leaves the same
 * document. Where single calls remove it on purpose, so does the batch.
 */

import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import { replayInListedOrder } from "../../../../test/consumer-scenarios/support/contract-replay";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  createPairDocument,
  createPendingPairDocument,
  PAIR_BLOCKS,
  type PairBlock,
  PENDING_DOCUMENTS,
  type PendingDocument,
  savedParts,
} from "../__tests__/listedOrderPairs";
import { FolioDocxReviewer } from "../ai-edits/headless";
import type { ProtectionKind } from "../ai-edits/tracked-batch-fidelity";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { schema } from "../prosemirror/schema";
import type { Paragraph } from "../types/document";

setDefaultTimeout(propertyTestTimeout(120_000));

const MODES = ["tracked-changes", "direct"] as const;
type Mode = (typeof MODES)[number];
const CONTAINERS = ["body", "cell"] as const;
type Container = (typeof CONTAINERS)[number];
const AT = ["A", "B", "C"] as const satisfies readonly PairBlock[];
const UNTOUCHED = "untouched";
type Start = PendingDocument | typeof UNTOUCHED;
const isPendingDocument = (name: string): name is PendingDocument =>
  Object.hasOwn(PENDING_DOCUMENTS, name);
const STARTS: readonly Start[] = [
  UNTOUCHED,
  ...Object.keys(PENDING_DOCUMENTS).filter(isPendingDocument),
];

const ROW_ADDER = "add-row";
const cellHolding = (content: Parameters<typeof schema.node>[2]) =>
  schema.node("tableRow", null, [
    schema.node("tableCell", null, [schema.node("paragraph", null, content)]),
  ]);
const FIELD_ROW = cellHolding([
  schema.text("Page "),
  schema.node("field", {
    fieldType: "PAGE",
    instruction: " PAGE ",
    displayText: "1",
    fieldKind: "simple",
    fldLock: false,
    dirty: false,
  }),
]);
const TEMPLATES = {
  "add-table": schema.node("table", null, [FIELD_ROW]),
  [ROW_ADDER]: FIELD_ROW,
};
const TABLE_TEMPLATES = new Map(Object.entries(TEMPLATES));

type Adder = (at: PairBlock) => FolioDocumentOperation;
/**
 * The operations that add each kind the check protects. No operation adds a
 * note or a drawing: a table carries neither from the package it came from.
 */
const ADDERS = {
  note: [],
  drawing: [],
  field: [
    (at) => ({
      id: "add-table",
      type: "insertTable",
      blockId: PAIR_BLOCKS[at].id,
      rows: [["Page"]],
    }),
    (at) => ({
      id: "add-table",
      type: "insertTable",
      blockId: PAIR_BLOCKS[at].id,
      position: "before",
      rows: [["Page"]],
    }),
    (at) => ({
      id: ROW_ADDER,
      type: "insertTableRow",
      blockId: PAIR_BLOCKS[at].id,
      cellTexts: ["Page"],
    }),
  ],
  comment: [
    (at) => ({
      id: "add-comment",
      type: "commentOnBlock",
      blockId: PAIR_BLOCKS[at].id,
      comment: { text: "Added" },
    }),
    (at) => ({
      id: "add-commented",
      type: "insertAfterBlock",
      blockId: PAIR_BLOCKS[at].id,
      text: "New words",
      comment: { text: "Added" },
    }),
    (at) => ({
      id: "add-replacing",
      type: "replaceBlock",
      blockId: PAIR_BLOCKS[at].id,
      text: `${PAIR_BLOCKS[at].text} more`,
      comment: { text: "Added" },
    }),
  ],
} as const satisfies Record<ProtectionKind, readonly Adder[]>;

const REMOVERS = [
  (blockId, id) => ({ id, type: "deleteBlock", blockId }),
  (blockId, id) => ({ id, type: "mergeBlockWithNext", blockId }),
  (blockId, id) => ({ id, type: "replaceBlock", blockId, text: "" }),
  (blockId, id) => ({ id, type: "deleteTableRow", blockId }),
  (blockId, id) => ({ id, type: "deleteTableColumn", blockId }),
  (blockId, id) => ({ id, type: "deleteTable", blockId }),
] as const satisfies readonly ((
  blockId: string,
  id: string,
) => FolioDocumentOperation)[];

const documents = new Map<string, Promise<ArrayBuffer>>();
const documentOf = async (start: Start, container: Container) => {
  const key = `${start} ${container}`;
  const known = documents.get(key);
  if (known !== undefined) return known;
  const made =
    start === UNTOUCHED
      ? createPairDocument(container)
      : createPendingPairDocument(start, container).then(({ bytes }) => bytes);
  documents.set(key, made);
  return made;
};

/** The pending edits of the starting documents are `Author`'s. */
const AUTHORS = ["Reviewer", "Author"] as const;
type Author = (typeof AUTHORS)[number];

const open = (bytes: ArrayBuffer, author: Author = "Reviewer") =>
  FolioDocxReviewer.fromBuffer(bytes.slice(0), {
    author,
    session: "canonical",
  });

type Case = {
  start: Start;
  author: Author;
  container: Container;
  mode: Mode;
  operations: FolioDocumentOperation[];
};

const stampAt = (order: number) => ({
  date: "2026-01-02T03:04:05Z",
  idSeed: 100 * (order + 1),
});

const applyTo =
  (
    reviewer: FolioDocxReviewer,
  ): Parameters<
    typeof replayInListedOrder
  >[0]["target"]["applyDocumentOperations"] =>
  (batch, options) =>
    reviewer.applyDocumentOperationsToStory({
      ...options,
      batch,
      story: { type: "main" },
      tableTemplates: TABLE_TEMPLATES,
    });

/** What a caller gets: the answers, and the document now and once reviewed. */
const outcomeOf = async (reviewer: FolioDocxReviewer, answers: string[]) => {
  const saved = await reviewer.toBuffer();
  const live = await savedParts(reviewer);
  const reviewed = async (decide: "acceptAll" | "rejectAll") => {
    const now = await open(saved);
    now[decide]();
    return savedParts(now);
  };
  const outcome = {
    answers,
    live,
    acceptedReopened: await reviewed("acceptAll"),
    rejectedReopened: await reviewed("rejectAll"),
  };
  reviewer.acceptAll();
  return { ...outcome, accepted: await savedParts(reviewer) };
};

const asBatch = async ({
  start,
  author,
  container,
  mode,
  operations,
}: Case) => {
  const reviewer = await open(await documentOf(start, container), author);
  const { skipped } = applyTo(reviewer)(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations,
    },
    {
      snapshot: reviewer.snapshot(),
      undefinedReferences: "refuse",
      revisionStamp: stampAt(0),
    },
  );
  return outcomeOf(
    reviewer,
    operations.map(
      ({ id }) => skipped.find((skip) => skip.id === id)?.reason ?? "applied",
    ),
  );
};

const inTurn = async ({ start, author, container, mode, operations }: Case) => {
  const reviewer = await open(await documentOf(start, container), author);
  const { outcomes } = replayInListedOrder({
    target: {
      getContent: () => reviewer.getContent(),
      snapshot: () => reviewer.snapshot(),
      toDocument: () => reviewer.toDocument(),
      applyDocumentOperations: applyTo(reviewer),
    },
    operations,
    mode,
    stampForIndex: stampAt,
    read: () => undefined,
  });
  return outcomeOf(
    reviewer,
    outcomes.map((outcome) =>
      outcome.status === "applied" ? "applied" : outcome.reason,
    ),
  );
};

test("a batch adds protected content and deletes around it as its operations do one at a time", async () => {
  const adder = fc
    .constantFrom(...Object.values(ADDERS).flat())
    .chain((add) => fc.constantFrom(...AT).map((at) => add(at)));
  const remover = fc.tuple(
    fc.constantFrom(...REMOVERS),
    fc.constantFrom(...AT),
  );
  await assertProperty(
    fc.asyncProperty(
      fc.record({
        start: fc.constantFrom(...STARTS),
        author: fc.constantFrom(...AUTHORS),
        container: fc.constantFrom(...CONTAINERS),
        mode: fc.constantFrom(...MODES),
        add: adder,
        removers: fc.array(remover, { minLength: 1, maxLength: 2 }),
      }),
      async ({ start, author, container, mode, add, removers }) => {
        const sent: Case = {
          start,
          author,
          container,
          mode,
          operations: [
            add,
            ...removers.map(([remove, at], index) =>
              remove(PAIR_BLOCKS[at].id, `remove-${String(index)}`),
            ),
          ],
        };
        expect(await asBatch(sent)).toEqual(await inTurn(sent));
      },
    ),
    {
      id: "a batch adds protected content and deletes around it as its operations do one at a time",
      numRuns: 120,
      examples: [
        [
          {
            start: "deletedC",
            author: "Reviewer",
            container: "body",
            mode: "tracked-changes",
            add: ADDERS.comment[0]("C"),
            removers: [[REMOVERS[0], "B"]],
          },
        ],
      ],
    },
  );
});

test("a batch checked one operation at a time cuts its redlines as finely", async () => {
  const alternating = (first: string, second: string) =>
    Array.from({ length: 2000 }, (_unused, index) =>
      index % 2 === 0 ? first : second,
    ).join(" ");
  const [LONG, KEPT, LAST] = ["1000000A", "1000000B", "1000000C"];
  const paragraph = (
    paraId: string,
    text: string,
    alignment: "left" | "right" | "center",
  ): Paragraph => ({
    type: "paragraph",
    paraId,
    formatting: { alignment },
    content: [{ type: "run", content: [{ type: "text", text }] }],
  });
  const bytes = await createDocx({
    package: {
      document: {
        content: [
          paragraph(LONG, alternating("a", "b"), "left"),
          paragraph(KEPT, "Kept", "right"),
          paragraph(LAST, "Last", "center"),
        ],
      },
    },
  });
  let reviewer = await open(bytes, "Author");
  const send = (operations: FolioDocumentOperation[]) =>
    reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations,
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
  send([{ id: "last", type: "deleteBlock", blockId: LAST }]);
  reviewer = await open(await reviewer.toBuffer());
  const { skipped } = send([
    {
      id: "long",
      type: "replaceBlock",
      blockId: LONG,
      text: alternating("b", "a"),
    },
    {
      id: "comment",
      type: "commentOnBlock",
      blockId: LAST,
      comment: { text: "Added" },
    },
    { id: "delete", type: "deleteBlock", blockId: KEPT },
  ]);
  // The refusal shows that the batch ran again, one checked step at a time.
  expect(skipped.map(({ id }) => id)).toEqual(["delete"]);
  const [long] = reviewer.toDocument().package.document.content;
  expect(
    long?.type === "paragraph" &&
      long.content.some(({ type }) => type === "run"),
  ).toBe(true);
});
