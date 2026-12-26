/**
 * Operations of one batch name targets that overlap, nest or repeat. The
 * batch gives what the same operations give one at a time in the order
 * listed: the same answer for each and the same document, live, accepted and
 * rejected; no operation ever edits a block it did not name.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import type { Node as PMNode } from "prosemirror-model";

import { replayInListedOrder } from "../../../../test/consumer-scenarios/support/contract-replay";
import { namedProperty } from "../../../../test/property-symptoms";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  blockTexts,
  openReviewer,
  paragraphsDocx,
  reopened,
  reopenedAccepted,
  reviewerPresentation,
  textRun,
} from "../__tests__/operationBatchDocuments";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationResult,
} from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown";
import { paragraphPropertiesSnapshot } from "../prosemirror/commands/propertyChangeScope";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { ParagraphFormatting } from "../types/document";
import type { FolioDocxReviewer } from "./headless";
import { createFolioAITextRangeHandle } from "./snapshot";
import type {
  FolioAIBlockParagraphProperties,
  FolioAIEditSnapshot,
} from "./types";

setDefaultTimeout(propertyTestTimeout(60_000));

type Mode = "direct" | "tracked-changes";
const MODES: readonly Mode[] = ["direct", "tracked-changes"];

const shownDoc = (reviewer: FolioDocxReviewer) =>
  toProseDoc(reviewer.toDocument());

const paragraphProjection = (doc: PMNode) => {
  const rows: {
    text: string;
    properties: ReturnType<typeof paragraphPropertiesSnapshot>;
  }[] = [];
  doc.descendants((node) => {
    if (node.type.name === "paragraph")
      rows.push({
        text: node.textContent,
        properties: paragraphPropertiesSnapshot(node),
      });
  });
  return rows;
};

const apply = (
  reviewer: FolioDocxReviewer,
  mode: Mode,
  operations: FolioDocumentOperation[],
  revisionStamp?: { date: string; idSeed: number },
): FolioDocumentOperationResult =>
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations,
    },
    {
      snapshot: reviewer.snapshot(),
      undefinedReferences: "refuse",
      ...(revisionStamp === undefined ? {} : { revisionStamp }),
    },
  );

test.each(MODES)(
  "equal-coordinate insertions retain their requested document order (%s)",
  async (mode) => {
    const reviewer = await openReviewer(
      await paragraphsDocx([[textRun("Anchor.")], [textRun("Following.")]]),
    );
    const blockId = reviewer.snapshot().blocks.at(0)?.id;
    expect(blockId).toBeDefined();
    if (blockId === undefined) return;
    const result = apply(reviewer, mode, [
      {
        id: "first",
        type: "insertAfterBlock",
        blockId,
        text: "First inserted.",
      },
      {
        id: "second",
        type: "insertAfterBlock",
        blockId,
        text: "Second inserted.",
      },
    ]);
    expect(result.skipped).toEqual([]);
    const expected = [
      "Anchor.",
      "First inserted.",
      "Second inserted.",
      "Following.",
    ];
    expect(blockTexts(reviewer)).toEqual(expected);
    const saved =
      mode === "direct"
        ? await reopened(reviewer)
        : await reopenedAccepted(reviewer);
    expect(blockTexts(saved)).toEqual(expected);
  },
);

describe("an operation inside a block another operation of the batch deletes", () => {
  const threeClauses = () =>
    paragraphsDocx([
      [textRun("Alpha beta gamma.")],
      [textRun("Second clause.")],
      [textRun("Third clause.")],
    ]);

  test.each(MODES)(
    "runs before the deletion in listed order and never edits the next paragraph (%s, saved and reopened)",
    async (mode) => {
      const reviewer = await openReviewer(await threeClauses());
      const blockId = reviewer.snapshot().blocks[0]?.id ?? "";
      const result = apply(reviewer, mode, [
        {
          id: "replace",
          type: "replaceInBlock",
          blockId,
          find: "Alpha",
          replace: "First",
        },
        { id: "delete", type: "deleteBlock", blockId },
      ]);

      // Under listed-order execution (batch rule "The rule"), `replace` runs then
      // `delete` runs on the same block, matching single calls in listed order.
      expect(result.applied.map(({ id }) => id)).toEqual(["replace", "delete"]);
      expect(result.skipped).toEqual([]);
      const final =
        mode === "direct"
          ? await reopened(reviewer)
          : await reopenedAccepted(reviewer);
      expect(blockTexts(final)).toEqual(["Second clause.", "Third clause."]);
    },
  );

  test.each(MODES)(
    "refuses a replace after a deletion of the same block (%s)",
    async (mode) => {
      const reviewer = await openReviewer(await threeClauses());
      const blockId = reviewer.snapshot().blocks[0]?.id ?? "";
      const result = apply(reviewer, mode, [
        { id: "delete", type: "deleteBlock", blockId },
        {
          id: "replace",
          type: "replaceInBlock",
          blockId,
          find: "Alpha",
          replace: "First",
        },
      ]);

      // Under batch rule "Ranges and offsets", `delete` removes the block's characters so
      // `replace` is skipped with `removedContent` and never edits the next
      // paragraph.
      expect(result.skipped.map(({ id, reason }) => ({ id, reason }))).toEqual([
        { id: "replace", reason: "removedContent" },
      ]);
      const final =
        mode === "direct"
          ? await reopened(reviewer)
          : await reopenedAccepted(reviewer);
      expect(blockTexts(final)).toEqual(["Second clause.", "Third clause."]);
    },
  );
});

describe("a row inserted in a batch that changes blocks around its table", () => {
  test.each(MODES)(
    "lands where it was resolved (%s, saved and reopened)",
    async (mode) => {
      const source = [
        "Lead paragraph.",
        "",
        "| A1 | B1 |",
        "| --- | --- |",
        "| A2 | B2 |",
        "| A3 | B3 |",
        "",
        "Tail paragraph.",
      ].join("\n");
      const reviewer = await openReviewer(
        (
          await ensureParaIds(
            new Uint8Array(await createDocx(fromMarkdown(source))),
          )
        ).docx.slice().buffer,
      );
      const idOf = (text: string) =>
        reviewer.snapshot().blocks.find((block) => block.text === text)?.id ??
        "";
      const result = apply(reviewer, mode, [
        {
          id: "row",
          type: "insertTableRow",
          blockId: idOf("A2"),
          cellTexts: ["X", "Y"],
        },
        {
          id: "lead",
          type: "insertAfterBlock",
          blockId: idOf("Lead paragraph."),
          text: "Inserted before the table.",
        },
        { id: "delete", type: "deleteBlock", blockId: idOf("Lead paragraph.") },
        {
          id: "cell",
          type: "replaceInBlock",
          blockId: idOf("A1"),
          find: "A1",
          replace: "A one",
        },
        {
          id: "tail",
          type: "splitBlock",
          blockId: idOf("Tail paragraph."),
          offset: 4,
          separator: " ",
        },
      ]);
      expect(result.skipped).toEqual([]);
      const final =
        mode === "direct"
          ? await reopened(reviewer)
          : await reopenedAccepted(reviewer);
      expect(blockTexts(final)).toEqual([
        "Inserted before the table.",
        "A one",
        "B1",
        "A2",
        "B2",
        "X",
        "Y",
        "A3",
        "B3",
        "Tail",
        "paragraph.",
      ]);
    },
  );
});

// ---------------------------------------------------------------------------
// The class: every pair and random batches against the one-at-a-time oracle.
// ---------------------------------------------------------------------------

const BLOCK_COUNT = 4;
const TOKEN_COUNT = 4;

const token = (block: number, index: number): string =>
  `t${String(block)}${String(index)}x`;
const blockText = (block: number): string =>
  Array.from({ length: TOKEN_COUNT }, (_, index) => token(block, index)).join(
    " ",
  );

type Span = { block: number; first: number; last: number };

type GeneratedOperation =
  | ({
      kind:
        "replaceInBlock" | "replaceRange" | "formatRange" | "commentOnRange";
    } & Span)
  | { kind: "splitBlock"; block: number; before: number }
  | { kind: "mergeBlockWithNext"; block: number; separator?: string }
  | {
      kind: "setBlockParagraphProperties";
      block: number;
      properties: FolioAIBlockParagraphProperties;
    }
  | {
      kind:
        | "commentOnBlock"
        | "deleteBlock"
        | "replaceBlock"
        | "insertAfterBlock"
        | "insertBeforeBlock";
      block: number;
    };

const spanText = ({ block, first, last }: Span): string =>
  Array.from({ length: last - first + 1 }, (_, offset) =>
    token(block, first + offset),
  ).join(" ");

/**
 * The operation `generated` stands for, resolved against the reviewer's
 * document as it stands: token text is looked up where it is now. `null`
 * when what it names is no longer there.
 */
const materialize = (
  reviewer: { snapshot(): FolioAIEditSnapshot },
  blockIds: readonly string[],
  generated: GeneratedOperation,
  index: number,
): FolioDocumentOperation | null => {
  const id = `op${String(index)}`;
  const blockId = blockIds[generated.block] ?? "";
  const current = reviewer
    .snapshot()
    .blocks.find((block) => block.id === blockId);
  if (!current) {
    return null;
  }
  const rangeOf = (span: Span) => {
    const text = spanText(span);
    const start = current.text.indexOf(text);
    return start < 0
      ? null
      : createFolioAITextRangeHandle({
          blockId,
          text: current.text,
          startOffset: start,
          endOffset: start + text.length,
        });
  };
  switch (generated.kind) {
    case "replaceInBlock": {
      const find = spanText(generated);
      return current.text.includes(find)
        ? {
            id,
            type: "replaceInBlock",
            blockId,
            find,
            replace: `new${String(index)}`,
          }
        : null;
    }
    case "replaceRange": {
      const range = rangeOf(generated);
      return (
        range && {
          id,
          type: "replaceRange",
          range,
          replace: `rng${String(index)}`,
        }
      );
    }
    case "formatRange": {
      const range = rangeOf(generated);
      return (
        range && { id, type: "formatRange", range, formatting: { bold: true } }
      );
    }
    case "commentOnRange": {
      const range = rangeOf(generated);
      return (
        range && {
          id,
          type: "commentOnRange",
          range,
          comment: { text: `c${String(index)}` },
        }
      );
    }
    case "commentOnBlock":
      return {
        id,
        type: "commentOnBlock",
        blockId,
        comment: { text: `c${String(index)}` },
      };
    case "splitBlock": {
      // After the token before the break, which an edit of the text after
      // the break leaves where it is.
      const previous = token(generated.block, generated.before - 1);
      const at = current.text.indexOf(previous);
      return at < 0
        ? null
        : {
            id,
            type: "splitBlock",
            blockId,
            offset: at + previous.length,
            separator: " ",
          };
    }
    case "mergeBlockWithNext":
      return {
        id,
        type: generated.kind,
        blockId,
        ...(generated.separator !== undefined && {
          separator: generated.separator,
        }),
      };
    case "deleteBlock":
      return { id, type: generated.kind, blockId };
    case "replaceBlock":
      return {
        id,
        type: "replaceBlock",
        blockId,
        text: `whole${String(index)}`,
      };
    case "setBlockParagraphProperties":
      return {
        id,
        type: "setBlockParagraphProperties",
        blockId,
        properties: generated.properties,
      };
    case "insertAfterBlock":
    case "insertBeforeBlock":
      return { id, type: generated.kind, blockId, text: `ins${String(index)}` };
  }
};

let tokenDocument: Promise<FolioDocxReviewer> | undefined;
/** The token paragraphs, opened once; every batch starts from its own fork. */
const freshReviewer = async (): Promise<FolioDocxReviewer> => {
  tokenDocument ??= paragraphsDocx(
    Array.from({ length: BLOCK_COUNT }, (_, block) => [
      textRun(blockText(block)),
    ]),
  ).then(openReviewer);
  return (await tokenDocument).fork();
};

/** What `reviewer` shows once every change is resolved one way. */
const resolvedPresentation = (
  reviewer: FolioDocxReviewer,
  resolution: "accept" | "reject",
) => {
  const copy = reviewer.fork();
  if (resolution === "accept") copy.acceptAll();
  else copy.rejectAll();
  return reviewerPresentation(copy);
};

type AgainstReplayOptions = {
  /** The document both start from; it is left as it is. */
  from: FolioDocxReviewer;
  mode: Mode;
  operations: readonly FolioDocumentOperation[];
};

/**
 * One date for the batch and for the calls: what a call folds into an earlier
 * revision depends on it, and calls that each read the clock would differ.
 */
const REPLAY_DATE = "2026-01-02T03:04:05.000Z";

/**
 * `operations` as one batch and one at a time in the order listed, on forks
 * of one document: what differs, the batch's reviewer and its answers.
 */
const againstReplay = ({ from, mode, operations }: AgainstReplayOptions) => {
  const problems: string[] = [];
  const batch = from.fork();
  const result = apply(batch, mode, [...operations], {
    date: REPLAY_DATE,
    idSeed: 100_000,
  });
  const inTurn = from.fork();
  const { outcomes } = replayInListedOrder({
    target: inTurn,
    operations,
    mode,
    stampForIndex: (index) => ({
      date: REPLAY_DATE,
      idSeed: 100_000 + 100 * (index + 1),
    }),
    read: () => undefined,
  });
  const skipped = new Map(
    result.skipped.map(({ id, reason }) => [id, reason] as const),
  );
  const compare = (what: string, batched: unknown, alone: unknown) => {
    const [left, right] = [JSON.stringify(batched), JSON.stringify(alone)];
    if (left !== right)
      problems.push(
        `${what}: the batch gives ${left}, one at a time gives ${right}`,
      );
  };
  compare(
    "answers",
    operations.map(({ id }) => [id, skipped.get(id) ?? "applied"]),
    outcomes.map((outcome) => [
      outcome.id,
      outcome.status === "applied" ? "applied" : outcome.reason,
    ]),
  );
  compare(
    "as applied",
    reviewerPresentation(batch),
    reviewerPresentation(inTurn),
  );
  compare(
    "accepted",
    resolvedPresentation(batch, "accept"),
    resolvedPresentation(inTurn, "accept"),
  );
  if (mode !== "direct") {
    const rejected = resolvedPresentation(batch, "reject");
    compare("rejected", rejected, resolvedPresentation(inTurn, "reject"));
    // Rejecting restores the paragraphs; a comment is no revision and stays.
    const restored = (blocks: ReturnType<typeof reviewerPresentation>) =>
      blocks.map(({ text, alignment, mark }) => ({ text, alignment, mark }));
    expect(restored(rejected)).toEqual(
      restored(resolvedPresentation(from, "reject")),
    );
  }
  return { problems, batch, result };
};

type BatchAgainstOneAtATimeOptions = {
  generated: readonly GeneratedOperation[];
  mode: Mode;
  alignments?: readonly ParagraphFormatting["alignment"][];
};

/**
 * `generated` as one batch and one at a time; a block no operation names must
 * keep its text. What went wrong, if anything, naming the batch.
 */
const batchAgainstOneAtATime = async ({
  generated,
  mode,
  alignments = [],
}: BatchAgainstOneAtATimeOptions): Promise<string[]> => {
  const from = await freshReviewer();
  const blockIds = from.snapshot().blocks.map((block) => block.id);
  const initial = alignments.flatMap((alignment, index) =>
    alignment === undefined
      ? []
      : [
          {
            id: `initial-${String(index)}`,
            type: "setBlockParagraphProperties" as const,
            blockId: blockIds[index] ?? "",
            properties: { alignment },
          },
        ],
  );
  if (initial.length > 0)
    expect(apply(from, "direct", initial).skipped).toEqual([]);
  const label = `${mode} ${JSON.stringify(generated)}`;
  const operations = generated.flatMap((operation, index) => {
    const materialized = materialize(from, blockIds, operation, index);
    return materialized === null ? [] : [materialized];
  });
  if (operations.length !== generated.length)
    return [`${label}: an operation did not resolve against its document`];
  const { problems, batch, result } = againstReplay({ from, mode, operations });
  const appliedIds = new Set(result.applied.map(({ id }) => id));
  const applied = generated.filter((_, index) =>
    appliedIds.has(`op${String(index)}`),
  );
  const deletes = (block: number) =>
    applied.some(
      (operation) =>
        operation.kind === "deleteBlock" && operation.block === block,
    );
  const named = new Set(
    generated.flatMap((operation) =>
      operation.kind === "mergeBlockWithNext"
        ? [operation.block, operation.block + 1]
        : [operation.block],
    ),
  );
  // Text put in place of a deleted last block joins the words before it once
  // accepted, as separate calls leave it: the break before the block goes.
  if (
    mode !== "direct" &&
    generated.some(
      (operation, index) =>
        operation.kind === "deleteBlock" &&
        operation.block === BLOCK_COUNT - 1 &&
        appliedIds.has(`op${String(index)}`) &&
        generated.some(
          (later, at) =>
            at > index &&
            later.kind === "replaceBlock" &&
            later.block === operation.block &&
            appliedIds.has(`op${String(at)}`),
        ),
    )
  )
    named.add(BLOCK_COUNT - 2);
  // A merge into a block the batch deletes joins across it, into the block
  // after it, and across every deleted block that follows.
  for (const operation of applied) {
    if (operation.kind !== "mergeBlockWithNext") continue;
    for (let joined = operation.block + 1; deletes(joined); joined++)
      named.add(joined + 1);
  }
  if (mode !== "direct") batch.acceptAll();
  const finalBlocks = batch.snapshot().blocks;
  // Deleting the story's last paragraph leaves the words before it under the
  // deleted paragraph's id.
  const deletedIds = new Set(
    // oxlint-disable-next-line folio-held-block-ids/reread-after-resolution -- the held ids are the claim under test
    blockIds.filter((_, block) => deletes(block)),
  );
  // oxlint-disable-next-line folio-held-block-ids/reread-after-resolution -- the held ids are the claim under test
  for (const [block, blockId] of blockIds.entries()) {
    if (named.has(block)) continue;
    const holds = finalBlocks.some(
      ({ id, text }) =>
        text === blockText(block) && (id === blockId || deletedIds.has(id)),
    );
    if (!holds)
      problems.push(
        `block ${String(block)}, which no operation names, changed`,
      );
  }
  return problems.map((problem) => `${label}: ${problem}`);
};

/** One of every kind on block 1, covering its tokens 1 and 2. */
const KIND_SAMPLES: readonly GeneratedOperation[] = [
  { kind: "replaceInBlock", block: 1, first: 1, last: 2 },
  { kind: "replaceRange", block: 1, first: 1, last: 2 },
  { kind: "formatRange", block: 1, first: 1, last: 2 },
  { kind: "commentOnRange", block: 1, first: 1, last: 2 },
  { kind: "commentOnBlock", block: 1 },
  { kind: "splitBlock", block: 1, before: 2 },
  { kind: "mergeBlockWithNext", block: 1 },
  { kind: "deleteBlock", block: 1 },
  { kind: "replaceBlock", block: 1 },
  {
    kind: "setBlockParagraphProperties",
    block: 1,
    properties: { alignment: "center" },
  },
  { kind: "insertAfterBlock", block: 1 },
  { kind: "insertBeforeBlock", block: 1 },
];

/** The same kinds aimed elsewhere: the rest of block 1, and its neighbours. */
const NEIGHBOUR_SAMPLES: readonly GeneratedOperation[] = [
  { kind: "replaceInBlock", block: 1, first: 2, last: 3 },
  { kind: "replaceInBlock", block: 1, first: 3, last: 3 },
  { kind: "formatRange", block: 1, first: 0, last: 3 },
  { kind: "splitBlock", block: 1, before: 3 },
  { kind: "replaceInBlock", block: 2, first: 0, last: 0 },
  { kind: "deleteBlock", block: 2 },
  {
    kind: "setBlockParagraphProperties",
    block: 2,
    properties: { alignment: "center" },
  },
  { kind: "insertBeforeBlock", block: 2 },
  { kind: "mergeBlockWithNext", block: 0 },
  { kind: "mergeBlockWithNext", block: 2 },
  { kind: "deleteBlock", block: 0 },
];

describe("a batch of two operations on one block or its neighbours", () => {
  for (const mode of MODES) {
    test(`either refuses the conflict or applies them as one at a time would (${mode})`, async () => {
      const problems: string[] = [];
      for (const first of KIND_SAMPLES) {
        for (const second of [...KIND_SAMPLES, ...NEIGHBOUR_SAMPLES]) {
          problems.push(
            ...(await batchAgainstOneAtATime({
              generated: [first, second],
              mode,
            })),
          );
          problems.push(
            ...(await batchAgainstOneAtATime({
              generated: [second, first],
              mode,
            })),
          );
        }
      }
      expect(problems).toEqual([]);
    }, 240_000);
  }
});

describe("a tied insertion and paragraph-property write beside a merge", () => {
  const orders: readonly (readonly GeneratedOperation[])[] = [
    [
      { kind: "insertBeforeBlock", block: 3 },
      { kind: "mergeBlockWithNext", block: 0 },
      {
        kind: "setBlockParagraphProperties",
        block: 3,
        properties: { alignment: "center" },
      },
    ],
    [
      {
        kind: "setBlockParagraphProperties",
        block: 3,
        properties: { alignment: "center" },
      },
      { kind: "mergeBlockWithNext", block: 0 },
      { kind: "insertBeforeBlock", block: 3 },
    ],
  ];

  for (const mode of MODES) {
    test(`matches one-at-a-time execution for both tie orders (${mode})`, async () => {
      for (const generated of orders) {
        expect(await batchAgainstOneAtATime({ generated, mode })).toEqual([]);
      }
    });
  }

  // #2158: two insertions before the block a merge joins into, one of them
  // reformatted, in either order against the merge.
  for (const mode of MODES) {
    test(`matches one-at-a-time execution with two insertions before the merged block (${mode})`, async () => {
      const generated: readonly GeneratedOperation[] = [
        { kind: "insertBeforeBlock", block: 1 },
        {
          kind: "setBlockParagraphProperties",
          block: 1,
          properties: { alignment: "center" },
        },
        { kind: "mergeBlockWithNext", block: 0 },
        { kind: "insertBeforeBlock", block: 1 },
      ];
      expect(await batchAgainstOneAtATime({ generated, mode })).toEqual([]);
    });
  }
});

describe("a batch that deletes the story's last paragraph and inserts after it", () => {
  // Deleted alone, the last paragraph keeps its mark and stays a paragraph to
  // format. The insertion after it lands first, so the deletion then takes
  // its mark as well, and its properties with it: formatting it is refused,
  // whichever of the three comes last.
  const last = BLOCK_COUNT - 1;
  const trio: readonly GeneratedOperation[] = [
    { kind: "deleteBlock", block: last },
    { kind: "insertAfterBlock", block: last },
    {
      kind: "setBlockParagraphProperties",
      block: last,
      properties: { alignment: "center" },
    },
  ];
  const orders = [
    [0, 1, 2],
    [0, 2, 1],
    [1, 0, 2],
    [1, 2, 0],
    [2, 0, 1],
    [2, 1, 0],
  ].map((order) => order.flatMap((index) => trio[index] ?? []));

  for (const mode of MODES) {
    test(`refuses the conflict and applies the rest as one at a time would (${mode})`, async () => {
      const problems: string[] = [];
      // The counterexample the random batch below found.
      const found: GeneratedOperation[] = [
        { kind: "deleteBlock", block: last },
        { kind: "insertAfterBlock", block: last },
        { kind: "splitBlock", block: 0, before: 1 },
        {
          kind: "setBlockParagraphProperties",
          block: last,
          properties: { alignment: "center" },
        },
      ];
      // Found once the paragraph a removed break leaves became the one after it.
      const insertedBefore: GeneratedOperation[] = [
        { kind: "insertBeforeBlock", block: last },
        {
          kind: "setBlockParagraphProperties",
          block: last,
          properties: { alignment: "center" },
        },
        { kind: "deleteBlock", block: last },
      ];
      const deletedWithEarlierEdit: GeneratedOperation[] = [
        { kind: "deleteBlock", block: last },
        { kind: "replaceInBlock", block: 0, first: 0, last: 0 },
      ];
      for (const generated of [
        ...orders,
        found,
        insertedBefore,
        deletedWithEarlierEdit,
      ]) {
        problems.push(...(await batchAgainstOneAtATime({ generated, mode })));
      }
      expect(problems).toEqual([]);
    });
  }

  test("refuses paragraph properties listed after the deletion only when applied directly", async () => {
    for (const mode of MODES) {
      const session = await freshReviewer();
      const blockId = session.snapshot().blocks[last]?.id ?? "";
      const { skipped } = apply(session, mode, [
        { id: "delete", type: "deleteBlock", blockId },
        { id: "insert", type: "insertAfterBlock", blockId, text: "Added." },
        {
          id: "center",
          type: "setBlockParagraphProperties",
          blockId,
          properties: { alignment: "center" },
        },
      ]);
      // A tracked deletion of the last paragraph marks the break before it,
      // so the paragraph and its own properties still stand.
      expect(skipped.map(({ id, reason }) => ({ id, reason }))).toEqual(
        mode === "direct" ? [{ id: "center", reason: "missingBlock" }] : [],
      );
    }
  });
});

describe("a merge into blocks the batch deletes", () => {
  const last = BLOCK_COUNT - 1;
  const cases: Record<string, GeneratedOperation[]> = {
    "joins across a deleted block": [
      { kind: "deleteBlock", block: 1 },
      { kind: "mergeBlockWithNext", block: 0 },
    ],
    "joins across a run of deleted blocks": [
      { kind: "deleteBlock", block: 1 },
      { kind: "mergeBlockWithNext", block: 0 },
      { kind: "deleteBlock", block: 2 },
    ],
    // The counterexample the random batch below found: nothing follows the
    // deleted block to join into.
    "deleted to the story's end": [
      { kind: "deleteBlock", block: last },
      { kind: "mergeBlockWithNext", block: last - 1 },
      { kind: "replaceInBlock", block: 0, first: 0, last: 0 },
      { kind: "splitBlock", block: 0, before: 1 },
    ],
  };
  for (const mode of MODES) {
    for (const [name, generated] of Object.entries(cases)) {
      test(`${name}: as one at a time would (${mode})`, async () => {
        expect(await batchAgainstOneAtATime({ generated, mode })).toEqual([]);
      });
    }
  }

  test("applied directly, a merge with nothing left to join is refused", async () => {
    const session = await freshReviewer();
    const blocks = session.snapshot().blocks;
    const result = apply(session, "direct", [
      { id: "delete", type: "deleteBlock", blockId: blocks[last]?.id ?? "" },
      {
        id: "merge",
        type: "mergeBlockWithNext",
        blockId: blocks[last - 1]?.id ?? "",
        separator: " ",
      },
    ]);
    expect(result.skipped.map(({ id, reason }) => ({ id, reason }))).toEqual([
      { id: "merge", reason: "unsupportedBlock" },
    ]);
  });

  test("tracked, a merge of the break a final deletion already marked has nothing to do", async () => {
    const session = await freshReviewer();
    const blocks = session.snapshot().blocks;
    const result = apply(session, "tracked-changes", [
      { id: "delete", type: "deleteBlock", blockId: blocks[last]?.id ?? "" },
      {
        id: "merge",
        type: "mergeBlockWithNext",
        blockId: blocks[last - 1]?.id ?? "",
        separator: " ",
      },
    ]);
    expect(result.skipped.map(({ id, reason }) => ({ id, reason }))).toEqual([
      { id: "merge", reason: "noopOperation" },
    ]);
    session.acceptAll();
    const accepted = session.snapshot().blocks.map(({ text }) => text);
    expect(accepted.at(-1)).toBe(blockText(last - 1));
  });

  test("deleting the last block carries its predecessor's admissible batch properties", async () => {
    const generated: GeneratedOperation[] = [
      {
        kind: "setBlockParagraphProperties",
        block: 2,
        properties: { alignment: "center" },
      },
      { kind: "deleteBlock", block: 3 },
      { kind: "mergeBlockWithNext", block: 0 },
    ];
    expect(
      await batchAgainstOneAtATime({ generated, mode: "tracked-changes" }),
    ).toEqual([]);
  });
});

// Pairwise operation sweeps miss the deferred final-break dependency. Exercise
// the merge/format/delete topology with both equal and different carrier properties.
describe("a merge past a break retired by the same batch", () => {
  const alignments = [
    [undefined, undefined, undefined, undefined],
    ["left", "left", "center", "left"],
    ["right", "left", "center", "right"],
    ["center", "right", "left", "center"],
    ["both", "both", "both", "both"],
  ] as const satisfies readonly (readonly ParagraphFormatting["alignment"][])[];
  const orders = [
    [0, 1, 2],
    [0, 2, 1],
    [1, 0, 2],
    [1, 2, 0],
    [2, 0, 1],
    [2, 1, 0],
  ];
  test.each(MODES)(
    "matches one-at-a-time property ownership (%s)",
    async (mode) => {
      const problems: string[] = [];
      for (const initial of alignments) {
        for (const merge of [0, 1]) {
          for (const block of [0, 1, 2]) {
            for (const separator of ["", " · "]) {
              const trio = [
                { kind: "mergeBlockWithNext", block: merge, separator },
                {
                  kind: "setBlockParagraphProperties",
                  block,
                  properties: { alignment: "center" },
                },
                { kind: "deleteBlock", block: BLOCK_COUNT - 1 },
              ] as const satisfies readonly GeneratedOperation[];
              for (const order of orders) {
                const generated = order.flatMap(
                  (index) => trio.at(index) ?? [],
                );
                problems.push(
                  ...(await batchAgainstOneAtATime({
                    generated,
                    mode,
                    alignments: initial,
                  })),
                );
              }
            }
          }
        }
      }
      expect(problems).toEqual([]);
    },
  );
});

describe("deleting the last paragraph right after a paragraph added before it", () => {
  // The added paragraph's break is retracted: it joins the emptied last one
  // at once. Accepted, that reads as the deletion applied directly, which
  // keeps the added paragraph and its properties; rejected, as nothing done.
  const last = BLOCK_COUNT - 1;
  type Centred = "never" | "before the edits" | "tracked, in an earlier batch";
  const CENTRED: readonly Centred[] = [
    "never",
    "before the edits",
    "tracked, in an earlier batch",
  ];
  const centre = (session: FolioDocxReviewer, mode: Mode, blockId: string) =>
    apply(session, mode, [
      {
        id: "center",
        type: "setBlockParagraphProperties",
        blockId,
        properties: { alignment: "center" },
      },
    ]);
  const start = async (centred: Centred) => {
    const session = await freshReviewer();
    if (centred === "before the edits") {
      centre(session, "direct", session.snapshot().blocks[last]?.id ?? "");
    }
    return session;
  };
  const run = async (mode: Mode, centred: Centred) => {
    const session = await start(centred);
    const lastId = session.snapshot().blocks[last]?.id ?? "";
    apply(session, mode, [
      {
        id: "insert",
        type: "insertBeforeBlock",
        blockId: lastId,
        text: "Added.",
      },
    ]);
    if (centred === "tracked, in an earlier batch") {
      centre(session, mode, lastId);
    }
    const result = apply(session, mode, [
      { id: "delete", type: "deleteBlock", blockId: lastId },
    ]);
    expect(result.skipped).toEqual([]);
    return session;
  };

  test.each(CENTRED)(
    "accepts to the direct result (last paragraph centred: %s)",
    async (centred) => {
      const direct = await run("direct", centred);
      const tracked = await run("tracked-changes", centred);
      tracked.acceptAll();
      expect(reviewerPresentation(tracked)).toEqual(
        reviewerPresentation(direct),
      );
    },
  );

  test.each(CENTRED)(
    "rejects to the document it started from (last paragraph centred: %s)",
    async (centred) => {
      const original = await start(centred);
      const tracked = await run("tracked-changes", centred);
      tracked.rejectAll();
      expect(reviewerPresentation(tracked)).toEqual(
        reviewerPresentation(original),
      );
    },
  );
});

const spanArbitrary = fc
  .record({
    block: fc.nat({ max: BLOCK_COUNT - 1 }),
    first: fc.nat({ max: TOKEN_COUNT - 1 }),
    length: fc.nat({ max: 1 }),
  })
  .map(({ block, first, length }) => ({
    block,
    first,
    last: Math.min(TOKEN_COUNT - 1, first + length),
  }));

const paragraphPatchArbitrary = fc.oneof(
  fc
    .constantFrom("left" as const, "center" as const, "right" as const)
    .map((alignment) => ({ alignment })),
  fc
    .integer({ min: 0, max: 720 })
    .map((spaceBefore) => ({ spacing: { spaceBefore } })),
  fc
    .integer({ min: 0, max: 720 })
    .map((indentLeft) => ({ indentation: { indentLeft } })),
);

const operationArbitrary: fc.Arbitrary<GeneratedOperation> = fc.oneof(
  fc
    .tuple(
      fc.constantFrom(
        "replaceInBlock" as const,
        "replaceRange" as const,
        "formatRange" as const,
        "commentOnRange" as const,
      ),
      spanArbitrary,
    )
    .map(([kind, { block, first, last }]) => ({ kind, block, first, last })),
  fc
    .record({
      block: fc.nat({ max: BLOCK_COUNT - 1 }),
      before: fc.integer({ min: 1, max: TOKEN_COUNT - 1 }),
    })
    .map(({ block, before }) => ({
      kind: "splitBlock" as const,
      block,
      before,
    })),
  fc
    .tuple(
      fc.constantFrom(
        "commentOnBlock" as const,
        "deleteBlock" as const,
        "replaceBlock" as const,
        "setBlockParagraphProperties" as const,
        "insertAfterBlock" as const,
        "insertBeforeBlock" as const,
      ),
      fc.nat({ max: BLOCK_COUNT - 1 }),
    )
    .map(([kind, block]) =>
      kind === "setBlockParagraphProperties"
        ? { kind, block, properties: { alignment: "center" as const } }
        : { kind, block },
    ),
  fc
    .nat({ max: BLOCK_COUNT - 2 })
    .map((block) => ({ kind: "mergeBlockWithNext" as const, block })),
);

describe("insertions on either side of a block the batch deletes", () => {
  test.each(MODES)("land each beside its own anchor (%s)", async (mode) => {
    const session = await freshReviewer();
    const ids = session.snapshot().blocks.map(({ id }) => id);
    const [before, deleted] = ids;
    if (before === undefined || deleted === undefined)
      throw new TypeError("The fixture needs two blocks");
    const result = apply(session, mode, [
      { id: "delete", type: "deleteBlock", blockId: deleted },
      {
        id: "before-deleted",
        type: "insertBeforeBlock",
        blockId: deleted,
        text: "first",
      },
      {
        id: "after-previous",
        type: "insertAfterBlock",
        blockId: before,
        text: "second",
      },
    ]);
    expect(result.skipped).toEqual([]);
    // One goes right after its anchor, as a single call puts it; the other
    // stands where the deleted block stood.
    session.acceptAll();
    expect(blockTexts(session).slice(1, 3)).toEqual(["second", "first"]);
  });
});

describe("a block added after the last paragraph, which a merge joins and the batch deletes", () => {
  test("strikes the block's words and keeps the merge's properties, as separate calls do", async () => {
    const from = await freshReviewer();
    const ids = from.snapshot().blocks.map(({ id }) => id);
    const merged = ids.at(-2);
    const last = ids.at(-1);
    if (merged === undefined || last === undefined)
      throw new TypeError("The fixture needs two blocks");
    const { problems, batch, result } = againstReplay({
      from,
      mode: "tracked-changes",
      operations: [
        { id: "add", type: "insertAfterBlock", blockId: last, text: "added" },
        {
          id: "merge",
          type: "mergeBlockWithNext",
          blockId: merged,
          separator: " ",
          mergedParagraphProperties: { alignment: "center" },
        },
        { id: "delete", type: "deleteBlock", blockId: last },
      ],
    });
    expect(problems).toEqual([]);
    expect(result.skipped).toEqual([]);
    const rejected = batch.fork();
    rejected.rejectAll();
    expect(paragraphProjection(shownDoc(rejected))).toEqual(
      paragraphProjection(shownDoc(from)),
    );
    batch.acceptAll();
    // The merged words and the added block end up in one paragraph: the
    // deletion takes the break the merge left between them.
    expect(blockTexts(batch).at(-1)).toBe(
      `${blockText(BLOCK_COUNT - 2)} added`,
    );
  });
});

describe("two paragraph-property operations on one block", () => {
  test.each(MODES)("both apply in the order listed (%s)", async (mode) => {
    const session = await freshReviewer();
    const blockId = session.snapshot().blocks[1]?.id ?? "";
    const align = (
      id: string,
      alignment: "center" | "right",
    ): FolioDocumentOperation => ({
      id,
      type: "setBlockParagraphProperties",
      blockId,
      properties: { alignment },
    });
    const result = apply(session, mode, [
      align("center", "center"),
      align("right", "right"),
    ]);
    expect(result.applied.map(({ id }) => id)).toEqual(["center", "right"]);
    expect(result.skipped).toEqual([]);
    expect(shownDoc(session).child(1).attrs["alignment"]).toBe("right");
    session.rejectAll();
    expect(shownDoc(session).child(1).attrs["alignment"] ?? null).toBe(
      mode === "direct" ? "right" : null,
    );
  });
});

describe("a random batch with overlapping, nested and duplicate targets", () => {
  test(
    "refuses each conflict and applies the rest as one at a time would",
    async () => {
      await assertProperty(
        namedProperty(
          "batch.conflicts-refused-rest-sequential",
          "A batch refuses each conflict and applies the rest as one at a time would",
          fc.asyncProperty(
            fc.array(operationArbitrary, { minLength: 2, maxLength: 7 }),
            fc.constantFrom(...MODES),
            async (generated, mode) => {
              expect(await batchAgainstOneAtATime({ generated, mode })).toEqual(
                [],
              );
            },
          ),
        ),
        {
          numRuns: 150,
          id: "refuses each conflict and applies the rest as one at a time would",
        },
      );
    },
    propertyTestTimeout(300_000),
  );
});

describe("an insertion before a chain of merges a final deletion extends", () => {
  // The chain leaves the last paragraph once the deletion retires the break
  // before it, so that paragraph is the one the insertion reads as.
  for (const mode of MODES) {
    test(`copies the paragraph the chain leaves (${mode})`, async () => {
      const generated: GeneratedOperation[] = [
        { kind: "insertBeforeBlock", block: 0 },
        { kind: "mergeBlockWithNext", block: 0 },
        {
          kind: "setBlockParagraphProperties",
          block: 2,
          properties: { alignment: "center" },
        },
        { kind: "mergeBlockWithNext", block: 1 },
        { kind: "deleteBlock", block: 3 },
      ];
      expect(await batchAgainstOneAtATime({ generated, mode })).toEqual([]);
    });
  }
});

describe("deletions beside a property write, an insertion or a merge", () => {
  // The batch retires a final paragraph's break once it has finished, and runs
  // what shares a gap in one order. Every shape of those, one at a time.
  const blocks = Array.from({ length: BLOCK_COUNT }, (_, block) => block);
  const deletionSets = Array.from({ length: 2 ** BLOCK_COUNT }, (_, set) =>
    blocks.filter((block) => (set >> block) % 2 === 1),
  );
  const companions = (block: number): GeneratedOperation[] => [
    { kind: "insertBeforeBlock", block },
    { kind: "insertAfterBlock", block },
    ...(block > 0
      ? [{ kind: "mergeBlockWithNext" as const, block: block - 1 }]
      : []),
  ];

  test(
    "applies as one at a time would, whichever order the batch names them",
    async () => {
      const problems: string[] = [];
      for (const mode of MODES) {
        for (const deleted of deletionSets) {
          for (let block = 0; block < BLOCK_COUNT; block += 1) {
            const write: GeneratedOperation = {
              kind: "setBlockParagraphProperties",
              block,
              properties: { alignment: "center" },
            };
            const deletions = deleted.map((target): GeneratedOperation => ({
              kind: "deleteBlock",
              block: target,
            }));
            const others = companions(block);
            const sets: GeneratedOperation[][] = [
              [write],
              ...others.map((companion) => [companion]),
              ...others.map((companion) => [companion, write]),
            ];
            for (const set of sets) {
              for (const generated of [
                [...set, ...deletions],
                [...deletions, ...set],
                [...set.toReversed(), ...deletions],
                [...deletions, ...set.toReversed()],
              ]) {
                if (generated.length < 2) continue;
                problems.push(
                  ...(await batchAgainstOneAtATime({ generated, mode })),
                );
              }
            }
          }
        }
      }
      expect(problems).toEqual([]);
    },
    propertyTestTimeout(120_000),
  );
});

describe("a property edit beside blocks put in the gap before its paragraph", () => {
  const operations: readonly GeneratedOperation[] = [
    { kind: "insertBeforeBlock", block: 1 },
    { kind: "insertAfterBlock", block: 0 },
    { kind: "insertBeforeBlock", block: 1 },
    {
      kind: "setBlockParagraphProperties",
      block: 1,
      properties: { alignment: "center" },
    },
  ];
  const ordersOf = (
    rest: readonly GeneratedOperation[],
  ): GeneratedOperation[][] =>
    rest.length === 0
      ? [[]]
      : rest.flatMap((first, index) =>
          ordersOf(rest.toSpliced(index, 1)).map((order) =>
            order.toSpliced(0, 0, first),
          ),
        );

  test.each(MODES)("equals one at a time in every order (%s)", async (mode) => {
    const problems: string[] = [];
    for (const set of [
      operations,
      [...operations.slice(1), { kind: "deleteBlock", block: 1 } as const],
    ])
      for (const generated of ordersOf(set))
        problems.push(...(await batchAgainstOneAtATime({ generated, mode })));
    expect(problems).toEqual([]);
  });
});

describe("a split after a word replaced at the start of a commented range", () => {
  test.each(MODES)("applies as one at a time would (%s)", async (mode) => {
    const problems: string[] = [];
    for (const comment of [
      { kind: "commentOnRange", block: 0, first: 0, last: 1 },
      { kind: "commentOnBlock", block: 0 },
    ] as const)
      for (const last of [
        { kind: "splitBlock", block: 0, before: 1 },
        { kind: "formatRange", block: 0, first: 1, last: 2 },
        { kind: "replaceInBlock", block: 0, first: 1, last: 1 },
      ] as const)
        problems.push(
          ...(await batchAgainstOneAtATime({
            generated: [
              comment,
              { kind: "replaceInBlock", block: 0, first: 0, last: 0 },
              last,
            ],
            mode,
          })),
        );
    expect(problems).toEqual([]);
  });
});

describe("a split before words replaced at the end of a commented block", () => {
  test.each(MODES)("applies as one at a time would (%s)", async (mode) => {
    const problems: string[] = [];
    for (const last of [
      { kind: "splitBlock", block: 0, before: 2 },
      { kind: "formatRange", block: 0, first: 0, last: 1 },
      { kind: "replaceInBlock", block: 0, first: 1, last: 1 },
    ] as const)
      problems.push(
        ...(await batchAgainstOneAtATime({
          generated: [
            { kind: "commentOnBlock", block: 0 },
            { kind: "replaceInBlock", block: 0, first: 2, last: 3 },
            last,
          ],
          mode,
        })),
      );
    expect(problems).toEqual([]);
  });
});

describe("a last block replaced after its tracked deletion", () => {
  test("joins the words before it once accepted, as separate calls", async () => {
    const from = await freshReviewer();
    const blockId = from.snapshot().blocks.at(-1)?.id ?? "";
    const { problems, batch, result } = againstReplay({
      from,
      mode: "tracked-changes",
      operations: [
        { id: "delete", type: "deleteBlock", blockId },
        { id: "replace", type: "replaceBlock", blockId, text: "whole" },
      ],
    });
    expect(problems).toEqual([]);
    expect(result.skipped).toEqual([]);
    batch.acceptAll();
    expect(blockTexts(batch).at(-1)).toBe(`${blockText(BLOCK_COUNT - 2)}whole`);
  });
});

describe("words after a split whose first half the batch deletes", () => {
  test.each(MODES)("are found where they stand (%s)", async (mode) => {
    const problems: string[] = [];
    for (const last of [
      { kind: "replaceInBlock", block: 0, first: 1, last: 1 },
      { kind: "replaceInBlock", block: 0, first: 2, last: 3 },
      { kind: "replaceInBlock", block: 0, first: 0, last: 0 },
      { kind: "splitBlock", block: 0, before: 2 },
    ] as const)
      problems.push(
        ...(await batchAgainstOneAtATime({
          generated: [
            { kind: "splitBlock", block: 0, before: 1 },
            { kind: "deleteBlock", block: 0 },
            last,
          ],
          mode,
        })),
      );
    expect(problems).toEqual([]);
  });
});

describe("a random batch with distinct paragraph-property patches", () => {
  test(
    "applies each patch as one at a time would",
    async () => {
      await assertProperty(
        fc.asyncProperty(
          fc.array(fc.tuple(operationArbitrary, paragraphPatchArbitrary), {
            minLength: 2,
            maxLength: 7,
          }),
          fc.record({
            block: fc.nat({ max: BLOCK_COUNT - 1 }),
            properties: fc.uniqueArray(paragraphPatchArbitrary, {
              minLength: 2,
              maxLength: 2,
              selector: (patch) => JSON.stringify(patch),
            }),
          }),
          fc.constantFrom(...MODES),
          async (generated, sameBlock, mode) => {
            const varied = generated.map(([operation, properties]) =>
              operation.kind === "setBlockParagraphProperties"
                ? { ...operation, properties }
                : operation,
            );
            expect(
              await batchAgainstOneAtATime({ generated: varied, mode }),
            ).toEqual([]);
            const ties = sameBlock.properties.map((properties) => ({
              kind: "setBlockParagraphProperties" as const,
              block: sameBlock.block,
              properties,
            }));
            expect(
              await batchAgainstOneAtATime({ generated: ties, mode }),
            ).toEqual([]);
            // Applied directly, each patch lands and the later one wins.
            const reviewer = await freshReviewer();
            const blocks = reviewer.snapshot().blocks.map(({ id }) => id);
            const operations = ties.flatMap((operation, index) => {
              const resolved = materialize(reviewer, blocks, operation, index);
              return resolved === null ? [] : [resolved];
            });
            expect(operations).toHaveLength(2);
            const result = apply(reviewer, "direct", operations);
            for (const { reason } of result.skipped)
              expect(reason).toBe("noopOperation");
            const written = Object.assign({}, ...sameBlock.properties);
            const { alignment } = written;
            if (alignment !== undefined)
              expect(
                shownDoc(reviewer).child(sameBlock.block).attrs["alignment"],
              ).toBe(alignment);
          },
        ),
        {
          numRuns: 150,
          id: "applies each patch as one at a time would",
        },
      );
    },
    propertyTestTimeout(300_000),
  );
});

describe("a merge retracting an inserted break before the last paragraph the batch deletes", () => {
  // A's break is a pending insertion, so merging A into B joins them at once,
  // and the joined paragraph precedes C, the last one, which the batch
  // deletes.
  const lastIndex = BLOCK_COUNT - 1;
  type Origin = "split" | "inserted";
  type Extra = "none" | "mergedProperties" | "propertiesOnB";
  type AlignedA = "direct" | "tracked";
  type Alignment = NonNullable<ParagraphFormatting["alignment"]>;
  const ORIGINS: readonly Origin[] = ["split", "inserted"];
  const EXTRAS: readonly Extra[] = [
    "none",
    "mergedProperties",
    "propertiesOnB",
  ];
  const ALIGNED_A: readonly AlignedA[] = ["direct", "tracked"];
  const ALIGNMENTS: readonly (readonly Alignment[])[] = [
    ["left", "right", "center", "both"],
    ["center", "center", "center", "center"],
    ["both", "left", "right", "center"],
  ];

  type Setup = { session: FolioDocxReviewer; a: string; b: string; c: string };

  /**
   * Initial alignments applied directly, then A's break added in `mode`, and
   * A given an alignment of its own (tracked only when `alignedA` says so).
   */
  const prepare = async (
    mode: Mode,
    origin: Origin,
    alignedA: AlignedA,
    alignments: readonly Alignment[],
  ): Promise<Setup> => {
    const session = await freshReviewer();
    const initial = session.snapshot().blocks;
    apply(
      session,
      "direct",
      alignments.map((alignment, index) => ({
        id: `initial-${String(index)}`,
        type: "setBlockParagraphProperties" as const,
        blockId: initial[index]?.id ?? "",
        properties: { alignment },
      })),
    );
    const blockId = initial[lastIndex - 1]?.id ?? "";
    const offset = `${token(lastIndex - 1, 0)} ${token(lastIndex - 1, 1)}`
      .length;
    const prior = apply(session, mode, [
      origin === "split"
        ? { id: "split", type: "splitBlock", blockId, offset, separator: " " }
        : {
            id: "insert",
            type: "insertBeforeBlock",
            blockId,
            text: "Added words.",
          },
    ]);
    expect(prior.skipped).toEqual([]);
    const blocks = session.snapshot().blocks;
    const a = blocks[lastIndex - 1]?.id ?? "";
    const aligned = apply(session, alignedA === "tracked" ? mode : "direct", [
      {
        id: "a",
        type: "setBlockParagraphProperties",
        blockId: a,
        properties: { alignment: "distribute" },
      },
    ]);
    expect(aligned.skipped).toEqual([]);
    return {
      session,
      a,
      b: blocks[lastIndex]?.id ?? "",
      c: blocks[lastIndex + 1]?.id ?? "",
    };
  };

  const batchOf = (
    extra: Extra,
    { a, b, c }: Setup,
  ): FolioDocumentOperation[] => [
    {
      id: "merge",
      type: "mergeBlockWithNext",
      blockId: a,
      separator: " ",
      ...(extra === "mergedProperties" && {
        mergedParagraphProperties: { alignment: "right" },
      }),
    },
    { id: "delete", type: "deleteBlock", blockId: c },
    ...(extra === "propertiesOnB"
      ? [
          {
            id: "b",
            type: "setBlockParagraphProperties" as const,
            blockId: b,
            properties: { alignment: "left" as const },
          },
        ]
      : []),
  ];

  for (const origin of ORIGINS)
    for (const alignedA of ALIGNED_A)
      for (const extra of EXTRAS)
        test(`as one at a time, accepted as direct, rejected as before (${origin}, A aligned ${alignedA}, ${extra})`, async () => {
          const found: string[] = [];
          const runIn = async (
            mode: Mode,
            alignments: readonly Alignment[],
          ) => {
            const setup = await prepare(mode, origin, alignedA, alignments);
            const { problems, batch, result } = againstReplay({
              from: setup.session,
              mode,
              operations: batchOf(extra, setup),
            });
            found.push(
              ...problems.map(
                (problem) => `${mode} ${alignments.join()}: ${problem}`,
              ),
            );
            expect(result.applied.length).toBeGreaterThan(0);
            return {
              applied: result.applied.map(({ id }) => id).toSorted(),
              accepted: resolvedPresentation(batch, "accept"),
            };
          };
          for (const alignments of ALIGNMENTS) {
            const direct = await runIn("direct", alignments);
            const tracked = await runIn("tracked-changes", alignments);
            // Section 4: a pending revision may refuse a later operation
            // tracked, so only batches that applied alike compare.
            if (direct.applied.join() === tracked.applied.join())
              expect(tracked.accepted).toEqual(direct.accepted);
          }
          expect(found).toEqual([]);
        });
});

describe("properties, a removal and an insertion on one block", () => {
  const PERMUTATIONS = [
    [0, 1, 2],
    [0, 2, 1],
    [1, 0, 2],
    [1, 2, 0],
    [2, 0, 1],
    [2, 1, 0],
  ] as const;
  const classOf = (block: number) =>
    [
      [
        {
          kind: "setBlockParagraphProperties",
          block,
          properties: { alignment: "center" },
        },
        { kind: "mergeBlockWithNext", block: block - 1 },
        { kind: "insertAfterBlock", block },
      ],
      [
        {
          kind: "setBlockParagraphProperties",
          block,
          properties: { alignment: "center" },
        },
        { kind: "deleteBlock", block },
        { kind: "insertAfterBlock", block },
      ],
    ] as const satisfies readonly (readonly GeneratedOperation[])[];
  const cases = Array.from({ length: BLOCK_COUNT - 1 }, (_, index) => index + 1)
    .flatMap(classOf)
    .flatMap((trio) =>
      PERMUTATIONS.map((order) =>
        order.flatMap((index) => trio.at(index) ?? []),
      ),
    );

  test.each(MODES)(
    "equals its operations one at a time in the order listed (%s)",
    async (mode) => {
      const problems: string[] = [];
      for (const generated of cases) {
        problems.push(...(await batchAgainstOneAtATime({ generated, mode })));
      }
      expect(problems).toEqual([]);
    },
    240_000,
  );

  /**
   * What the contract refuses of a trio. The properties name a paragraph the
   * deletion before them took out, or marked as going. A tracked deletion of
   * the last paragraph marks the break before it instead.
   */
  const refusals = (generated: readonly GeneratedOperation[]) => {
    const at = (kind: GeneratedOperation["kind"]) =>
      generated.findIndex((operation) => operation.kind === kind);
    const [deletion, properties, insertion] = [
      at("deleteBlock"),
      at("setBlockParagraphProperties"),
      at("insertAfterBlock"),
    ];
    // A block put after the last paragraph first makes it an inner one.
    const last =
      generated.at(0)?.block === BLOCK_COUNT - 1 && deletion < insertion;
    const late = deletion >= 0 && deletion < properties;
    const refused = late ? ["setBlockParagraphProperties"] : [];
    return {
      direct: refused,
      tracked: last ? [] : refused,
      // Tracked, the insertion copies the paragraph the deletion left
      // standing, with its new properties; applied directly, the one before.
      copiesDeleted:
        !last && deletion >= 0 && properties < deletion && deletion < insertion,
    };
  };

  test("refuses what the contract refuses, and accepts tracked to the direct result", async () => {
    const run = async (
      mode: Mode,
      generated: readonly GeneratedOperation[],
    ) => {
      const session = await freshReviewer();
      const blockIds = session.snapshot().blocks.map((block) => block.id);
      const operations = generated.flatMap((operation, index) => {
        const materialized = materialize(session, blockIds, operation, index);
        return materialized === null ? [] : [materialized];
      });
      const { applied } = apply(session, mode, operations);
      if (mode !== "direct") session.acceptAll();
      const appliedIds = new Set(applied.map(({ id }) => id));
      return {
        refused: generated.flatMap((operation, index) =>
          appliedIds.has(`op${String(index)}`) ? [] : [operation.kind],
        ),
        presentation: JSON.stringify(reviewerPresentation(session)),
      };
    };
    const problems: string[] = [];
    for (const generated of cases) {
      const direct = await run("direct", generated);
      const tracked = await run("tracked-changes", generated);
      const label = JSON.stringify(generated);
      const expected = refusals(generated);
      if (
        JSON.stringify(direct.refused) !== JSON.stringify(expected.direct) ||
        JSON.stringify(tracked.refused) !== JSON.stringify(expected.tracked)
      )
        problems.push(
          `${label}: refused directly ${JSON.stringify(direct.refused)}, tracked ${JSON.stringify(tracked.refused)}; expected ${JSON.stringify(expected)}`,
        );
      if (direct.refused.join() !== tracked.refused.join()) continue;
      const same = tracked.presentation === direct.presentation;
      if (same === expected.copiesDeleted)
        problems.push(
          `${label}: direct ${direct.presentation}, tracked and accepted ${tracked.presentation}`,
        );
    }
    expect(problems).toEqual([]);
  }, 240_000);
});
