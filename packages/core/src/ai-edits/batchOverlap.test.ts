/**
 * Operations of one batch all address the document as it was read. The
 * applier runs them from the end of the document backwards, which keeps
 * disjoint targets valid; two operations on the same target are not disjoint.
 * The batch refuses the later of two operations whose targets conflict
 * (`overlappingOperation`) and applies the rest exactly as they would apply
 * one at a time — so no operation ever edits a block it did not name.
 *
 * The oracle applies the operations the batch applied, each in a batch of its
 * own and re-resolved against the document as it then stands, in the same
 * canonical order the batch uses. Equal-gap insertions retain input order.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";
import type { Node as PMNode } from "prosemirror-model";
import type { EditorState } from "prosemirror-state";

import { sequentialGroups } from "../../../../test/consumer-scenarios/support/batch-replay-order.ts";
import type { Row } from "../../../../test/consumer-scenarios/support/oracle.ts";
import { namedProperty } from "../../../../test/property-symptoms";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  blockTexts,
  openReviewer,
  OperationSession,
  paragraphsDocx,
  reopened,
  reopenedAccepted,
  reviewerSessionState,
  textRun,
} from "../__tests__/operationBatchDocuments";
import { resolveAllChangesInHeadlessState } from "../__tests__/reference-editor/comments";
import { resolveStateStory } from "../__tests__/reference-editor/markupViewProjection";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationResult,
} from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown";
import { paragraphPropertiesSnapshot } from "../prosemirror/commands/propertyChangeScope";
import type { ParagraphFormatting } from "../types/document";
import type { FolioDocxReviewer } from "./headless";
import { paragraphRetirementOf } from "./paragraphIdentity";
import { createFolioAITextRangeHandle } from "./snapshot";
import type {
  FolioAIBlockParagraphProperties,
  FolioAIEditSnapshot,
} from "./types";

setDefaultTimeout(propertyTestTimeout(60_000));

type Mode = "direct" | "tracked-changes";
const MODES: readonly Mode[] = ["direct", "tracked-changes"];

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
): FolioDocumentOperationResult =>
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations,
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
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
    "is refused and never edits the next paragraph (%s, saved and reopened)",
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

      expect(result.applied.map(({ id }) => id)).toEqual(["replace"]);
      const message =
        'operation "replace", earlier in this batch, already claims its target.';
      expect(result.skipped).toEqual([
        { id: "delete", reason: "overlappingOperation", message },
      ]);
      expect(result.issues).toEqual([
        {
          operationId: "delete",
          operationIndex: 1,
          path: "$.operations[1]",
          code: "overlappingOperation",
          retryable: true,
          recovery: "refreshDocument",
          message,
        },
      ]);
      const final =
        mode === "direct"
          ? await reopened(reviewer)
          : await reopenedAccepted(reviewer);
      expect(blockTexts(final)).toEqual([
        "First beta gamma.",
        "Second clause.",
        "Third clause.",
      ]);
    },
  );

  test.each(MODES)(
    "refuses the later one whichever comes first (%s)",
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

      expect(result.skipped).toEqual([
        {
          id: "replace",
          reason: "overlappingOperation",
          message:
            'operation "delete", earlier in this batch, already claims its target.',
        },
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

/** Reasons a generated batch may skip an operation for, besides a conflict. */
const INCIDENTAL_SKIPS: ReadonlySet<string> = new Set([
  "noopOperation",
  "pendingParagraphPropertyChange",
  "pendingRunPropertyChange",
  "unsupportedBlock",
]);

let tokenDocument: Promise<EditorState> | undefined;
/** The token paragraphs, parsed once; every batch starts from the same state. */
const freshSession = async (): Promise<OperationSession> => {
  tokenDocument ??= paragraphsDocx(
    Array.from({ length: BLOCK_COUNT }, (_, block) => [
      textRun(blockText(block)),
    ]),
  ).then(reviewerSessionState);
  return new OperationSession(await tokenDocument);
};

/**
 * Apply `generated` as one batch, then the applied ones one at a time; both
 * must leave the same document, and a block no operation names must keep its
 * text. Returns what went wrong, if anything, naming the batch.
 */
type BatchAgainstOneAtATimeOptions = {
  generated: readonly GeneratedOperation[];
  mode: Mode;
  alignments?: readonly ParagraphFormatting["alignment"][];
};

const batchAgainstOneAtATime = async ({
  generated,
  mode,
  alignments,
}: BatchAgainstOneAtATimeOptions): Promise<string[]> => {
  const problems: string[] = [];
  const report = (problem: string) => {
    problems.push(`${mode} ${JSON.stringify(generated)}: ${problem}`);
  };
  const initializedSession = async () => {
    const session = await freshSession();
    if (!alignments) return session;
    const blocks = session.snapshot().blocks;
    const operations = alignments.flatMap((alignment, index) => {
      const block = blocks.at(index);
      if (!block || alignment === undefined) return [];
      return [
        {
          id: `initial-${index}`,
          type: "setBlockParagraphProperties" as const,
          blockId: block.id,
          properties: { alignment },
        },
      ];
    });
    session.apply("direct", operations);
    return session;
  };
  const batch = await initializedSession();
  const originalParagraphs = paragraphProjection(batch.state.doc);
  const blockIds = batch.snapshot().blocks.map((block) => block.id);
  const operations = generated.flatMap((operation, index) => {
    const materialized = materialize(batch, blockIds, operation, index);
    return materialized === null ? [] : [materialized];
  });
  if (operations.length !== generated.length) {
    report(
      "a generated operation did not resolve against the document it was made for",
    );
    return problems;
  }
  const result = batch.apply(mode, operations);
  if (mode === "tracked-changes") {
    expect(
      paragraphProjection(resolveStateStory(batch.state, "reject").resolved),
    ).toEqual(originalParagraphs);
  }
  for (const skipped of result.skipped) {
    const { id, reason } = skipped;
    if (reason === "pendingParagraphMarkDeletion") {
      const operation = operations.find((candidate) => candidate.id === id);
      expect(operation?.type).toBe("setBlockParagraphProperties");
      if (operation?.type !== "setBlockParagraphProperties") continue;
      const anchor = batch.snapshot().anchors[operation.blockId];
      expect(anchor).toBeDefined();
      const mark: unknown =
        anchor && batch.state.doc.nodeAt(anchor.from)?.attrs["pPrMark"];
      expect(mark).toMatchObject({ kind: "del" });
      expect(skipped.canonicalRefusal).toBeUndefined();
      expect(
        result.issues.find((issue) => issue.operationId === id),
      ).toMatchObject({
        code: reason,
        retryable: false,
        recovery: "resolveTrackedChange",
      });
      continue;
    }
    if (reason !== "overlappingOperation" && !INCIDENTAL_SKIPS.has(reason)) {
      report(`${id} skipped as ${reason}`);
    }
  }
  const appliedIds = new Set(result.applied.map(({ id }) => id));
  const applied = generated.flatMap((operation, index) =>
    appliedIds.has(`op${String(index)}`) ? [{ operation, index }] : [],
  );

  // Tracked, a batch deleting every paragraph gives the emptied last one the
  // first one's properties, so that accepting reads as the direct edit does.
  // Deleted one at a time, no batch sees the whole run: a property write on
  // either end is compared with the direct edit instead.
  const deletesEveryBlock = Array.from(
    { length: BLOCK_COUNT },
    (_, block) => block,
  ).every((block) =>
    applied.some(
      ({ operation }) =>
        operation.kind === "deleteBlock" && operation.block === block,
    ),
  );
  const writesProperties = applied.some(
    ({ operation }) => operation.kind === "setBlockParagraphProperties",
  );
  if (mode === "tracked-changes" && deletesEveryBlock && writesProperties) {
    const direct = await initializedSession();
    const directOperations = applied.flatMap(({ operation, index }) => {
      const materialized = materialize(direct, blockIds, operation, index);
      return materialized === null ? [] : [materialized];
    });
    // Applied directly the last paragraph goes into the one before, so its
    // write can be refused there; the edits are then not the same edit.
    if (direct.apply("direct", directOperations).skipped.length > 0) {
      return problems;
    }
    batch.acceptAll();
    const accepted = JSON.stringify(batch.presentation({ withAnchors: false }));
    const edited = JSON.stringify(direct.presentation({ withAnchors: false }));
    if (accepted !== edited) {
      report(`accepting left ${accepted}, the direct edit left ${edited}`);
    }
    return problems;
  }

  const oracle = await initializedSession();
  // One at a time, a caller names a paragraph an earlier direct join retired
  // by the id of the paragraph it joined into, as that join reported it.
  const joinedInto = new Map<string, string>();
  const standingId = (id: string): string => {
    let current = id;
    for (let step = 0; step < joinedInto.size; step++) {
      const next = joinedInto.get(current);
      if (next === undefined) break;
      current = next;
    }
    return current;
  };
  const materializeAll = (
    entries: readonly { operation: GeneratedOperation; index: number }[],
  ) =>
    entries.flatMap(({ operation, index }) => {
      const materialized = materialize(
        oracle,
        blockIds.map(standingId),
        operation,
        index,
      );
      if (materialized === null) {
        report(`op${String(index)} no longer resolves one at a time`);
        return [];
      }
      return [materialized];
    });
  const applyAlone = (operationsToApply: FolioDocumentOperation[]) => {
    if (operationsToApply.length === 0) {
      return;
    }
    // An operation the ones before it already carried out has nothing left
    // to do; the documents are compared below either way.
    const alone = oracle.apply(mode, operationsToApply);
    for (const { paragraphIdentity } of alone.applied) {
      const retirement =
        paragraphIdentity && paragraphRetirementOf(paragraphIdentity);
      if (retirement)
        joinedInto.set(retirement.retiredBlockId, retirement.blockId);
    }
    for (const { id, reason } of alone.skipped) {
      if (reason !== "noopOperation") {
        report(`${id} skipped one at a time as ${reason}`);
      }
    }
  };
  const initialOperations = materializeAll(applied);
  const entriesById = new Map(
    applied.map((entry) => [`op${String(entry.index)}`, entry]),
  );
  const replayRows: Row[] = blockIds.map((id, index) => ({
    id,
    text: blockText(index),
    kind: "paragraph",
  }));
  for (const group of sequentialGroups({
    applied: initialOperations,
    preRows: replayRows,
    mode,
  })) {
    const entries = group.flatMap((operation) => {
      const entry = entriesById.get(operation.id);
      if (!entry) throw new Error(`No generated operation for ${operation.id}`);
      return [entry];
    });
    applyAlone(materializeAll(entries));
  }

  // A comment's reference anchor is placed after its range, where a second
  // comment on the same text may or may not cover it depending on which came
  // first; anchors are left out, the comments' ranges are compared.
  const compareDocuments = (stage: string) => {
    const batchDocument = JSON.stringify(
      batch.presentation({ withAnchors: false }),
    );
    const oracleDocument = JSON.stringify(
      oracle.presentation({ withAnchors: false }),
    );
    if (batchDocument !== oracleDocument) {
      report(
        `${stage}, the batch left ${batchDocument}, one at a time left ${oracleDocument}`,
      );
    }
  };
  // A tracked batch that adds a paragraph after the story's last one gives it
  // the story's last paragraph mark; one at a time, the insertion has
  // already moved that mark before the deletion of the old last paragraph
  // could claim it. The redlines differ by design; what they accept to does
  // not.
  const lastBlock = BLOCK_COUNT - 1;
  const rotatesFinalBreak =
    mode !== "direct" &&
    applied.some(
      ({ operation }) =>
        operation.kind === "insertAfterBlock" && operation.block === lastBlock,
    ) &&
    applied.some(
      ({ operation }) =>
        operation.kind === "deleteBlock" && operation.block === lastBlock,
    );
  // The redline itself first: the same revisions on the same text.
  if (!rotatesFinalBreak) {
    compareDocuments("as applied");
  }

  const named = new Set(
    generated.flatMap((operation) =>
      operation.kind === "mergeBlockWithNext"
        ? [operation.block, operation.block + 1]
        : [operation.block],
    ),
  );
  // A merge into a block the batch deletes joins across it, into the block
  // after it — and across every deleted block that follows, to the first one
  // the batch keeps — in either mode, as one at a time.
  const deletes = (block: number) =>
    applied.some(
      ({ operation }) =>
        operation.kind === "deleteBlock" && operation.block === block,
    );
  for (const { operation } of applied) {
    if (operation.kind !== "mergeBlockWithNext") {
      continue;
    }
    for (let joined = operation.block + 1; deletes(joined); joined++) {
      named.add(joined + 1);
    }
  }
  // Tracked, deleting the story's last paragraph removes the break before it
  // instead (that paragraph ends nothing), so once accepted the words of the
  // last paragraph the batch keeps end in the deleted one's paragraph, whose
  // mark is the one that stays: that paragraph goes by the deleted one's id.
  // Applied directly, the deleted last paragraph joins the paragraph before
  // it, the one whose mark stays being the deleted one's: the nearest
  // paragraph the batch keeps goes by its id, unless a paragraph the batch
  // inserts after that one ends the story instead.
  const lastIndex = BLOCK_COUNT - 1;
  if (deletes(lastIndex) && !rotatesFinalBreak) {
    let kept = lastIndex - 1;
    while (kept >= 0 && deletes(kept)) kept--;
    const insertedAfterKept = applied.some(
      ({ operation }) =>
        (operation.kind === "insertAfterBlock" &&
          operation.block >= kept &&
          operation.block <= lastIndex) ||
        (operation.kind === "insertBeforeBlock" &&
          operation.block > kept &&
          operation.block <= lastIndex),
    );
    if (kept >= 0 && (mode !== "direct" || !insertedAfterKept)) named.add(kept);
  }
  if (mode !== "direct") {
    const acceptedPreview = paragraphProjection(
      resolveStateStory(batch.state, "accept").resolved,
    );
    // Both redlines accept, and to the same document.
    const accepts = (session: OperationSession, whose: string): boolean => {
      try {
        session.acceptAll();
        return true;
      } catch (error) {
        report(
          `${whose} redline cannot be accepted: ${String(error).slice(0, 120)}`,
        );
        return false;
      }
    };
    if (accepts(oracle, "the one-at-a-time") && accepts(batch, "the batch's")) {
      expect(paragraphProjection(batch.state.doc)).toEqual(acceptedPreview);
      compareDocuments("accepted");
    }
  }
  const finalBlocks = batch.snapshot().blocks;
  // Asserts that the blocks no operation names keep their ids through
  // accepting; `named` covers the ones a join leaves under another id.
  // oxlint-disable-next-line folio-held-block-ids/reread-after-resolution -- the held ids are the claim under test
  for (const [block, blockId] of blockIds.entries()) {
    const text = finalBlocks.find(
      (candidate) => candidate.id === blockId,
    )?.text;
    if (!named.has(block) && text !== blockText(block)) {
      report(
        `block ${String(block)}, which no operation names, now reads ${String(text)}`,
      );
    }
  }
  return problems;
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

  test("refuses the paragraph properties once the insertion follows the deletion", async () => {
    const session = await freshSession();
    const blockId = session.snapshot().blocks[last]?.id ?? "";
    const result = session.apply("tracked-changes", [
      { id: "delete", type: "deleteBlock", blockId },
      { id: "insert", type: "insertAfterBlock", blockId, text: "Added." },
      {
        id: "center",
        type: "setBlockParagraphProperties",
        blockId,
        properties: { alignment: "center" },
      },
    ]);
    expect(result.skipped).toEqual([
      {
        id: "center",
        reason: "overlappingOperation",
        message:
          'operation "delete", earlier in this batch, already claims its target.',
      },
    ]);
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
    const session = await freshSession();
    const blocks = session.snapshot().blocks;
    const result = session.apply("direct", [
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

  test("tracked, a merge into deletions that run to the end writes no separator", async () => {
    const session = await freshSession();
    const blocks = session.snapshot().blocks;
    const result = session.apply("tracked-changes", [
      { id: "delete", type: "deleteBlock", blockId: blocks[last]?.id ?? "" },
      {
        id: "merge",
        type: "mergeBlockWithNext",
        blockId: blocks[last - 1]?.id ?? "",
        separator: " ",
      },
    ]);
    expect(result.skipped).toEqual([]);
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
  const centre = (session: OperationSession, mode: Mode, blockId: string) =>
    session.apply(mode, [
      {
        id: "center",
        type: "setBlockParagraphProperties",
        blockId,
        properties: { alignment: "center" },
      },
    ]);
  const start = async (centred: Centred) => {
    const session = await freshSession();
    if (centred === "before the edits") {
      centre(session, "direct", session.snapshot().blocks[last]?.id ?? "");
    }
    return session;
  };
  const run = async (mode: Mode, centred: Centred) => {
    const session = await start(centred);
    const lastId = session.snapshot().blocks[last]?.id ?? "";
    session.apply(mode, [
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
    const result = session.apply(mode, [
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
      expect(tracked.presentation({ withAnchors: false })).toEqual(
        direct.presentation({ withAnchors: false }),
      );
    },
  );

  test.each(CENTRED)(
    "rejects to the document it started from (last paragraph centred: %s)",
    async (centred) => {
      const original = await start(centred);
      const tracked = await run("tracked-changes", centred);
      tracked.state = resolveAllChangesInHeadlessState(tracked.state, "reject");
      expect(tracked.presentation({ withAnchors: false })).toEqual(
        original.presentation({ withAnchors: false }),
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
  test.each(MODES)(
    "land in the order the batch names them (%s)",
    async (mode) => {
      const session = await freshSession();
      const ids = session.snapshot().blocks.map(({ id }) => id);
      const [before, deleted] = ids;
      if (before === undefined || deleted === undefined)
        throw new TypeError("The fixture needs two blocks");
      const result = session.apply(mode, [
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
      const texts = paragraphProjection(
        resolveStateStory(session.state, "accept").resolved,
      ).map(({ text }) => text);
      expect(texts.slice(1, 3)).toEqual(["first", "second"]);
    },
  );
});

describe("a block added after the last paragraph, which a merge joins and the batch deletes", () => {
  test("rejects to the document and accepts with the merge's properties", async () => {
    const session = await freshSession();
    const original = paragraphProjection(session.state.doc);
    const ids = session.snapshot().blocks.map(({ id }) => id);
    const merged = ids.at(-2);
    const last = ids.at(-1);
    if (merged === undefined || last === undefined)
      throw new TypeError("The fixture needs two blocks");
    const result = session.apply("tracked-changes", [
      { id: "add", type: "insertAfterBlock", blockId: last, text: "added" },
      {
        id: "merge",
        type: "mergeBlockWithNext",
        blockId: merged,
        separator: " ",
        mergedParagraphProperties: { alignment: "center" },
      },
      { id: "delete", type: "deleteBlock", blockId: last },
    ]);
    expect(result.skipped).toEqual([]);
    expect(
      paragraphProjection(resolveStateStory(session.state, "reject").resolved),
    ).toEqual(original);
    const accepted = paragraphProjection(
      resolveStateStory(session.state, "accept").resolved,
    ).at(-1);
    expect(accepted?.text.endsWith(" added")).toBe(true);
    expect(accepted?.properties.alignment).toBe("center");
  });
});

describe("two paragraph-property operations on one block", () => {
  test.each(MODES)(
    "refuse the later one and keep the earlier one's values (%s)",
    async (mode) => {
      const session = await freshSession();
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
      const result = session.apply(mode, [
        align("center", "center"),
        align("right", "right"),
      ]);
      expect(result.applied.map(({ id }) => id)).toEqual(["center"]);
      expect(result.skipped).toEqual([
        {
          id: "right",
          reason: "overlappingOperation",
          message:
            'operation "center", earlier in this batch, already claims its target.',
        },
      ]);
      expect(session.state.doc.child(1).attrs["alignment"]).toBe("center");
    },
  );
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
  // The edit runs ahead of the blocks put before its paragraph when the batch
  // lists it after them, wherever it lists a block put after the one above.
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

  test.each(MODES)("replays as the batch in every order (%s)", async (mode) => {
    const problems: string[] = [];
    for (const set of [
      operations,
      [...operations.slice(1), { kind: "deleteBlock", block: 1 } as const],
    ])
      for (const generated of ordersOf(set))
        problems.push(...(await batchAgainstOneAtATime({ generated, mode })));
    expect(problems).toEqual([]);
  });

  test.each(MODES)(
    "matches the canonical session in every order (%s)",
    async (mode) => {
      const bytes = await paragraphsDocx(
        Array.from({ length: BLOCK_COUNT }, (_, block) => [
          textRun(blockText(block)),
        ]),
      );
      for (const generated of ordersOf(operations)) {
        const session = await freshSession();
        const reviewer = await openReviewer(bytes);
        const batchFor = (snapshot: FolioAIEditSnapshot) =>
          generated.flatMap((operation, index) => {
            const resolved = materialize(
              { snapshot: () => snapshot },
              snapshot.blocks.map(({ id }) => id),
              operation,
              index,
            );
            return resolved === null ? [] : [resolved];
          });
        for (const { skipped } of [
          session.apply(mode, batchFor(session.snapshot())),
          apply(reviewer, mode, batchFor(reviewer.snapshot())),
        ])
          expect(skipped).toEqual([]);
        const rows = reviewer
          .toDocument()
          .package.document.content.flatMap((block) =>
            block.type === "paragraph"
              ? [block.formatting?.alignment ?? null]
              : [],
          );
        expect(
          session
            .presentation({ withAnchors: false })
            .map(({ alignment }) => alignment),
        ).toEqual(rows);
        expect(session.snapshot().blocks.map(({ text }) => text)).toEqual(
          reviewer.snapshot().blocks.map(({ text }) => text),
        );
      }
    },
  );
});

describe("a random batch with distinct paragraph-property patches", () => {
  test(
    "applies accepted patches in planner order against an independent replay",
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
            const batch = await freshSession();
            const blocks = batch.snapshot().blocks.map(({ id }) => id);
            const operations = ties.flatMap((operation, index) => {
              const resolved = materialize(batch, blocks, operation, index);
              return resolved === null ? [] : [resolved];
            });
            expect(operations).toHaveLength(2);
            const result = batch.apply(mode, operations);
            expect(result.applied.map(({ id }) => id)).toEqual(["op0"]);
            expect(
              result.skipped.map(({ id, reason }) => ({ id, reason })),
            ).toEqual([{ id: "op1", reason: "overlappingOperation" }]);
            const expected = await freshSession();
            const first = ties.at(0);
            if (first === undefined)
              throw new TypeError("Generated tie requires its first patch");
            const expectedOperation = materialize(
              expected,
              expected.snapshot().blocks.map(({ id }) => id),
              first,
              0,
            );
            if (expectedOperation === null)
              throw new TypeError("Generated first patch must resolve");
            expected.apply("direct", [expectedOperation]);
            expect(
              paragraphProjection(
                resolveStateStory(batch.state, "accept").resolved,
              ),
            ).toEqual(paragraphProjection(expected.state.doc));
          },
        ),
        {
          numRuns: 150,
          id: "applies accepted patches in planner order against an independent replay",
        },
      );
    },
    propertyTestTimeout(300_000),
  );
});

describe("a merge retracting an inserted break before the last paragraph the batch deletes", () => {
  // A's break is a pending insertion, so merging A into B joins them at once,
  // and the joined paragraph precedes C, the last one, which the batch
  // deletes. One at a time the deletion runs first, so C is the paragraph the
  // merge leaves: it takes the merge's properties, and retiring the break
  // before it must not replay the paragraph's earlier ones over them.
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

  type Setup = { session: OperationSession; a: string; b: string; c: string };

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
    const session = await freshSession();
    const initial = session.snapshot().blocks;
    session.apply(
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
    const prior = session.apply(mode, [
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
    const aligned = session.apply(alignedA === "tracked" ? mode : "direct", [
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

  const view = (session: OperationSession) =>
    session
      .presentation({ withAnchors: false })
      .map(({ text, alignment, mark, spans }) =>
        JSON.stringify({ text, alignment, mark, spans: spans.length }),
      )
      .join(" / ");
  const rejectedView = (session: OperationSession) =>
    view(
      new OperationSession(
        resolveAllChangesInHeadlessState(session.state, "reject"),
      ),
    );

  for (const origin of ORIGINS) {
    for (const alignedA of ALIGNED_A) {
      for (const extra of EXTRAS) {
        test(`as one at a time, accepted as direct, rejected as before (${origin}, A aligned ${alignedA}, ${extra})`, async () => {
          const problems: string[] = [];
          for (const alignments of ALIGNMENTS) {
            const label = `${JSON.stringify(alignments)}`;
            const batch = await prepare(
              "tracked-changes",
              origin,
              alignedA,
              alignments,
            );
            const before = rejectedView(batch.session);
            const originalParagraphs = paragraphProjection(
              resolveStateStory(batch.session.state, "reject").resolved,
            );
            const result = batch.session.apply(
              "tracked-changes",
              batchOf(extra, batch),
            );
            const appliedIds = new Set(result.applied.map(({ id }) => id));
            // One at a time, from the end of the document backwards, tracked and direct.
            const oracle = await prepare(
              "tracked-changes",
              origin,
              alignedA,
              alignments,
            );
            const direct = await prepare(
              "direct",
              origin,
              alignedA,
              alignments,
            );
            for (const [mode, setup] of [
              ["tracked-changes", oracle],
              ["direct", direct],
            ] as const) {
              const operations = batchOf(extra, setup);
              // The tracked merge preserves B's identity; replay only the
              // operations the batch accepted.
              for (const id of ["b", "delete", "merge"]) {
                const operation = operations.find(
                  (candidate) => candidate.id === id,
                );
                if (!operation || !appliedIds.has(id)) continue;
                const alone = setup.session.apply(mode, [operation]);
                if (alone.skipped.length > 0) {
                  problems.push(
                    `${label}: ${mode}, ${id} alone skipped as ${alone.skipped[0]?.reason ?? ""}`,
                  );
                }
              }
            }
            // The final deletion precedes this merge, even when its property
            // carry is deferred until batch finalization. Different B/C
            // alignments occupy C's slot; the old standalone merge appended a
            // second receipt there. Equal B/C alignments allocate no receipt.
            const deletionOccupiesSurvivor =
              alignments.at(-2) !== alignments.at(-1);
            const refused =
              extra === "mergedProperties" &&
              (alignedA === "tracked" || deletionOccupiesSurvivor)
                ? ["merge"]
                : [];
            if (
              extra === "mergedProperties" &&
              alignedA === "direct" &&
              deletionOccupiesSurvivor
            ) {
              const sequential = await prepare(
                "tracked-changes",
                origin,
                alignedA,
                alignments,
              );
              const operations = batchOf(extra, sequential);
              const deletion = operations.find(({ id }) => id === "delete");
              const merge = operations.find(({ id }) => id === "merge");
              if (!deletion || !merge)
                throw new TypeError(
                  "The merge-capacity fixture lost its operations.",
                );
              expect(
                sequential.session.apply("tracked-changes", [deletion]).skipped,
              ).toEqual([]);
              let survivorReceipts = 0;
              sequential.session.state.doc.descendants((node) => {
                if (node.attrs["paraId"] !== sequential.c) return;
                const changes: unknown = node.attrs["_propertyChanges"];
                survivorReceipts = Array.isArray(changes) ? changes.length : 0;
              });
              // Positive control: this is the occupied writer, not just a
              // differing alignment that the retirement never actually carries.
              expect(survivorReceipts).toBe(1);
              const beforeMerge = sequential.session.state.doc.toJSON();
              expect(
                sequential.session.apply("tracked-changes", [merge]).skipped,
              ).toEqual([
                { id: "merge", reason: "pendingParagraphPropertyChange" },
              ]);
              expect(sequential.session.state.doc.toJSON()).toEqual(
                beforeMerge,
              );
            }
            expect(result.skipped.map(({ id }) => id).toSorted()).toEqual(
              refused,
            );
            if (view(batch.session) !== view(oracle.session)) {
              problems.push(
                `${label}: as applied ${view(batch.session)} vs ${view(oracle.session)}`,
              );
            }
            if (rejectedView(batch.session) !== before) {
              problems.push(
                `${label}: rejected ${rejectedView(batch.session)} vs ${before}`,
              );
            }
            expect(
              paragraphProjection(
                resolveStateStory(batch.session.state, "reject").resolved,
              ),
            ).toEqual(originalParagraphs);
            const acceptedPreview = paragraphProjection(
              resolveStateStory(batch.session.state, "accept").resolved,
            );
            batch.session.acceptAll();
            expect(paragraphProjection(batch.session.state.doc)).toEqual(
              acceptedPreview,
            );
            oracle.session.acceptAll();
            if (view(batch.session) !== view(oracle.session)) {
              problems.push(
                `${label}: accepted ${view(batch.session)} vs ${view(oracle.session)}`,
              );
            }
            if (view(batch.session) !== view(direct.session)) {
              problems.push(
                `${label}: accepted ${view(batch.session)} vs direct ${view(direct.session)}`,
              );
            }
          }
          expect(problems).toEqual([]);
        });
      }
    }
  }
});

// The batch contract: a batch equals its operations applied one at a time
// with every operation that addresses a block before the one that removes it.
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
    "leaves what its operations one at a time leave, addressing first (%s)",
    async (mode) => {
      const problems: string[] = [];
      for (const generated of cases) {
        problems.push(...(await batchAgainstOneAtATime({ generated, mode })));
      }
      expect(problems).toEqual([]);
    },
    240_000,
  );

  // Deleting the story's last paragraph meets the last-paragraph refusals:
  // a format of the paragraph conflicts with a deletion that runs it into
  // the one before, applied directly or tracked through the retired break,
  // and both modes leave the same document. The operations each mode
  // refuses there are pinned, so a change to either refusal shows here.
  const LAST_PARAGRAPH_REFUSALS: Record<
    string,
    { direct: string[]; tracked: string[] }
  > = {
    "setBlockParagraphProperties,deleteBlock,insertAfterBlock": {
      direct: ["deleteBlock"],
      tracked: ["deleteBlock"],
    },
    "setBlockParagraphProperties,insertAfterBlock,deleteBlock": {
      direct: ["deleteBlock"],
      tracked: ["deleteBlock"],
    },
    "deleteBlock,setBlockParagraphProperties,insertAfterBlock": {
      direct: ["setBlockParagraphProperties"],
      tracked: ["setBlockParagraphProperties"],
    },
    "deleteBlock,insertAfterBlock,setBlockParagraphProperties": {
      direct: ["setBlockParagraphProperties"],
      tracked: ["setBlockParagraphProperties"],
    },
    "insertAfterBlock,setBlockParagraphProperties,deleteBlock": {
      direct: ["deleteBlock"],
      tracked: ["deleteBlock"],
    },
    "insertAfterBlock,deleteBlock,setBlockParagraphProperties": {
      direct: ["setBlockParagraphProperties"],
      tracked: ["setBlockParagraphProperties"],
    },
  };

  const deletesLastParagraph = (generated: readonly GeneratedOperation[]) =>
    generated.some(
      (operation) =>
        operation.kind === "deleteBlock" && operation.block === BLOCK_COUNT - 1,
    );

  test("accepts tracked to what the batch leaves applied directly", async () => {
    const run = async (
      mode: Mode,
      generated: readonly GeneratedOperation[],
    ) => {
      const session = await freshSession();
      const blockIds = session.snapshot().blocks.map((block) => block.id);
      const operations = generated.flatMap((operation, index) => {
        const materialized = materialize(session, blockIds, operation, index);
        return materialized === null ? [] : [materialized];
      });
      const { applied } = session.apply(mode, operations);
      if (mode !== "direct") session.acceptAll();
      const appliedIds = new Set(applied.map(({ id }) => id));
      return {
        refused: generated.flatMap((operation, index) =>
          appliedIds.has(`op${String(index)}`) ? [] : [operation.kind],
        ),
        presentation: JSON.stringify(
          session.presentation({ withAnchors: false }),
        ),
      };
    };
    const problems: string[] = [];
    for (const generated of cases) {
      const direct = await run("direct", generated);
      const tracked = await run("tracked-changes", generated);
      const label = JSON.stringify(generated);
      if (tracked.presentation !== direct.presentation) {
        problems.push(
          `${label}: direct ${direct.presentation}, tracked and accepted ${tracked.presentation}`,
        );
      }
      if (!deletesLastParagraph(generated)) {
        if (direct.refused.length > 0 || tracked.refused.length > 0) {
          problems.push(
            `${label}: refused directly ${JSON.stringify(direct.refused)}, tracked ${JSON.stringify(tracked.refused)}`,
          );
        }
        continue;
      }
      const pinned = LAST_PARAGRAPH_REFUSALS[
        generated.map(({ kind }) => kind).join(",")
      ] ?? { direct: [], tracked: [] };
      if (
        JSON.stringify(direct.refused) !== JSON.stringify(pinned.direct) ||
        JSON.stringify(tracked.refused) !== JSON.stringify(pinned.tracked)
      ) {
        problems.push(
          `${label}: refused directly ${JSON.stringify(direct.refused)}, tracked ${JSON.stringify(tracked.refused)}; pinned ${JSON.stringify(pinned)}`,
        );
      }
    }
    expect(problems).toEqual([]);
  }, 240_000);
});
