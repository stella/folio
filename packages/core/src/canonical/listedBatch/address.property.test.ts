/**
 * Two-sided property tests for `BatchAddressTranslator`:
 *
 * Every snapshot character is a unique Private Use Area code point, and every
 * inserted character is a disjoint PUA code point, so ground truth for ranges
 * and points is read directly from the live document. Every probe is checked
 * in both directions (no false hits AND no false misses), and every status
 * must occur in at least 10% of probes.
 */
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  applyBatch,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  idKey,
  INHERIT_RUN_PROPS,
  OBJECT_REPLACEMENT_CHARACTER,
  OP_STORIES,
  paragraphLength,
  paragraphLogicalText,
  type RevisionStamp,
  SPLIT_HALVES,
  storyBody,
  storyParagraphs,
} from "@stll/docx-core/ops";

import { checkCoverageSample } from "../../../../../test/property-coverage";
import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  BlockContent,
  Document,
  Paragraph,
  Table,
} from "../../types/document";
import { BatchAddressTranslator } from "./address";

const para = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content:
    text.length === 0
      ? []
      : [{ type: "run", content: [{ type: "text", text }] }],
});

const makeTable = (
  cellIds: readonly string[],
  cellTexts: readonly string[],
): Table => ({
  type: "table",
  rows: [
    {
      type: "tableRow",
      cells: cellIds.map((id, i) => ({
        type: "tableCell",
        content: [para(id, cellTexts[i] ?? "")],
      })),
    },
  ],
});

const makeDoc = (content: BlockContent[]): Document => ({
  package: {
    document: { content },
  },
});

const REVISION: RevisionStamp = {
  id: 1,
  author: "Tester",
  date: "2026-12-23T00:00:00Z",
};

const uniqueText = (startCode: number, length: number): string =>
  Array.from({ length }, (_, i) => String.fromCodePoint(startCode + i)).join(
    "",
  );

const allParagraphTexts = (
  document: Document,
): { id: string; text: string }[] => {
  const body = storyBody(document, OP_STORIES.MAIN);
  if (body === undefined) return [];
  return storyParagraphs(body).flatMap(({ paragraph }) =>
    paragraph.paraId === undefined
      ? []
      : [{ id: paragraph.paraId, text: paragraphLogicalText(paragraph) }],
  );
};

const findUniqueInLive = (
  liveParagraphs: readonly { id: string; text: string }[],
  needle: string,
): { blockId: string; offset: number } | undefined => {
  for (const p of liveParagraphs) {
    const at = p.text.indexOf(needle);
    if (at >= 0) return { blockId: p.id, offset: at };
  }
  return undefined;
};

/**
 * Where the words of `slice` stand: a comment set inside them puts its
 * reference between them, and the range holds and covers it.
 */
const findRangeInLive = (
  liveParagraphs: readonly { id: string; text: string }[],
  slice: string,
): { blockId: string; start: number; end: number } | undefined => {
  for (const { id, text } of liveParagraphs) {
    const start = text.indexOf(slice.slice(0, 1));
    const end = text.indexOf(slice.slice(-1)) + 1;
    if (
      start >= 0 &&
      text.slice(start, end).replaceAll(OBJECT_REPLACEMENT_CHARACTER, "") ===
        slice
    )
      return { blockId: id, start, end };
  }
  return undefined;
};

type StepSpec =
  | {
      kind: "insertText";
      targetIdx: number;
      offsetRatio: number;
      len: number;
      tracked: boolean;
    }
  | {
      kind: "deleteRange";
      targetIdx: number;
      fromRatio: number;
      toRatio: number;
      tracked: boolean;
    }
  | { kind: "split"; targetIdx: number; offsetRatio: number }
  | { kind: "join"; targetIdx: number; tracked: boolean }
  | { kind: "deleteBlock"; targetIdx: number; tracked: boolean }
  | {
      kind: "insertBlocks";
      targetIdx: number;
      side: "before" | "after";
      table: boolean;
    }
  | { kind: "insertTable"; targetIdx: number; side: "before" | "after" }
  | {
      kind: "formatRange";
      targetIdx: number;
      fromRatio: number;
      toRatio: number;
    }
  | { kind: "tableProps"; tablePropKind: "cell" | "row" | "table" }
  | { kind: "comment"; targetIdx: number; fromRatio: number; toRatio: number };

const stepArb: fc.Arbitrary<StepSpec> = fc.oneof(
  {
    weight: 3,
    arbitrary: fc.record({
      kind: fc.constant("insertText" as const),
      targetIdx: fc.integer({ min: 0, max: 12 }),
      offsetRatio: fc.double({ min: 0, max: 1, noNaN: true }),
      len: fc.integer({ min: 1, max: 4 }),
      tracked: fc.boolean(),
    }),
  },
  {
    weight: 6,
    arbitrary: fc.record({
      kind: fc.constant("deleteRange" as const),
      targetIdx: fc.integer({ min: 0, max: 12 }),
      fromRatio: fc.double({ min: 0, max: 1, noNaN: true }),
      toRatio: fc.double({ min: 0, max: 1, noNaN: true }),
      tracked: fc.constantFrom(false, false, false, true),
    }),
  },
  {
    weight: 3,
    arbitrary: fc.record({
      kind: fc.constant("split" as const),
      targetIdx: fc.integer({ min: 0, max: 12 }),
      offsetRatio: fc.double({ min: 0, max: 1, noNaN: true }),
    }),
  },
  {
    weight: 3,
    arbitrary: fc.record({
      kind: fc.constant("join" as const),
      targetIdx: fc.integer({ min: 0, max: 12 }),
      tracked: fc.boolean(),
    }),
  },
  {
    weight: 12,
    arbitrary: fc.record({
      kind: fc.constant("deleteBlock" as const),
      targetIdx: fc.integer({ min: 0, max: 12 }),
      tracked: fc.constantFrom(false, false, false, true),
    }),
  },
  {
    weight: 3,
    arbitrary: fc.record({
      kind: fc.constant("insertBlocks" as const),
      targetIdx: fc.integer({ min: 0, max: 12 }),
      side: fc.constantFrom("before" as const, "after" as const),
      table: fc.boolean(),
    }),
  },
  {
    weight: 2,
    arbitrary: fc.record({
      kind: fc.constant("insertTable" as const),
      targetIdx: fc.integer({ min: 0, max: 12 }),
      side: fc.constantFrom("before" as const, "after" as const),
    }),
  },
  {
    weight: 2,
    arbitrary: fc.record({
      kind: fc.constant("formatRange" as const),
      targetIdx: fc.integer({ min: 0, max: 12 }),
      fromRatio: fc.double({ min: 0, max: 1, noNaN: true }),
      toRatio: fc.double({ min: 0, max: 1, noNaN: true }),
    }),
  },
  {
    weight: 2,
    arbitrary: fc.record({
      kind: fc.constant("tableProps" as const),
      tablePropKind: fc.constantFrom(
        "cell" as const,
        "row" as const,
        "table" as const,
      ),
    }),
  },
  {
    weight: 2,
    arbitrary: fc.record({
      kind: fc.constant("comment" as const),
      targetIdx: fc.integer({ min: 0, max: 12 }),
      fromRatio: fc.double({ min: 0, max: 1, noNaN: true }),
      toRatio: fc.double({ min: 0, max: 1, noNaN: true }),
    }),
  },
);

/** A comment on the first character of the range asked for. */
const COMMENT_ON_FIRST_CHARACTER: [
  steps: StepSpec[],
  probeIdx: 0 | 1 | 2 | 3 | 4 | 5,
  rawStart: number,
  rawEnd: number,
] = [[{ kind: "comment", targetIdx: 5, fromRatio: 0, toRatio: 0.2 }], 5, 0, 2];

/** Deleting a commented paragraph retires its comment beside the one before. */
const DELETE_COMMENTED_PARAGRAPH: typeof COMMENT_ON_FIRST_CHARACTER = [
  [
    { kind: "comment", targetIdx: 1, fromRatio: 0, toRatio: 0.2 },
    { kind: "deleteBlock", targetIdx: 1, tracked: false },
  ],
  0,
  0,
  1,
];

describe("BatchAddressTranslator two-sided properties", () => {
  test(
    "ranges, points, and blocks match live-document ground truth in both directions",
    () => {
      const noCounts = () => ({
        rangeCounts: { ok: 0, removedContent: 0 },
        pointCounts: { ok: 0, missingBlock: 0, removedContent: 0 },
        blockCounts: { ok: 0, missingBlock: 0 },
      });
      const probed = ({
        rangeCounts,
        pointCounts,
        blockCounts,
      }: ReturnType<typeof noCounts>) =>
        fc.property(
          fc.array(stepArb, { minLength: 1, maxLength: 10 }),
          fc.constantFrom(0, 1, 4, 5, 0, 1, 4, 5, 2, 3),
          fc.integer({ min: 0, max: 5 }),
          fc.integer({ min: 1, max: 6 }),
          (steps, probeIdx, rawStart, rawEnd) => {
            // Snapshot: P0, P1, Table(E0, E1), P2, P3
            const snapshotIds = [
              "0000000A",
              "0000000B",
              "000000E0",
              "000000E1",
              "0000000C",
              "0000000D",
            ];
            let snapCode = 0xe000;
            const snapshotTexts = snapshotIds.map(() => {
              const s = uniqueText(snapCode, 6);
              snapCode += 6;
              return s;
            });
            const snapshot = makeDoc([
              para(snapshotIds[0]!, snapshotTexts[0]!),
              para(snapshotIds[1]!, snapshotTexts[1]!),
              makeTable(
                [snapshotIds[2]!, snapshotIds[3]!],
                [snapshotTexts[2]!, snapshotTexts[3]!],
              ),
              para(snapshotIds[4]!, snapshotTexts[4]!),
              para(snapshotIds[5]!, snapshotTexts[5]!),
            ]);

            const probeId = snapshotIds[probeIdx]!;
            const probeText = snapshotTexts[probeIdx]!;
            const start = Math.min(rawStart, probeText.length - 1);
            const end = Math.max(start + 1, Math.min(rawEnd, probeText.length));
            const expectedSlice = probeText.slice(start, end);

            const translator = BatchAddressTranslator.fromDocument(
              snapshot,
              OP_STORIES.MAIN,
            );
            let current = snapshot;
            let nextId = 0x100;
            let nextRev = 10;
            let nextComment = 1;
            let insCode = 0xf000;
            const freshText = (len: number) => {
              const s = uniqueText(insCode, len);
              insCode += len;
              return s;
            };
            const freshId = () =>
              (nextId++).toString(16).toUpperCase().padStart(8, "0");

            // Track ground-truth deleted/retired snapshot blocks.
            const liveIdOfKey = new Map<string, string>(
              snapshotIds.map((id) => [idKey(id), id]),
            );
            const keyOfLiveId = new Map<string, string>(
              snapshotIds.map((id) => [idKey(id), idKey(id)]),
            );
            const deletedKeys = new Set<string>();
            const retiredByJoin = new Set<string>();
            const blockDeletedChars = new Set<string>();

            for (const step of steps) {
              const body = storyBody(current, OP_STORIES.MAIN);
              if (body === undefined) break;
              const topParagraphs = body.content.flatMap((block, contentIdx) =>
                block.type === "paragraph" && block.paraId !== undefined
                  ? [{ paragraph: block, contentIdx }]
                  : [],
              );
              const allParas = storyParagraphs(body);
              if (allParas.length === 0) break;

              let ops: DocumentOp[] = [];
              let paragraphIdentity:
                | {
                    type: "deletedFinalHoldsPrevious";
                    blockId: string;
                    retiredBlockId: string;
                  }
                | undefined;
              let insertedAfterSnapshotId: string | undefined;

              switch (step.kind) {
                case "insertText": {
                  const target =
                    allParas[step.targetIdx % allParas.length]?.paragraph;
                  if (target?.paraId === undefined) continue;
                  const len = paragraphLength(target);
                  const offset = Math.floor(step.offsetRatio * len);
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                      at: {
                        story: OP_STORIES.MAIN,
                        blockId: target.paraId,
                        offset,
                      },
                      text: freshText(step.len),
                      runProps: INHERIT_RUN_PROPS,
                      ...(step.tracked
                        ? { revision: { ...REVISION, id: nextRev++ } }
                        : {}),
                    },
                  ];
                  break;
                }
                case "deleteRange": {
                  const target =
                    allParas[step.targetIdx % allParas.length]?.paragraph;
                  if (target?.paraId === undefined) continue;
                  const len = paragraphLength(target);
                  if (len === 0) continue;
                  const a = Math.floor(step.fromRatio * len);
                  const b = Math.floor(step.toRatio * len);
                  const from = Math.min(a, b);
                  const to = Math.max(a, b);
                  if (from === to) continue;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
                      from: {
                        story: OP_STORIES.MAIN,
                        blockId: target.paraId,
                        offset: from,
                      },
                      to: {
                        story: OP_STORIES.MAIN,
                        blockId: target.paraId,
                        offset: to,
                      },
                      ...(step.tracked
                        ? { revision: { ...REVISION, id: nextRev++ } }
                        : {}),
                    },
                  ];
                  break;
                }
                case "split": {
                  const target =
                    allParas[step.targetIdx % allParas.length]?.paragraph;
                  if (target?.paraId === undefined) continue;
                  const len = paragraphLength(target);
                  const offset = Math.floor(step.offsetRatio * len);
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
                      at: {
                        story: OP_STORIES.MAIN,
                        blockId: target.paraId,
                        offset,
                      },
                      newBlockId: freshId(),
                      newHalf: SPLIT_HALVES.SECOND,
                    },
                  ];
                  break;
                }
                case "join": {
                  if (topParagraphs.length < 2) continue;
                  const idx = step.targetIdx % (topParagraphs.length - 1);
                  const first = topParagraphs[idx]!;
                  const second = topParagraphs[idx + 1]!;
                  if (second.contentIdx !== first.contentIdx + 1) continue;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
                      story: OP_STORIES.MAIN,
                      blockId: first.paragraph.paraId!,
                      nextBlockId: second.paragraph.paraId!,
                      survivor: SPLIT_HALVES.SECOND,
                      ...(step.tracked
                        ? { revision: { ...REVISION, id: nextRev++ } }
                        : {}),
                    },
                  ];
                  break;
                }
                case "deleteBlock": {
                  if (topParagraphs.length <= 1) continue;
                  const idx = step.targetIdx % topParagraphs.length;
                  const target = topParagraphs[idx]!;
                  const targetId = target.paragraph.paraId!;
                  const len = paragraphLength(target.paragraph);
                  if (step.tracked) {
                    ops = [
                      {
                        type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
                        story: OP_STORIES.MAIN,
                        blockIds: [targetId],
                        revision: { ...REVISION, id: nextRev++ },
                      },
                    ];
                  } else if (
                    target.contentIdx === body.content.length - 1 &&
                    idx > 0 &&
                    topParagraphs[idx - 1]!.contentIdx === target.contentIdx - 1
                  ) {
                    const prevId = topParagraphs[idx - 1]!.paragraph.paraId!;
                    ops = [
                      ...(len > 0
                        ? [
                            {
                              type: DOCUMENT_OP_TYPES.DELETE_RANGE,
                              from: {
                                story: OP_STORIES.MAIN,
                                blockId: targetId,
                                offset: 0,
                              },
                              to: {
                                story: OP_STORIES.MAIN,
                                blockId: targetId,
                                offset: len,
                              },
                            } satisfies DocumentOp,
                          ]
                        : []),
                      {
                        type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
                        story: OP_STORIES.MAIN,
                        blockId: prevId,
                        nextBlockId: targetId,
                        survivor: SPLIT_HALVES.SECOND,
                      },
                    ];
                    paragraphIdentity = {
                      type: "deletedFinalHoldsPrevious",
                      blockId: targetId,
                      retiredBlockId: prevId,
                    };
                  } else {
                    ops = [
                      {
                        type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
                        story: OP_STORIES.MAIN,
                        blockIds: [targetId],
                      },
                    ];
                  }
                  break;
                }
                case "insertBlocks": {
                  if (topParagraphs.length === 0) continue;
                  const target =
                    topParagraphs[step.targetIdx % topParagraphs.length]!;
                  const anchorId = target.paragraph.paraId!;
                  const at = { type: step.side, blockId: anchorId };
                  ops = [
                    step.table
                      ? {
                          type: DOCUMENT_OP_TYPES.INSERT_TABLE,
                          story: OP_STORIES.MAIN,
                          at,
                          table: makeTable([freshId()], [freshText(3)]),
                        }
                      : {
                          type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
                          story: OP_STORIES.MAIN,
                          at,
                          blocks: [para(freshId(), freshText(3))],
                        },
                  ];
                  if (step.side === "after") {
                    const snapKey = keyOfLiveId.get(idKey(anchorId));
                    if (snapKey !== undefined)
                      insertedAfterSnapshotId = snapKey;
                  }
                  break;
                }
                case "insertTable": {
                  if (topParagraphs.length === 0) continue;
                  const target =
                    topParagraphs[step.targetIdx % topParagraphs.length]!;
                  const anchorId = target.paragraph.paraId!;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.INSERT_TABLE,
                      story: OP_STORIES.MAIN,
                      at: { type: step.side, blockId: anchorId },
                      table: makeTable([freshId()], [freshText(3)]),
                    },
                  ];
                  if (step.side === "after") {
                    const snapKey = keyOfLiveId.get(idKey(anchorId));
                    if (snapKey !== undefined)
                      insertedAfterSnapshotId = snapKey;
                  }
                  break;
                }
                case "formatRange": {
                  const target =
                    allParas[step.targetIdx % allParas.length]?.paragraph;
                  if (target?.paraId === undefined) continue;
                  const len = paragraphLength(target);
                  if (len === 0) continue;
                  const a = Math.floor(step.fromRatio * len);
                  const b = Math.floor(step.toRatio * len);
                  const from = Math.min(a, b);
                  const to = Math.max(a, b);
                  if (from === to) continue;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
                      from: {
                        story: OP_STORIES.MAIN,
                        blockId: target.paraId,
                        offset: from,
                      },
                      to: {
                        story: OP_STORIES.MAIN,
                        blockId: target.paraId,
                        offset: to,
                      },
                      patch: { bold: true },
                    },
                  ];
                  break;
                }
                case "tableProps": {
                  const cellPara = allParas.find(
                    ({ paragraph }) => paragraph.paraId === "000000E0",
                  )?.paragraph;
                  if (cellPara?.paraId === undefined) continue;
                  if (step.tablePropKind === "cell") {
                    ops = [
                      {
                        type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
                        story: OP_STORIES.MAIN,
                        cells: [
                          {
                            blockId: cellPara.paraId,
                            patch: { shading: { fill: { rgb: "FFFF00" } } },
                          },
                        ],
                      },
                    ];
                  } else if (step.tablePropKind === "row") {
                    ops = [
                      {
                        type: DOCUMENT_OP_TYPES.SET_ROW_PROPS,
                        story: OP_STORIES.MAIN,
                        blockId: cellPara.paraId,
                        patch: { cantSplit: true },
                      },
                    ];
                  } else {
                    ops = [
                      {
                        type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
                        story: OP_STORIES.MAIN,
                        blockId: cellPara.paraId,
                        patch: { justification: "center" },
                      },
                    ];
                  }
                  break;
                }
                case "comment": {
                  const target =
                    allParas[step.targetIdx % allParas.length]?.paragraph;
                  if (target?.paraId === undefined) continue;
                  const len = paragraphLength(target);
                  if (len === 0) continue;
                  const a = Math.floor(step.fromRatio * len);
                  const b = Math.floor(step.toRatio * len);
                  const from = Math.min(a, b);
                  const to = Math.max(a, b);
                  if (from === to) continue;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
                      comment: {
                        id: nextComment++,
                        author: "Tester",
                        date: "2026-12-23T00:00:00Z",
                        done: false,
                        content: [para(freshId(), "note")],
                      },
                      anchor: {
                        kind: "range",
                        from: {
                          story: OP_STORIES.MAIN,
                          blockId: target.paraId,
                          offset: from,
                        },
                        to: {
                          story: OP_STORIES.MAIN,
                          blockId: target.paraId,
                          offset: to,
                        },
                      },
                    },
                  ];
                  break;
                }
              }

              const preStepParagraphs = allParagraphTexts(current);
              const applied = applyBatch(current, ops);
              if (applied.isErr()) continue;
              const before = current;
              current = applied.value.document;

              // Update ground-truth block identity map.
              for (const op of ops) {
                if (
                  op.type === DOCUMENT_OP_TYPES.DELETE_BLOCKS &&
                  op.revision === undefined
                ) {
                  const liveIdsAfter = new Set(
                    allParagraphTexts(current).map(({ id }) => idKey(id)),
                  );
                  for (const id of op.blockIds) {
                    const preText = preStepParagraphs.find(
                      (p) => idKey(p.id) === idKey(id),
                    )?.text;
                    if (!liveIdsAfter.has(idKey(id))) {
                      if (preText !== undefined) {
                        for (const ch of preText) blockDeletedChars.add(ch);
                      }
                      const k = keyOfLiveId.get(idKey(id));
                      if (k !== undefined) {
                        deletedKeys.add(k);
                        liveIdOfKey.delete(k);
                        keyOfLiveId.delete(idKey(id));
                      }
                    }
                  }
                } else if (
                  op.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS &&
                  op.revision === undefined
                ) {
                  if (paragraphIdentity?.type === "deletedFinalHoldsPrevious") {
                    const preText = preStepParagraphs.find(
                      (p) => idKey(p.id) === idKey(op.nextBlockId),
                    )?.text;
                    if (preText !== undefined) {
                      for (const ch of preText) blockDeletedChars.add(ch);
                    }
                    const delK = keyOfLiveId.get(idKey(op.nextBlockId));
                    const prevK = keyOfLiveId.get(idKey(op.blockId));
                    if (delK !== undefined) {
                      deletedKeys.add(delK);
                      liveIdOfKey.delete(delK);
                    }
                    keyOfLiveId.delete(idKey(op.blockId));
                    keyOfLiveId.delete(idKey(op.nextBlockId));
                    if (prevK !== undefined) {
                      liveIdOfKey.set(prevK, op.nextBlockId);
                      keyOfLiveId.set(idKey(op.nextBlockId), prevK);
                    }
                  } else {
                    const retiredId =
                      op.survivor === SPLIT_HALVES.FIRST
                        ? op.nextBlockId
                        : op.blockId;
                    const k = keyOfLiveId.get(idKey(retiredId));
                    if (k !== undefined) {
                      retiredByJoin.add(k);
                      liveIdOfKey.delete(k);
                      keyOfLiveId.delete(idKey(retiredId));
                    }
                  }
                }
              }

              translator.record({
                ops,
                // As the batch runner records a step.
                before,
                after: current,
                ...(insertedAfterSnapshotId === undefined
                  ? {}
                  : { insertedAfterSnapshotId }),
                ...(paragraphIdentity === undefined
                  ? {}
                  : { paragraphIdentity }),
              });

              const liveParagraphs = allParagraphTexts(current);

              // 1. Two-sided range check.
              const actualRange = translator.translateRange(
                probeId,
                start,
                end,
              );
              const foundRange = findRangeInLive(liveParagraphs, expectedSlice);
              if (foundRange !== undefined) {
                rangeCounts.ok += 1;
                expect(actualRange).toEqual({
                  status: "ok",
                  address: foundRange,
                });
              } else {
                rangeCounts.removedContent += 1;
                expect(actualRange).toEqual({ status: "removedContent" });
              }

              // 2. Two-sided point check (at `start`).
              const actualPoint = translator.translatePoint(probeId, start);
              const rightChar = probeText[start]!;
              const foundRight = findUniqueInLive(liveParagraphs, rightChar);
              if (foundRight !== undefined) {
                pointCounts.ok += 1;
                expect(actualPoint).toEqual({
                  status: "ok",
                  address: {
                    blockId: foundRight.blockId,
                    offset: foundRight.offset,
                  },
                });
              } else if (blockDeletedChars.has(rightChar)) {
                pointCounts.missingBlock += 1;
                expect(actualPoint).toEqual({ status: "missingBlock" });
              } else if (start > 0) {
                const leftChar = probeText[start - 1]!;
                const foundLeft = findUniqueInLive(liveParagraphs, leftChar);
                if (foundLeft !== undefined) {
                  // Left char still stands, right char deleted (deletion started at `start`).
                  pointCounts.ok += 1;
                  expect(actualPoint.status).toBe("ok");
                } else {
                  pointCounts.removedContent += 1;
                  expect(actualPoint).toEqual({ status: "removedContent" });
                }
              }

              // 3. Two-sided block check.
              const actualBlock = translator.translateBlock(probeId);
              const expectedLiveId = liveIdOfKey.get(idKey(probeId));
              if (expectedLiveId !== undefined) {
                blockCounts.ok += 1;
                expect(actualBlock).toEqual({
                  status: "ok",
                  address: { blockId: expectedLiveId },
                });
              } else {
                blockCounts.missingBlock += 1;
                expect(actualBlock).toEqual({ status: "missingBlock" });
              }
            }
          },
        );
      fc.assert(
        probed(noCounts()),
        propertyConfig({
          numRuns: 200,
          examples: [COMMENT_ON_FIRST_CHARACTER, DELETE_COMMENTED_PARAGRAPH],
        }),
      );

      // What the draw reaches is checked on a fixed sample, not on the draw.
      const reached = noCounts();
      checkCoverageSample(probed(reached), 200);

      // Every status must be meaningfully exercised (>= 10%).
      const totalRange =
        reached.rangeCounts.ok + reached.rangeCounts.removedContent;
      expect(reached.rangeCounts.ok / totalRange).toBeGreaterThanOrEqual(0.1);
      expect(
        reached.rangeCounts.removedContent / totalRange,
      ).toBeGreaterThanOrEqual(0.1);

      const totalBlock =
        reached.blockCounts.ok + reached.blockCounts.missingBlock;
      expect(reached.blockCounts.ok / totalBlock).toBeGreaterThanOrEqual(0.1);
      expect(
        reached.blockCounts.missingBlock / totalBlock,
      ).toBeGreaterThanOrEqual(0.1);

      const totalPoint =
        reached.pointCounts.ok +
        reached.pointCounts.missingBlock +
        reached.pointCounts.removedContent;
      expect(reached.pointCounts.ok / totalPoint).toBeGreaterThanOrEqual(0.1);
      expect(
        reached.pointCounts.missingBlock / totalPoint,
      ).toBeGreaterThanOrEqual(0.1);
    },
    propertyTestTimeout(20_000),
  );

  test("gaps track tables as blocks: delete Q after table lands after table, and insertTable after B keeps listed order", () => {
    // [P, Table(E0), Q, R] so Q is removable (not container-final after a table)
    const snapshot = makeDoc([
      para("00000001", "Alpha"),
      makeTable(["000000E0"], ["Cell"]),
      para("00000002", "Omega"),
      para("00000003", "Tail"),
    ]);
    const translator = BatchAddressTranslator.fromDocument(
      snapshot,
      OP_STORIES.MAIN,
    );
    // Delete Q directly -> hole is right after Table(E0), NOT after P!
    const delQ: DocumentOp[] = [
      {
        type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
        story: OP_STORIES.MAIN,
        blockIds: ["00000002"],
      },
    ];
    const afterDel = applyBatch(snapshot, delQ).unwrap();
    translator.record({ ops: delQ, effects: afterDel.effects });
    const gap = translator.translateGap("00000002", "after");
    expect(gap).toEqual({
      status: "ok",
      address: { side: "after", blockId: "000000E0", target: "table" },
    });

    // Now insertTable after P, then insertAfterBlock(P) -> must land AFTER the inserted table!
    const insTable: DocumentOp[] = [
      {
        type: DOCUMENT_OP_TYPES.INSERT_TABLE,
        story: OP_STORIES.MAIN,
        at: { type: "after", blockId: "00000001" },
        table: makeTable(["000000E1"], ["NewCell"]),
      },
    ];
    const afterTable = applyBatch(afterDel.document, insTable).unwrap();
    translator.record({
      ops: insTable,
      effects: afterTable.effects,
      insertedAfterSnapshotId: "00000001",
    });
    const gapAfterP = translator.translateGap("00000001", "after");
    expect(gapAfterP).toEqual({
      status: "ok",
      address: { side: "after", blockId: "000000E1", target: "table" },
    });
  });

  test("DELETE_BLOCKS at end of a list moves previous paragraph onto the final id (single and multi-block)", () => {
    const snapshot = makeDoc([
      para("0000000A", "Alpha"),
      para("0000000B", "Bravo"),
      para("0000000C", "Charlie"),
      para("0000000D", "Delta"),
    ]);
    const translator = BatchAddressTranslator.fromDocument(
      snapshot,
      OP_STORIES.MAIN,
    );
    const delEnd: DocumentOp[] = [
      {
        type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
        story: OP_STORIES.MAIN,
        blockIds: ["0000000C", "0000000D"],
      },
    ];
    const after = applyBatch(snapshot, delEnd).unwrap();
    translator.record({ ops: delEnd, before: snapshot });

    // B's words now live under D's id; C and D are deleted.
    expect(translator.translateBlock("0000000B")).toEqual({
      status: "ok",
      address: { blockId: "0000000D" },
    });
    expect(translator.translateBlock("0000000C")).toEqual({
      status: "missingBlock",
    });
    expect(translator.translateBlock("0000000D")).toEqual({
      status: "missingBlock",
    });
    expect(translator.translatePoint("0000000C", 2)).toEqual({
      status: "missingBlock",
    });
    expect(translator.translatePoint("0000000D", 2)).toEqual({
      status: "missingBlock",
    });
    expect(translator.translateRange("0000000B", 1, 4)).toEqual({
      status: "ok",
      address: { blockId: "0000000D", start: 1, end: 4 },
    });
    const liveD = allParagraphTexts(after.document).find(
      ({ id }) => id === "0000000D",
    );
    expect(liveD?.text.slice(1, 4)).toBe("rav");
  });

  test(
    "generated gaps match the batch rule for gaps across tables at both ends, cells, and block content controls",
    () => {
      type GapStep =
        | { kind: "deletePara"; targetIdx: number }
        | { kind: "insertAfter"; targetIdx: number; table: boolean }
        | { kind: "insertBefore"; targetIdx: number; table: boolean }
        | { kind: "split"; targetIdx: number }
        | { kind: "join"; targetIdx: number };

      const gapStepArb: fc.Arbitrary<GapStep> = fc.oneof(
        fc.record({
          kind: fc.constant("deletePara" as const),
          targetIdx: fc.integer({ min: 0, max: 10 }),
        }),
        fc.record({
          kind: fc.constant("insertAfter" as const),
          targetIdx: fc.integer({ min: 0, max: 10 }),
          table: fc.boolean(),
        }),
        fc.record({
          kind: fc.constant("insertBefore" as const),
          targetIdx: fc.integer({ min: 0, max: 10 }),
          table: fc.boolean(),
        }),
        fc.record({
          kind: fc.constant("split" as const),
          targetIdx: fc.integer({ min: 0, max: 10 }),
        }),
        fc.record({
          kind: fc.constant("join" as const),
          targetIdx: fc.integer({ min: 0, max: 10 }),
        }),
      );

      fc.assert(
        fc.property(
          fc.array(gapStepArb, { minLength: 1, maxLength: 6 }),
          fc.constantFrom("before" as const, "after" as const),
          fc.integer({ min: 0, max: 4 }),
          (steps, side, probeIdx) => {
            // [Table(E0), P0, Sdt([W1, W2]), P1, Table(E1), P2]
            const probeIds = [
              "0000000A",
              "0000000B",
              "0000000C",
              "000000E0",
              "000000E1",
            ];
            const snapshot = makeDoc([
              makeTable(["000000E0"], ["TopCell"]),
              para("0000000A", "Alpha one"),
              {
                type: "blockSdt",
                properties: { sdtType: "richText", id: 1 },
                content: [
                  para("000000F1", "Inside one"),
                  para("000000F2", "Inside two"),
                ],
              },
              para("0000000B", "Beta two"),
              makeTable(["000000E1"], ["BotCell"]),
              para("0000000C", "Closing"),
            ]);
            const translator = BatchAddressTranslator.fromDocument(
              snapshot,
              OP_STORIES.MAIN,
            );
            let current = snapshot;
            let nextId = 0x200;
            const freshId = () =>
              (nextId++).toString(16).toUpperCase().padStart(8, "0");

            for (const step of steps) {
              const body = storyBody(current, OP_STORIES.MAIN);
              if (body === undefined) break;
              const topParas = body.content.flatMap((b, i) =>
                b.type === "paragraph" && b.paraId !== undefined
                  ? [{ p: b, i }]
                  : [],
              );
              if (topParas.length === 0) break;
              const pick = topParas[step.targetIdx % topParas.length]!;
              let ops: DocumentOp[] = [];
              let insertedAfterSnapshotId: string | undefined;
              switch (step.kind) {
                case "deletePara":
                  if (topParas.length <= 1) continue;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
                      story: OP_STORIES.MAIN,
                      blockIds: [pick.p.paraId!],
                    },
                  ];
                  break;
                case "insertAfter":
                case "insertBefore": {
                  const atSide =
                    step.kind === "insertAfter" ? "after" : "before";
                  ops = step.table
                    ? [
                        {
                          type: DOCUMENT_OP_TYPES.INSERT_TABLE,
                          story: OP_STORIES.MAIN,
                          at: { type: atSide, blockId: pick.p.paraId! },
                          table: makeTable([freshId()], ["New"]),
                        },
                      ]
                    : [
                        {
                          type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
                          story: OP_STORIES.MAIN,
                          at: { type: atSide, blockId: pick.p.paraId! },
                          blocks: [para(freshId(), "Added")],
                        },
                      ];
                  if (atSide === "after")
                    insertedAfterSnapshotId = pick.p.paraId!;
                  break;
                }
                case "split": {
                  const len = paragraphLength(pick.p);
                  if (len < 2) continue;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
                      at: {
                        story: OP_STORIES.MAIN,
                        blockId: pick.p.paraId!,
                        offset: 2,
                      },
                      newBlockId: freshId(),
                      newHalf: SPLIT_HALVES.SECOND,
                    },
                  ];
                  break;
                }
                case "join": {
                  const next = body.content[pick.i + 1];
                  if (next?.type !== "paragraph" || next.paraId === undefined)
                    continue;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
                      story: OP_STORIES.MAIN,
                      blockId: pick.p.paraId!,
                      nextBlockId: next.paraId,
                      survivor: SPLIT_HALVES.SECOND,
                    },
                  ];
                  break;
                }
              }
              const applied = applyBatch(current, ops);
              if (applied.isErr()) continue;
              const before = current;
              current = applied.value.document;
              translator.record({
                ops,
                before,
                ...(insertedAfterSnapshotId === undefined
                  ? {}
                  : { insertedAfterSnapshotId }),
              });

              // Verify every gap resolves to a standing block in the live document,
              // and that inserting at that live gap is accepted by applyBatch.
              const probe = probeIds[probeIdx]!;
              const gap = translator.translateGap(probe, side);
              expect(gap.status).toBe("ok");
              if (gap.status === "ok") {
                const liveParas = allParagraphTexts(current);
                expect(
                  liveParas.some(
                    ({ id }) => idKey(id) === idKey(gap.address.blockId),
                  ),
                ).toBe(true);
                const probeAt =
                  gap.address.target === "table"
                    ? ({
                        type:
                          gap.address.side === "after"
                            ? "afterTable"
                            : "beforeTable",
                        blockId: gap.address.blockId,
                      } as const)
                    : ({
                        type: gap.address.side,
                        blockId: gap.address.blockId,
                      } as const);
                const testIns = applyBatch(current, [
                  {
                    type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
                    story: OP_STORIES.MAIN,
                    at: probeAt,
                    blocks: [para(freshId(), "Probe")],
                  },
                ]);
                expect(testIns.isOk()).toBe(true);
              }
            }
          },
        ),
        propertyConfig({ numRuns: 100 }),
      );
    },
    propertyTestTimeout(15_000),
  );

  test("two inserts after one anchor with a delete between stay in listed order", () => {
    const snapshot = makeDoc([
      para("0000000A", "Alpha"),
      para("0000000B", "Bravo"),
    ]);
    const translator = BatchAddressTranslator.fromDocument(
      snapshot,
      OP_STORIES.MAIN,
    );
    const ins1: DocumentOp[] = [
      {
        type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
        story: OP_STORIES.MAIN,
        at: { type: "after", blockId: "0000000A" },
        blocks: [para("000000F1", "First")],
      },
    ];
    let doc = applyBatch(snapshot, ins1).unwrap().document;
    translator.record({ ops: ins1, insertedAfterSnapshotId: "0000000A" });

    // Delete A; F1 still stands, so a second insertAfterBlock(A) must land after F1.
    const delA: DocumentOp[] = [
      {
        type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
        story: OP_STORIES.MAIN,
        blockIds: ["0000000A"],
      },
    ];
    doc = applyBatch(doc, delA).unwrap().document;
    translator.record({ ops: delA });
    expect(translator.translateGap("0000000A", "after")).toEqual({
      status: "ok",
      address: { side: "after", blockId: "000000F1", target: "paragraph" },
    });
  });

  test("chained final deletions redirect snapshot A through B to live C", () => {
    const snapshot = makeDoc([
      para("0000000A", "Alpha"),
      para("0000000B", "Bravo"),
      para("0000000C", "Charlie"),
    ]);
    const translator = BatchAddressTranslator.fromDocument(
      snapshot,
      OP_STORIES.MAIN,
    );
    // Delete final C -> B takes live id C.
    const delC: DocumentOp[] = [
      {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: { story: OP_STORIES.MAIN, blockId: "0000000C", offset: 0 },
        to: { story: OP_STORIES.MAIN, blockId: "0000000C", offset: 7 },
      },
      {
        type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
        story: OP_STORIES.MAIN,
        blockId: "0000000B",
        nextBlockId: "0000000C",
        survivor: SPLIT_HALVES.SECOND,
      },
    ];
    const afterC = applyBatch(snapshot, delC).unwrap();
    translator.record({
      ops: delC,
      effects: afterC.effects,
      paragraphIdentity: {
        type: "deletedFinalHoldsPrevious",
        blockId: "0000000C",
        retiredBlockId: "0000000B",
      },
    });
    // Now delete snapshot B (which lives at live id C, still final) -> A takes live id C!
    const delB: DocumentOp[] = [
      {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: { story: OP_STORIES.MAIN, blockId: "0000000C", offset: 0 },
        to: { story: OP_STORIES.MAIN, blockId: "0000000C", offset: 5 },
      },
      {
        type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
        story: OP_STORIES.MAIN,
        blockId: "0000000A",
        nextBlockId: "0000000C",
        survivor: SPLIT_HALVES.SECOND,
      },
    ];
    const afterB = applyBatch(afterC.document, delB).unwrap();
    translator.record({
      ops: delB,
      effects: afterB.effects,
      paragraphIdentity: {
        type: "deletedFinalHoldsPrevious",
        blockId: "0000000C",
        retiredBlockId: "0000000A",
      },
    });
    expect(translator.translateBlock("0000000A")).toEqual({
      status: "ok",
      address: { blockId: "0000000C" },
    });
    expect(translator.translateBlock("0000000B")).toEqual({
      status: "missingBlock",
    });
    expect(translator.translateBlock("0000000C")).toEqual({
      status: "missingBlock",
    });
    expect(translator.translatePoint("0000000C", 2)).toEqual({
      status: "missingBlock",
    });
    expect(translator.translatePoint("0000000B", 2)).toEqual({
      status: "missingBlock",
    });
    expect(translator.translateRange("0000000A", 1, 4)).toEqual({
      status: "ok",
      address: { blockId: "0000000C", start: 1, end: 4 },
    });
  });

  test("reconcileRemovedParagraphs handles deletedFinalHoldsPrevious when multiple paragraphs are removed in one step", () => {
    const doc = makeDoc([
      para("0000000A", "Alpha"),
      para("0000000B", "Bravo"),
      para("0000000C", "Charlie"),
    ]);
    const translator = BatchAddressTranslator.fromDocument(
      doc,
      OP_STORIES.MAIN,
    );
    // Simulate a retraction step that removes both B (extra retracted block)
    // and renames A -> C under `deletedFinalHoldsPrevious` (C is gone, A now
    // carries live id C).
    translator.record({
      ops: [
        {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: [1],
          decision: "reject",
        },
      ],
      hasLiveParagraph: (id) => id === "0000000C",
      candidateRemovedIds: ["0000000A", "0000000B", "0000000C"],
      paragraphIdentity: {
        type: "deletedFinalHoldsPrevious",
        blockId: "0000000C",
        retiredBlockId: "0000000A",
      },
    });
    expect(translator.translateBlock("0000000A")).toEqual({
      status: "ok",
      address: { blockId: "0000000C" },
    });
    expect(translator.translateBlock("0000000B")).toEqual({
      status: "missingBlock",
    });
    expect(translator.translateBlock("0000000C")).toEqual({
      status: "missingBlock",
    });
  });
});
