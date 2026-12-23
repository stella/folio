/**
 * Property tests for `BatchAddressTranslator`:
 *
 * 1. A translated non-empty range reads the exact characters the snapshot
 *    range read, or gives a typed miss (`removedContent` / `missingBlock`),
 *    never a narrowed range.
 * 2. Tracked deletions leave their characters standing so ranges into them
 *    translate intact.
 * 3. Direct final-paragraph deletion (`deletedFinalHoldsPrevious`) redirects
 *    snapshot B to live C and reports snapshot C as `missingBlock` (block) /
 *    `removedContent` (range).
 * 4. Repeated `insertAfterBlock` on the same anchor stays in listed order.
 */
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { Document, Paragraph } from "../model/document";
import { BatchAddressTranslator } from "./batchAddress";
import { storyBody, storyParagraphs } from "./blocks";
import { idKey } from "./ids";
import { paragraphLength, paragraphLogicalText } from "./offsets";
import { applyBatch } from "./sequencing/applyBatch";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  SPLIT_HALVES,
  type TrackedChangeInfo,
} from "./types";

const para = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [
    {
      type: "run",
      content: [{ type: "text", text }],
    },
  ],
});

const makeDoc = (
  entries: readonly { id: string; text: string }[],
): Document => ({
  package: {
    document: {
      content: entries.map(({ id, text }) => para(id, text)),
    },
  },
});

const REVISION: TrackedChangeInfo = {
  id: 1,
  author: "Tester",
  date: "2026-12-23T00:00:00Z",
};

const readParagraphText = (
  document: Document,
  blockId: string,
): string | undefined => {
  const body = storyBody(document, OP_STORIES.MAIN);
  if (body === undefined) return undefined;
  const found = storyParagraphs(body).find(
    ({ paragraph }) =>
      paragraph.paraId !== undefined &&
      idKey(paragraph.paraId) === idKey(blockId),
  );
  return found === undefined
    ? undefined
    : paragraphLogicalText(found.paragraph);
};

type StepSpec =
  | {
      kind: "insertText";
      targetIdx: number;
      offsetRatio: number;
      text: string;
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
  | { kind: "insertAfter"; targetIdx: number; text: string }
  | {
      kind: "formatRange";
      targetIdx: number;
      fromRatio: number;
      toRatio: number;
    };

const stepArb: fc.Arbitrary<StepSpec> = fc.oneof(
  fc.record({
    kind: fc.constant("insertText" as const),
    targetIdx: fc.integer({ min: 0, max: 10 }),
    offsetRatio: fc.double({ min: 0, max: 1, noNaN: true }),
    text: fc
      .string({ minLength: 1, maxLength: 5 })
      .filter((s) => !/[\r\n]/.test(s)),
    tracked: fc.boolean(),
  }),
  fc.record({
    kind: fc.constant("deleteRange" as const),
    targetIdx: fc.integer({ min: 0, max: 10 }),
    fromRatio: fc.double({ min: 0, max: 1, noNaN: true }),
    toRatio: fc.double({ min: 0, max: 1, noNaN: true }),
    tracked: fc.boolean(),
  }),
  fc.record({
    kind: fc.constant("split" as const),
    targetIdx: fc.integer({ min: 0, max: 10 }),
    offsetRatio: fc.double({ min: 0, max: 1, noNaN: true }),
  }),
  fc.record({
    kind: fc.constant("join" as const),
    targetIdx: fc.integer({ min: 0, max: 10 }),
    tracked: fc.boolean(),
  }),
  fc.record({
    kind: fc.constant("deleteBlock" as const),
    targetIdx: fc.integer({ min: 0, max: 10 }),
    tracked: fc.boolean(),
  }),
  fc.record({
    kind: fc.constant("insertAfter" as const),
    targetIdx: fc.integer({ min: 0, max: 10 }),
    text: fc
      .string({ minLength: 1, maxLength: 6 })
      .filter((s) => !/[\r\n]/.test(s)),
  }),
  fc.record({
    kind: fc.constant("formatRange" as const),
    targetIdx: fc.integer({ min: 0, max: 10 }),
    fromRatio: fc.double({ min: 0, max: 1, noNaN: true }),
    toRatio: fc.double({ min: 0, max: 1, noNaN: true }),
  }),
);

describe("BatchAddressTranslator", () => {
  test(
    "a translated non-empty range reads the exact characters the snapshot range read, or gives a typed miss, never a narrowed range",
    () => {
      const initialTexts = [
        "Alpha one!",
        "Beta two?",
        "Gamma three.",
        "Delta four;",
      ];
      const initialIds = ["0000000A", "0000000B", "0000000C", "0000000D"];
      fc.assert(
        fc.property(
          fc.array(stepArb, { minLength: 1, maxLength: 8 }),
          fc.integer({ min: 0, max: initialIds.length - 1 }),
          fc.integer({ min: 0, max: 9 }),
          fc.integer({ min: 1, max: 10 }),
          (steps, probeIdx, rawStart, rawEnd) => {
            const snapshot = makeDoc(
              initialIds.map((id, i) => ({ id, text: initialTexts[i] ?? "" })),
            );
            const probeId = initialIds[probeIdx] ?? "0000000A";
            const probeText = initialTexts[probeIdx] ?? "";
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

            for (const step of steps) {
              const body = storyBody(current, OP_STORIES.MAIN);
              if (body === undefined) break;
              const paragraphs = storyParagraphs(body);
              if (paragraphs.length === 0) break;
              const idx = step.targetIdx % paragraphs.length;
              const target = paragraphs[idx]?.paragraph;
              const targetId = target?.paraId;
              if (target === undefined || targetId === undefined) continue;
              const len = paragraphLength(target);

              let ops: DocumentOp[] = [];
              let paragraphIdentity:
                | {
                    type: "deletedFinalHoldsPrevious";
                    blockId: string;
                    retiredBlockId: string;
                  }
                | undefined;

              switch (step.kind) {
                case "insertText": {
                  const offset = Math.floor(step.offsetRatio * len);
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                      at: { story: OP_STORIES.MAIN, blockId: targetId, offset },
                      text: step.text,
                      ...(step.tracked
                        ? { revision: { ...REVISION, id: nextRev++ } }
                        : {}),
                    },
                  ];
                  break;
                }
                case "deleteRange": {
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
                        blockId: targetId,
                        offset: from,
                      },
                      to: {
                        story: OP_STORIES.MAIN,
                        blockId: targetId,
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
                  const offset = Math.floor(step.offsetRatio * len);
                  const newBlockId = (nextId++)
                    .toString(16)
                    .toUpperCase()
                    .padStart(8, "0");
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
                      at: { story: OP_STORIES.MAIN, blockId: targetId, offset },
                      newBlockId,
                      newHalf: SPLIT_HALVES.SECOND,
                    },
                  ];
                  break;
                }
                case "join": {
                  if (idx + 1 >= paragraphs.length) continue;
                  const nextIdVal = paragraphs[idx + 1]?.paragraph.paraId;
                  if (nextIdVal === undefined) continue;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
                      story: OP_STORIES.MAIN,
                      blockId: targetId,
                      nextBlockId: nextIdVal,
                      survivor: SPLIT_HALVES.SECOND,
                      ...(step.tracked
                        ? { revision: { ...REVISION, id: nextRev++ } }
                        : {}),
                    },
                  ];
                  break;
                }
                case "deleteBlock": {
                  if (paragraphs.length <= 1) continue;
                  if (step.tracked) {
                    if (len === 0) continue;
                    ops = [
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
                        revision: { ...REVISION, id: nextRev++ },
                      },
                    ];
                  } else if (idx === paragraphs.length - 1) {
                    const prevId = paragraphs[idx - 1]?.paragraph.paraId;
                    if (prevId === undefined) continue;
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
                case "insertAfter": {
                  const newBlockId = (nextId++)
                    .toString(16)
                    .toUpperCase()
                    .padStart(8, "0");
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
                      story: OP_STORIES.MAIN,
                      at: { type: "after", blockId: targetId },
                      blocks: [para(newBlockId, step.text)],
                    },
                  ];
                  break;
                }
                case "formatRange": {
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
                        blockId: targetId,
                        offset: from,
                      },
                      to: {
                        story: OP_STORIES.MAIN,
                        blockId: targetId,
                        offset: to,
                      },
                      patch: { bold: true },
                    },
                  ];
                  break;
                }
              }

              const applied = applyBatch(current, ops);
              if (applied.isErr()) continue;
              current = applied.value.document;
              translator.record({
                ops,
                effects: applied.value.effects,
                ...(paragraphIdentity === undefined
                  ? {}
                  : { paragraphIdentity }),
              });

              const translated = translator.translateRange(probeId, start, end);
              if (translated.status === "ok") {
                const liveText = readParagraphText(
                  current,
                  translated.address.blockId,
                );
                expect(liveText).toBeDefined();
                const liveSlice = (liveText ?? "").slice(
                  translated.address.start,
                  translated.address.end,
                );
                // Exact characters, never narrowed.
                expect(liveSlice).toBe(expectedSlice);
                expect(translated.address.end - translated.address.start).toBe(
                  end - start,
                );
              } else {
                expect(["removedContent", "missingBlock"]).toContain(
                  translated.status,
                );
              }
            }
          },
        ),
        propertyConfig({ numRuns: 200 }),
      );
    },
    propertyTestTimeout(15_000),
  );

  test("deletedFinalHoldsPrevious maps snapshot B to live C and refuses snapshot C", () => {
    const snapshot = makeDoc([
      { id: "0000000A", text: "Alpha" },
      { id: "0000000B", text: "Bravo" },
      { id: "0000000C", text: "Charlie" },
    ]);
    const translator = BatchAddressTranslator.fromDocument(
      snapshot,
      OP_STORIES.MAIN,
    );
    const ops: DocumentOp[] = [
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
    const applied = applyBatch(snapshot, ops).unwrap();
    translator.record({
      ops,
      effects: applied.effects,
      paragraphIdentity: {
        type: "deletedFinalHoldsPrevious",
        blockId: "0000000C",
        retiredBlockId: "0000000B",
      },
    });
    expect(translator.translateBlock("0000000B")).toEqual({
      status: "ok",
      address: { blockId: "0000000C" },
    });
    expect(translator.translateBlock("0000000C")).toEqual({
      status: "missingBlock",
    });
    expect(translator.translateRange("0000000C", 1, 4)).toEqual({
      status: "removedContent",
    });
    expect(translator.translateRange("0000000B", 1, 4)).toEqual({
      status: "ok",
      address: { blockId: "0000000C", start: 1, end: 4 },
    });
    expect(readParagraphText(applied.document, "0000000C")?.slice(1, 4)).toBe(
      "rav",
    );
  });

  test("repeated insertAfterBlock on the same anchor stays in listed order", () => {
    const snapshot = makeDoc([
      { id: "0000000A", text: "Alpha" },
      { id: "0000000B", text: "Bravo" },
    ]);
    const translator = BatchAddressTranslator.fromDocument(
      snapshot,
      OP_STORIES.MAIN,
    );
    const gap1 = translator.translateGap("0000000A", "after");
    expect(gap1).toEqual({
      status: "ok",
      address: { side: "after", blockId: "0000000A" },
    });
    const op1: DocumentOp[] = [
      {
        type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
        story: OP_STORIES.MAIN,
        at: { type: "after", blockId: "0000000A" },
        blocks: [para("000000F1", "First")],
      },
    ];
    const after1 = applyBatch(snapshot, op1).unwrap();
    translator.record({
      ops: op1,
      effects: after1.effects,
      insertedAfterSnapshotId: "0000000A",
    });

    const gap2 = translator.translateGap("0000000A", "after");
    expect(gap2).toEqual({
      status: "ok",
      address: { side: "after", blockId: "000000F1" },
    });
  });
});
