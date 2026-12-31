/**
 * A position carried through `insidePutAgain` stands at the exact expected
 * place in the document the batch leaves, whatever order and number of split
 * ranges or trailing operations the batch applies.
 */

import { Result } from "better-result";
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../../test/property-testing";
import {
  type Document,
  NO_READER_CAPTURES,
  type Paragraph,
} from "../../../model/document";
import { paragraphLength } from "../../offsets";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
} from "../../types";
import { createClient } from "../client";
import { CLIENT_BATCH_KINDS } from "../clientBatchKinds";
import type { DocumentBatch } from "../envelope";
import { SEQUENCING_KERNEL } from "../kernel";
import {
  insidePutAgain,
  type MovingBatch,
  rebaseWithMovedText,
} from "../movedText";
import { transformPosition } from "../position";
import { createSequencer } from "../sequencer";

const HOME = "10000001";
const OTHER = "10000002";
const THIRD = "10000003";

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const paragraphDocument = (text: string): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [paragraph(HOME, text)],
    },
  },
});

const homeParagraph = (doc: Document): Paragraph => {
  const first = doc.package.document.content[0];
  if (first?.type !== "paragraph") throw new Error("Missing home paragraph.");
  return first;
};

/**
 * Turn disjoint original-document ranges `[start, end)` into sequential
 * `deleteRange` ops applied in `order`, shifting each range by the earlier
 * deletions that precede it.
 */
const sequentialDeleteOps = (
  ranges: readonly { start: number; end: number }[],
  order: readonly number[],
): DocumentOp[] => {
  const deleted: { start: number; end: number }[] = [];
  const ops: DocumentOp[] = [];
  for (const index of order) {
    const range = ranges[index];
    if (range === undefined) continue;
    let shift = 0;
    for (const prev of deleted) {
      if (prev.end <= range.start) shift += prev.end - prev.start;
    }
    ops.push({
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: {
        story: OP_STORIES.MAIN,
        blockId: HOME,
        offset: range.start - shift,
      },
      to: {
        story: OP_STORIES.MAIN,
        blockId: HOME,
        offset: range.end - shift,
      },
    });
    deleted.push(range);
  }
  return ops;
};

test("replaying an insertion plus unrelated formatting keeps the caret inside the insertion", () => {
  const doc: Document = {
    package: {
      readerCaptures: NO_READER_CAPTURES,
      document: {
        content: [
          paragraph(HOME, "abcdef"),
          paragraph(OTHER, "ghijk"),
          paragraph(THIRD, "klmno"),
        ],
      },
    },
  };
  const pos = (offset: number, blockId = HOME) => ({
    story: OP_STORIES.MAIN,
    blockId,
    offset,
  });
  const make = (opId: string, ops: readonly DocumentOp[]): DocumentBatch => ({
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    baseRev: 0,
    actor: "local",
    opId,
    ops,
  });
  const client = createClient(doc);
  const authority = createSequencer(doc);
  client
    .enqueue(
      make("suggestion", [
        {
          type: DOCUMENT_OP_TYPES.INSERT_TEXT,
          at: pos(1, THIRD),
          text: "Z",
          runProps: INHERIT_RUN_PROPS,
          revision: { id: 123, author: "A", date: "2026-01-01T00:00:00Z" },
        },
      ]),
    )
    .unwrap();
  client
    .enqueue(
      make("acceptance", [
        {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: [123],
          decision: "accept",
        },
      ]),
    )
    .unwrap();
  client
    .enqueue(
      make("surviving", [
        {
          type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
          at: pos(2, HOME),
          slice: {
            openStart: 0,
            openEnd: 0,
            content: [
              { type: "run", content: [{ type: "text", text: "XYZ" }] },
            ],
          },
          newIds: { revision: [], control: [] },
        },
        {
          type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
          story: OP_STORIES.MAIN,
          blockId: OTHER,
          patch: { alignment: "center" },
        },
      ]),
    )
    .unwrap();
  const submitted = client.nextSubmission();
  expect(submitted).toBeDefined();
  if (submitted === undefined) return;
  const answer = authority.submit({ ...submitted, baseRev: 5 });
  expect(answer.type).toBe("reject");
  if (answer.type !== "reject") return;
  for (const change of client.receiveReject(answer)) {
    const moves =
      change.type === "replaced"
        ? (change.moves ?? change.batches)
        : change.batches;
    expect(transformPosition(pos(3), moves)?.offset).toBe(3);
  }
});

test(
  "insidePutAgain lands at the exact expected offset after any number and order of split deletions",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.integer({ min: 2, max: 32 }),
        fc.integer({ min: 1, max: 6 }),
        fc.array(fc.integer({ min: 0, max: 100 }), {
          minLength: 12,
          maxLength: 24,
        }),
        async (length, count, raw) => {
          const points = new Set<number>();
          for (const value of raw) {
            points.add(value % (length + 1));
            if (points.size >= count * 2) break;
          }
          const sorted = [...points].toSorted((a, b) => a - b);
          const ranges: { start: number; end: number }[] = [];
          for (let i = 0; i + 1 < sorted.length; i += 2) {
            const start = sorted[i];
            const end = sorted[i + 1];
            if (start !== undefined && end !== undefined && end > start)
              ranges.push({ start, end });
          }
          if (ranges.length === 0) return;

          const order = ranges.map((_, idx) => idx);
          for (let i = order.length - 1; i > 0; i -= 1) {
            const swap = (raw[i % raw.length] ?? 0) % (i + 1);
            const a = order[i];
            const b = order[swap];
            if (a !== undefined && b !== undefined) {
              order[i] = b;
              order[swap] = a;
            }
          }

          const startDoc = paragraphDocument("a".repeat(length));
          const ops = sequentialDeleteOps(ranges, order);
          const applied = SEQUENCING_KERNEL.applyBatch(startDoc, ops);
          expect(applied.isOk()).toBe(true);
          if (applied.isErr()) return;

          const firstRange = ranges[order[0] ?? 0];
          if (firstRange === undefined) return;
          let expectedOffset = firstRange.start;
          for (const range of ranges) {
            if (range.end <= firstRange.start)
              expectedOffset -= range.end - range.start;
          }

          const putAgain: MovingBatch = {
            schema: DOCUMENT_OP_SCHEMA_VERSION,
            opId: "split-delete",
            actor: "person-0",
            baseRev: 0,
            revision: 1,
            kind: CLIENT_BATCH_KINDS.EDIT,
            moved: "split-delete",
            ops,
            effects: applied.value.effects,
          };
          const position = insidePutAgain(putAgain, 0);
          expect(position).toBeDefined();
          if (position === undefined) return;

          const finalLength = paragraphLength(
            homeParagraph(applied.value.document),
          );
          expect(position.offset).toBe(expectedOffset);
          expect(position.offset).toBeGreaterThanOrEqual(0);
          expect(position.offset).toBeLessThanOrEqual(finalLength);

          const inserted = SEQUENCING_KERNEL.applyBatch(
            applied.value.document,
            [
              {
                type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                at: position,
                text: "H",
                runProps: INHERIT_RUN_PROPS,
              },
            ],
          );
          expect(inserted.isOk()).toBe(true);
        },
      ),
      {
        id: "insidePutAgain-split-deletions-exact-offset",
        numRuns: 200,
      },
    );
  },
  propertyTestTimeout(60_000),
);

type TrailingKind =
  | "setParagraphProps"
  | "setRunProps"
  | "insertText"
  | "deleteRange"
  | "insertBlocks"
  | "splitBlock";

test(
  "insidePutAgain matches the exact expected offset across trailing ops of every kind in same and other paragraphs",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.integer({ min: 4, max: 20 }),
        fc.integer({ min: 0, max: 20 }),
        fc.integer({ min: 1, max: 5 }),
        fc.constantFrom<TrailingKind>(
          "setParagraphProps",
          "setRunProps",
          "insertText",
          "deleteRange",
          "insertBlocks",
          "splitBlock",
        ),
        fc.boolean(),
        fc.integer({ min: 0, max: 20 }),
        async (
          length,
          rawInsertAt,
          insertLen,
          trailingKind,
          samePara,
          rawAt,
        ) => {
          const insertAt = rawInsertAt % (length + 1);
          const startDoc: Document = {
            package: {
              readerCaptures: NO_READER_CAPTURES,
              document: {
                content: [
                  paragraph(HOME, "a".repeat(length)),
                  paragraph(OTHER, "b".repeat(length)),
                ],
              },
            },
          };
          const afterHomeLen = length + insertLen;
          const targetId = samePara ? HOME : OTHER;
          const targetLen = samePara ? afterHomeLen : length;
          const at = rawAt % (targetLen + 1);
          const insertOp: DocumentOp = {
            type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
            at: { story: OP_STORIES.MAIN, blockId: HOME, offset: insertAt },
            slice: {
              openStart: 0,
              openEnd: 0,
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: "x".repeat(insertLen) }],
                },
              ],
            },
            newIds: { revision: [], control: [] },
          };

          let trailing: DocumentOp;
          switch (trailingKind) {
            case "setParagraphProps":
              trailing = {
                type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
                story: OP_STORIES.MAIN,
                blockId: targetId,
                patch: { alignment: "center" },
              };
              break;
            case "setRunProps": {
              const from = rawAt % targetLen;
              trailing = {
                type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
                from: {
                  story: OP_STORIES.MAIN,
                  blockId: targetId,
                  offset: from,
                },
                to: {
                  story: OP_STORIES.MAIN,
                  blockId: targetId,
                  offset: Math.min(targetLen, from + 2),
                },
                patch: { bold: true },
              };
              break;
            }
            case "insertText":
              trailing = {
                type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                at: { story: OP_STORIES.MAIN, blockId: targetId, offset: at },
                text: "qq",
                runProps: INHERIT_RUN_PROPS,
              };
              break;
            case "deleteRange": {
              const from = rawAt % targetLen;
              trailing = {
                type: DOCUMENT_OP_TYPES.DELETE_RANGE,
                from: {
                  story: OP_STORIES.MAIN,
                  blockId: targetId,
                  offset: from,
                },
                to: {
                  story: OP_STORIES.MAIN,
                  blockId: targetId,
                  offset: Math.min(targetLen, from + 2),
                },
              };
              break;
            }
            case "insertBlocks":
              trailing = {
                type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
                story: OP_STORIES.MAIN,
                at: { type: "after", blockId: targetId },
                blocks: [paragraph("10000099", "extra")],
                newIds: { revision: [], control: [] },
              };
              break;
            case "splitBlock":
              trailing = {
                type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
                at: { story: OP_STORIES.MAIN, blockId: targetId, offset: at },
                newBlockId: "10000098",
                newHalf: "second",
              };
              break;
          }

          const ops: DocumentOp[] = [insertOp, trailing];
          const applied = SEQUENCING_KERNEL.applyBatch(startDoc, ops);
          expect(applied.isOk()).toBe(true);
          if (applied.isErr()) return;

          const putAgain: MovingBatch = {
            schema: DOCUMENT_OP_SCHEMA_VERSION,
            opId: "insert-then-trailing",
            actor: "person-0",
            baseRev: 0,
            revision: 1,
            kind: CLIENT_BATCH_KINDS.EDIT,
            moved: "insert-then-trailing",
            ops,
            effects: applied.value.effects,
          };

          for (let inside = 0; inside <= insertLen; inside += 1) {
            const initialOffset = insertAt + inside;
            const got = insidePutAgain(putAgain, inside);
            expect(got).toBeDefined();
            if (got === undefined) continue;

            if (!samePara) {
              expect(got.blockId).toBe(HOME);
              expect(got.offset).toBe(initialOffset);
              continue;
            }
            switch (trailingKind) {
              case "setParagraphProps":
              case "setRunProps":
              case "insertBlocks":
                expect(got.blockId).toBe(HOME);
                expect(got.offset).toBe(initialOffset);
                break;
              case "insertText":
                expect(got.blockId).toBe(HOME);
                expect(got.offset).toBe(
                  initialOffset >= at ? initialOffset + 2 : initialOffset,
                );
                break;
              case "deleteRange": {
                const from = rawAt % targetLen;
                const to = Math.min(targetLen, from + 2);
                const expected =
                  initialOffset <= from
                    ? initialOffset
                    : Math.max(from, initialOffset - (to - from));
                expect(got.blockId).toBe(HOME);
                expect(got.offset).toBe(expected);
                break;
              }
              case "splitBlock":
                if (initialOffset >= at) {
                  expect(got.blockId).toBe("10000098");
                  expect(got.offset).toBe(initialOffset - at);
                } else {
                  expect(got.blockId).toBe(HOME);
                  expect(got.offset).toBe(initialOffset);
                }
                break;
            }
          }
        },
      ),
      {
        id: "insidePutAgain-trailing-ops-exact-offset",
        numRuns: 200,
      },
    );
  },
  propertyTestTimeout(60_000),
);

test("transformPosition preserves before/after affinity for a held position at a trailing split offset", () => {
  const takenBack: MovingBatch = {
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    baseRev: 0,
    revision: 1,
    actor: "local",
    opId: "take-back",
    moved: "move-1",
    ops: [
      {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: { story: OP_STORIES.MAIN, blockId: HOME, offset: 0 },
        to: { story: OP_STORIES.MAIN, blockId: HOME, offset: 6 },
      },
    ],
  };
  const putAgain: MovingBatch = {
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    baseRev: 1,
    revision: 2,
    actor: "local",
    opId: "put-again",
    moved: "move-1",
    ops: [
      {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at: { story: OP_STORIES.MAIN, blockId: OTHER, offset: 2 },
        slice: {
          content: [
            { type: "run", content: [{ type: "text", text: "abcdef" }] },
          ],
          openStart: 0,
          openEnd: 0,
        },
        newIds: { revision: [], control: [] },
      },
      {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        at: { story: OP_STORIES.MAIN, blockId: OTHER, offset: 5 },
        newBlockId: "10000098",
        newHalf: "second",
      },
    ],
  };
  // Held at inside=3 -> lands at OTHER offset 2+3=5, right at the trailing split.
  const point = { story: OP_STORIES.MAIN, blockId: HOME, offset: 3 };
  const before = transformPosition(point, [takenBack, putAgain], "before");
  const after = transformPosition(point, [takenBack, putAgain], "after");
  expect(before).toEqual({
    story: OP_STORIES.MAIN,
    blockId: OTHER,
    offset: 5,
    zeroWidthBefore: 0,
  });
  expect(after).toEqual({
    story: OP_STORIES.MAIN,
    blockId: "10000098",
    offset: 0,
    zeroWidthBefore: 0,
  });
});

test("rebaseWithMovedText keeps the exclusive end of a held deletion on the first half at a trailing split", () => {
  const takenBack: MovingBatch = {
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    baseRev: 0,
    revision: 1,
    actor: "local",
    opId: "take-back",
    moved: "move-1",
    ops: [
      {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: { story: OP_STORIES.MAIN, blockId: HOME, offset: 0 },
        to: { story: OP_STORIES.MAIN, blockId: HOME, offset: 6 },
      },
    ],
  };
  const putAgain: MovingBatch = {
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    baseRev: 1,
    revision: 2,
    actor: "local",
    opId: "put-again",
    moved: "move-1",
    ops: [
      {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at: { story: OP_STORIES.MAIN, blockId: OTHER, offset: 2 },
        slice: {
          content: [
            { type: "run", content: [{ type: "text", text: "abcdef" }] },
          ],
          openStart: 0,
          openEnd: 0,
        },
        newIds: { revision: [], control: [] },
      },
      {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        at: { story: OP_STORIES.MAIN, blockId: OTHER, offset: 5 },
        newBlockId: "10000098",
        newHalf: "second",
      },
    ],
  };
  const deletion: DocumentBatch = {
    schema: DOCUMENT_OP_SCHEMA_VERSION,
    baseRev: 0,
    actor: "local",
    opId: "del-c",
    ops: [
      {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: { story: OP_STORIES.MAIN, blockId: HOME, offset: 2 },
        to: { story: OP_STORIES.MAIN, blockId: HOME, offset: 3 },
      },
    ],
  };
  const rebased = rebaseWithMovedText(
    deletion,
    [takenBack, putAgain],
    (b, tail) => {
      expect(tail).toHaveLength(0);
      return Result.ok(b);
    },
  );
  expect(rebased.isOk()).toBe(true);
  if (!rebased.isOk()) return;
  expect(rebased.value.followed).toBe(true);
  expect(rebased.value.batch.ops).toEqual([
    {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: {
        story: OP_STORIES.MAIN,
        blockId: OTHER,
        offset: 4,
        zeroWidthBefore: 0,
      },
      to: {
        story: OP_STORIES.MAIN,
        blockId: OTHER,
        offset: 5,
        zeroWidthBefore: 0,
      },
    },
  ]);
});
