/**
 * A position carried through `insidePutAgain` stands in the document the
 * batch leaves, whatever order and number of split ranges the batch applies.
 */

import { expect, test } from "bun:test";
import * as fc from "fast-check";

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
import { CLIENT_BATCH_KINDS } from "../clientBatchKinds";
import { SEQUENCING_KERNEL } from "../kernel";
import { insidePutAgain, type MovingBatch } from "../movedText";

const HOME = "10000001";

const paragraphDocument = (text: string): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [
        {
          type: "paragraph",
          paraId: HOME,
          content: [{ type: "run", content: [{ type: "text", text }] }],
        },
      ],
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

test("insidePutAgain lands at a valid position after any number and order of split deletions", async () => {
  await fc.assert(
    fc.asyncProperty(
      fc.integer({ min: 2, max: 32 }),
      fc.integer({ min: 1, max: 6 }),
      fc.array(fc.integer({ min: 0, max: 100 }), {
        minLength: 12,
        maxLength: 24,
      }),
      async (length, count, raw) => {
        // Partition `[0, length]` into `count` disjoint non-empty ranges.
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

        // Permute range application order using the tail of `raw`.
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
        expect(position.offset).toBeGreaterThanOrEqual(0);
        expect(position.offset).toBeLessThanOrEqual(finalLength);

        const inserted = SEQUENCING_KERNEL.applyBatch(applied.value.document, [
          {
            type: DOCUMENT_OP_TYPES.INSERT_TEXT,
            at: position,
            text: "H",
            runProps: INHERIT_RUN_PROPS,
          },
        ]);
        expect(inserted.isOk()).toBe(true);
      },
    ),
    { numRuns: 200 },
  );
});

test("insidePutAgain carries an insertion anchor past later deletions in the same batch", async () => {
  await fc.assert(
    fc.asyncProperty(
      fc.integer({ min: 4, max: 24 }),
      fc.integer({ min: 0, max: 24 }),
      fc.integer({ min: 1, max: 6 }),
      fc.integer({ min: 0, max: 24 }),
      fc.integer({ min: 1, max: 6 }),
      async (length, rawInsertAt, insertLen, rawDelStart, delLen) => {
        const insertAt = rawInsertAt % (length + 1);
        const startDoc = paragraphDocument("a".repeat(length));
        const afterInsertLen = length + insertLen;
        const delStart = rawDelStart % afterInsertLen;
        const delEnd = Math.min(afterInsertLen, delStart + delLen);
        const ops: DocumentOp[] = [
          {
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
          },
          {
            type: DOCUMENT_OP_TYPES.DELETE_RANGE,
            from: { story: OP_STORIES.MAIN, blockId: HOME, offset: delStart },
            to: { story: OP_STORIES.MAIN, blockId: HOME, offset: delEnd },
          },
        ];
        const applied = SEQUENCING_KERNEL.applyBatch(startDoc, ops);
        expect(applied.isOk()).toBe(true);
        if (applied.isErr()) return;

        const putAgain: MovingBatch = {
          schema: DOCUMENT_OP_SCHEMA_VERSION,
          opId: "insert-then-delete",
          actor: "person-0",
          baseRev: 0,
          revision: 1,
          kind: CLIENT_BATCH_KINDS.EDIT,
          moved: "insert-then-delete",
          ops,
          effects: applied.value.effects,
        };
        const finalLength = paragraphLength(
          homeParagraph(applied.value.document),
        );
        for (let inside = 0; inside <= insertLen; inside += 1) {
          const position = insidePutAgain(putAgain, inside);
          expect(position).toBeDefined();
          if (position === undefined) continue;
          expect(position.offset).toBeGreaterThanOrEqual(0);
          expect(position.offset).toBeLessThanOrEqual(finalLength);
        }
      },
    ),
    { numRuns: 100 },
  );
});
