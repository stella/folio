import { expect, test } from "bun:test";

import type { Document, Paragraph } from "../../../model/document";
import { equalForStaleness } from "../../equality";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  REVISION_DECISIONS,
} from "../../types";
import { applyBatch } from "../applyBatch";
import { BATCH_REJECTION_REASONS, type DocumentBatch } from "../envelope";
import {
  TRACKED_ORDER_PAIRS,
  type TrackedOrderPair,
  trackedOrderPair,
} from "../trackedTransform";
import { transformBatch } from "../transform";

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const base = {
  package: {
    document: {
      content: [
        paragraph("10000003", "Paragraph 3 text"),
        paragraph("10000004", "Other"),
      ],
    },
  },
} satisfies Document;

const at = (offset: number) => ({
  story: OP_STORIES.MAIN,
  blockId: "10000003",
  offset,
});

// Cuts the run and its text: the new mark records a cut two records deep.
const suggestedSplit: DocumentOp = {
  type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
  at: at(4),
  newBlockId: "00001001",
  newHalf: "first",
  revision: { id: 7, author: "suggester", date: "2026-01-01T00:00:00Z" },
};

const batch = (opId: string, op: DocumentOp): DocumentBatch => ({
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId,
  actor: opId,
  baseRev: 0,
  ops: [op],
});

/** `second` rebased over `first`, applied after it. */
const inOrder = (
  first: DocumentOp,
  second: DocumentOp,
  order: "before" | "after",
): Document => {
  const applied = applyBatch(base, [first]).unwrap();
  const moved = transformBatch(
    batch("second", second),
    [{ ...batch("first", first), revision: 1, effects: applied.effects }],
    { order },
  ).unwrap();
  return applyBatch(applied.document, moved.ops).unwrap().document;
};

const reject = (document: Document): Document =>
  applyBatch(document, [
    {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [7],
      decision: REVISION_DECISIONS.REJECT,
    },
  ]).unwrap().document;

const emptying: [string, DocumentOp, TrackedOrderPair][] = [
  [
    "a direct split at the same gap",
    {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at(4),
      newBlockId: "00002001",
      newHalf: "first",
    },
    TRACKED_ORDER_PAIRS.CUT_AT_TRACKED_CHANGE,
  ],
  [
    "a direct erase of everything before the gap",
    { type: DOCUMENT_OP_TYPES.DELETE_RANGE, from: at(0), to: at(4) },
    TRACKED_ORDER_PAIRS.DELETION_AT_TRACKED_EDGE,
  ],
  [
    "a direct erase of everything after the gap",
    { type: DOCUMENT_OP_TYPES.DELETE_RANGE, from: at(4), to: at(16) },
    TRACKED_ORDER_PAIRS.DELETION_AT_TRACKED_EDGE,
  ],
];

test.each(emptying)(
  "%s and a suggested split record different cuts in the two orders, and are a declared tracked-order pair",
  (_, other, kind) => {
    const otherFirst = inOrder(other, suggestedSplit, "after");
    const suggestionFirst = inOrder(suggestedSplit, other, "before");
    // Applied first, the other edit leaves the mark nothing to cut; applied
    // after, the mark keeps the cut it made beside an emptied side.
    expect(equalForStaleness(otherFirst, suggestionFirst)).toBe(false);
    // Both are the same suggestion: rejecting it gives one document.
    expect(equalForStaleness(reject(otherFirst), reject(suggestionFirst))).toBe(
      true,
    );
    expect(trackedOrderPair(suggestedSplit, other, base)).toBe(kind);
    expect(trackedOrderPair(other, suggestedSplit, base)).toBe(kind);
  },
);

test("a direct split away from a suggested split's gap commutes and is no tracked-order pair", () => {
  const other: DocumentOp = {
    type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
    at: at(2),
    newBlockId: "00002001",
    newHalf: "first",
  };
  expect(
    equalForStaleness(
      inOrder(other, suggestedSplit, "after"),
      inOrder(suggestedSplit, other, "before"),
    ),
  ).toBe(true);
  expect(trackedOrderPair(suggestedSplit, other, base)).toBeUndefined();
});

const suggestedDeletion = {
  type: DOCUMENT_OP_TYPES.DELETE_RANGE,
  from: at(3),
  to: at(6),
  revision: { id: 11, author: "reviewer", date: "2026-01-02T00:00:00Z" },
} satisfies DocumentOp;

test("interior splits cannot reuse a tracked deletion's id across paragraphs in either order", () => {
  for (const split of [
    suggestedSplit,
    {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at(4),
      newBlockId: "00001001",
      newHalf: "first",
    } satisfies DocumentOp,
  ]) {
    for (const deletion of [
      suggestedDeletion,
      { ...suggestedDeletion, newIds: { revision: [], control: [] } },
      { ...suggestedDeletion, newIds: { revision: [12], control: [] } },
    ]) {
      for (const [first, second] of [
        [split, deletion],
        [deletion, split],
      ] as const) {
        const applied = applyBatch(base, [first]).unwrap();
        const moved = transformBatch(batch("second", second), [
          { ...batch("first", first), revision: 1, effects: applied.effects },
        ]);
        expect(moved.isErr() ? moved.error.reason : moved.value.ops).toBe(
          BATCH_REJECTION_REASONS.UNSUPPORTED_PAIR,
        );
        expect(trackedOrderPair(first, second, base)).toBeUndefined();
      }
    }
  }
});

test.each([3, 6])(
  "an edge split at %i keeps the deletion in one paragraph",
  (offset) => {
    const split = {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: at(offset),
      newBlockId: "00001001",
      newHalf: "first",
    } satisfies DocumentOp;
    for (const [first, second] of [
      [split, suggestedDeletion],
      [suggestedDeletion, split],
    ] as const) {
      expect(trackedOrderPair(first, second, base)).toBe(
        TRACKED_ORDER_PAIRS.CUT_AT_TRACKED_CHANGE,
      );
      const document = inOrder(first, second, "after");
      const rejected = applyBatch(document, [
        {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: [11],
          decision: REVISION_DECISIONS.REJECT,
        },
      ]).unwrap().document;
      expect(
        equalForStaleness(
          rejected,
          applyBatch(base, [split]).unwrap().document,
        ),
      ).toBe(true);
    }
  },
);
