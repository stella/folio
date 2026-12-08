/**
 * A content control a paragraph split cut has a piece in each paragraph.
 * Where resolving empties both pieces, the control goes once the split is
 * rejected, whichever is resolved first: an accepted deletion that empties
 * one piece away leaves the other, emptied too, nothing to keep.
 */
import { expect, test } from "bun:test";

import type {
  Document,
  InlineSdt,
  ParagraphContent,
  Run,
} from "../../model/document";
import { applyDocumentOp } from "../apply";
import {
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const resolve = (
  document: Document,
  ids: readonly number[],
  decision: RevisionDecision,
): Document => {
  if (ids.length === 0) return document;
  const applied = applyDocumentOp(document, {
    type: "resolveRevision",
    story: OP_STORIES.MAIN,
    revisionIds: ids,
    decision,
  });
  if (applied.isErr()) throw applied.error;
  return applied.value.document;
};

const permutations = <T>(items: readonly T[]): T[][] =>
  items.length <= 1
    ? [[...items]]
    : items.flatMap((item, index) =>
        permutations(items.filter((_, at) => at !== index)).map((rest) =>
          [item].concat(rest),
        ),
      );

const text = (value: string): Run => ({
  type: "run",
  content: [{ type: "text", text: value }],
});

const made = (id: number, second: number) => ({
  id,
  author: "C",
  date: `2026-03-04T05:00:0${second}Z`,
});

const control = (id: number, content: InlineSdt["content"]): InlineSdt => ({
  type: "inlineSdt",
  properties: { sdtType: "richText", id, tag: "clause" },
  content,
});

const tracked = (
  type: "insertion" | "deletion",
  id: number,
  second: number,
  content: ParagraphContent[],
): ParagraphContent => ({
  type,
  info: made(id, second),
  content,
  resolutionJoins: { before: 0, after: 0, remove: 0 },
});

test("a control whose pieces across a rejected split are both emptied goes, in every order", () => {
  // Text inserted into a control (2); the control split by a paragraph
  // split (3); its text in the first piece deleted (4).
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "10000000",
            content: [control(1, [tracked("deletion", 4, 4, [text("a")])])],
            pPrMark: { kind: "ins", info: made(3, 3), resolutionJoin: 1 },
          },
          {
            type: "paragraph",
            paraId: "00000001",
            content: [control(2, [tracked("insertion", 2, 2, [text("x")])])],
          },
        ],
      },
    },
  };
  const groups: [number[], RevisionDecision][] = [
    [[2], REVISION_DECISIONS.REJECT],
    [[3], REVISION_DECISIONS.REJECT],
    [[4], REVISION_DECISIONS.ACCEPT],
  ];
  const results = new Map<string, unknown>();
  for (const order of permutations([0, 1, 2])) {
    let resolved = document;
    for (const index of order) {
      const [ids, decision] = groups[index] ?? [[], REVISION_DECISIONS.ACCEPT];
      resolved = resolve(resolved, ids, decision);
    }
    results.set(order.join(""), resolved.package.document.content);
  }
  const accepted = resolve(document, [4], REVISION_DECISIONS.ACCEPT);
  results.set(
    "accepted first",
    resolve(accepted, [2, 3], REVISION_DECISIONS.REJECT).package.document
      .content,
  );
  const rejected = resolve(document, [2, 3], REVISION_DECISIONS.REJECT);
  results.set(
    "rejected first",
    resolve(rejected, [4], REVISION_DECISIONS.ACCEPT).package.document.content,
  );
  for (const [order, content] of results)
    expect({ order, content }).toEqual({
      order,
      content: [{ type: "paragraph", paraId: "00000001", content: [] }],
    });
});

test("an authored empty control after both emptied pieces of a rejected split stays, in every order", () => {
  // As above, with the second piece's own text deleted (5) and an authored
  // empty control (6) after it.
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "10000000",
            content: [control(1, [tracked("deletion", 4, 4, [text("a")])])],
            pPrMark: { kind: "ins", info: made(3, 3), resolutionJoin: 1 },
          },
          {
            type: "paragraph",
            paraId: "00000001",
            content: [
              control(2, [tracked("deletion", 5, 5, [text("b")])]),
              control(6, []),
            ],
          },
        ],
      },
    },
  };
  const results = new Map<string, unknown>([
    [
      "accepted first",
      resolve(
        resolve(document, [4, 5], REVISION_DECISIONS.ACCEPT),
        [3],
        REVISION_DECISIONS.REJECT,
      ).package.document.content,
    ],
    [
      "rejected first",
      resolve(
        resolve(document, [3], REVISION_DECISIONS.REJECT),
        [4, 5],
        REVISION_DECISIONS.ACCEPT,
      ).package.document.content,
    ],
  ]);
  for (const first of [4, 5]) {
    const second = first === 4 ? 5 : 4;
    const accepted = resolve(document, [first], REVISION_DECISIONS.ACCEPT);
    results.set(
      `${String(first)}, split, ${String(second)}`,
      resolve(
        resolve(accepted, [3], REVISION_DECISIONS.REJECT),
        [second],
        REVISION_DECISIONS.ACCEPT,
      ).package.document.content,
    );
    results.set(
      `${String(first)}, ${String(second)}, split`,
      resolve(
        resolve(accepted, [second], REVISION_DECISIONS.ACCEPT),
        [3],
        REVISION_DECISIONS.REJECT,
      ).package.document.content,
    );
  }
  for (const [order, content] of results)
    expect({ order, content }).toEqual({
      order,
      content: [
        { type: "paragraph", paraId: "00000001", content: [control(6, [])] },
      ],
    });
});

test("a control piece before a rejected split whose piece after it was emptied away goes once emptied, in every order", () => {
  // Text inserted into a control (2); the control split by a paragraph
  // split (3) after authored text; that text, now in the second piece,
  // deleted (4).
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "10000000",
            content: [control(1, [tracked("insertion", 2, 2, [text("x")])])],
            pPrMark: { kind: "ins", info: made(3, 3), resolutionJoin: 1 },
          },
          {
            type: "paragraph",
            paraId: "00000001",
            content: [control(2, [tracked("deletion", 4, 4, [text("a")])])],
          },
        ],
      },
    },
  };
  const groups: [number[], RevisionDecision][] = [
    [[2], REVISION_DECISIONS.REJECT],
    [[3], REVISION_DECISIONS.REJECT],
    [[4], REVISION_DECISIONS.ACCEPT],
  ];
  const results = new Map<string, unknown>();
  for (const order of permutations([0, 1, 2])) {
    let resolved = document;
    for (const index of order) {
      const [ids, decision] = groups[index] ?? [[], REVISION_DECISIONS.ACCEPT];
      resolved = resolve(resolved, ids, decision);
    }
    results.set(order.join(""), resolved.package.document.content);
  }
  for (const [order, content] of results)
    expect({ order, content }).toEqual({
      order,
      content: [{ type: "paragraph", paraId: "00000001", content: [] }],
    });
});
