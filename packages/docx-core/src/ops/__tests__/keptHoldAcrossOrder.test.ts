/**
 * A kept marker that stood inside a record keeps its hold on that record
 * whichever order the revisions around it are resolved in. Text typed beside
 * the record, joined to nothing, stands between the marker and the change
 * holding it without taking the hold: rejecting the text leaves the marker
 * in the accepted piece. A marker whose insertion cut a link across a pending
 * paragraph split holds the piece left in its paragraph, as it does with the
 * split rejected first.
 */
import { expect, test } from "bun:test";

import type {
  Document,
  Hyperlink,
  InlineWrapper,
  Paragraph,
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

/**
 * The body each way of resolving `groups` with `decisions` gives: one group
 * at a time in every order, and the accepted and rejected groups as two
 * batches in either order.
 */
const everyOrder = (
  tracked: Document,
  groups: readonly (readonly number[])[],
  decisions: readonly RevisionDecision[],
): Map<string, unknown> => {
  const results = new Map<string, unknown>();
  const decided = (decision: RevisionDecision) =>
    groups.flatMap((ids, index) => (decisions[index] === decision ? ids : []));
  for (const order of permutations(groups.map((_, index) => index))) {
    let document = tracked;
    for (const index of order)
      document = resolve(
        document,
        groups[index] ?? [],
        decisions[index] ?? REVISION_DECISIONS.ACCEPT,
      );
    results.set(order.join(""), document.package.document.content);
  }
  const accepted = decided(REVISION_DECISIONS.ACCEPT);
  const rejected = decided(REVISION_DECISIONS.REJECT);
  results.set(
    "accepted first",
    resolve(
      resolve(tracked, accepted, REVISION_DECISIONS.ACCEPT),
      rejected,
      REVISION_DECISIONS.REJECT,
    ).package.document.content,
  );
  results.set(
    "rejected first",
    resolve(
      resolve(tracked, rejected, REVISION_DECISIONS.REJECT),
      accepted,
      REVISION_DECISIONS.ACCEPT,
    ).package.document.content,
  );
  return results;
};

const text = (value: string): Run => ({
  type: "run",
  content: [{ type: "text", text: value }],
});

const tab: Run = { type: "run", content: [{ type: "tab" }] };

const bidi = (content: InlineWrapper["content"]): InlineWrapper => ({
  type: "inlineWrapper",
  kind: "bidi",
  control: "embedding",
  content,
});

const link = (children: Hyperlink["children"]): Hyperlink => ({
  type: "hyperlink",
  rId: "rId9",
  href: "https://example.org",
  children,
});

const inserted = (
  id: number,
  second: number,
  content: ParagraphContent[],
  joins: { before: number; after: number; remove: number },
): ParagraphContent => ({
  type: "insertion",
  info: { id, author: "C", date: `2026-03-04T05:00:0${second}Z` },
  content,
  resolutionJoins: joins,
});

const documentOf = (content: Paragraph[]): Document => ({
  package: { document: { content } },
});

test("a bookmark kept in a link stays in it across text typed beside the link, in every order", () => {
  // A link holding a bookmark (1); text typed at its start twice (2, 3);
  // then text typed after the first, beside the link (4).
  const tracked = documentOf([
    {
      type: "paragraph",
      paraId: "00000001",
      content: [
        inserted(3, 2, [link([text("x")])], { before: 0, after: 4, remove: 0 }),
        inserted(4, 3, [text("a")], { before: 0, after: 0, remove: 0 }),
        inserted(2, 1, [link([text("x")])], { before: 0, after: 4, remove: 0 }),
        inserted(
          1,
          0,
          [link([text("a"), { type: "bookmarkStart", id: 1, name: "_Link" }])],
          { before: 0, after: 0, remove: 0 },
        ),
      ],
    },
  ]);
  const decisions = [
    REVISION_DECISIONS.REJECT,
    REVISION_DECISIONS.REJECT,
    REVISION_DECISIONS.ACCEPT,
    REVISION_DECISIONS.REJECT,
  ] as const;
  for (const [order, content] of everyOrder(
    tracked,
    [[1], [2], [3], [4]],
    decisions,
  ))
    expect({ order, content }).toEqual({
      order,
      content: [
        {
          type: "paragraph",
          paraId: "00000001",
          content: [
            link([text("x"), { type: "bookmarkStart", id: 1, name: "_Link" }]),
          ],
        },
      ],
    });
});

test("a bookmark whose insertion cut a link across a pending split stays in the link, in every order", () => {
  // A link of two tabs (1, in pieces 1 and 5); a bookmark end inserted
  // between the tabs, cutting the link (2); a paragraph split after it (3);
  // text typed at the link's start (4).
  const tracked = documentOf([
    {
      type: "paragraph",
      paraId: "10000000",
      content: [
        inserted(4, 3, [link([bidi([text("x")])])], {
          before: 0,
          after: 4,
          remove: 0,
        }),
        inserted(1, 0, [link([bidi([tab])])], {
          before: 0,
          after: 0,
          remove: 0,
        }),
        inserted(2, 1, [{ type: "bookmarkEnd", id: 1 }], {
          before: 0,
          after: 0,
          remove: 4,
        }),
      ],
      pPrMark: {
        kind: "ins",
        info: { id: 3, author: "C", date: "2026-03-04T05:00:02Z" },
        resolutionJoin: 0,
      },
    },
    {
      type: "paragraph",
      paraId: "00000001",
      content: [
        inserted(5, 0, [link([bidi([tab])])], {
          before: 0,
          after: 0,
          remove: 0,
        }),
      ],
    },
  ]);
  const decisions = [
    REVISION_DECISIONS.REJECT,
    REVISION_DECISIONS.REJECT,
    REVISION_DECISIONS.REJECT,
    REVISION_DECISIONS.ACCEPT,
  ] as const;
  for (const [order, content] of everyOrder(
    tracked,
    [[1, 5], [2], [3], [4]],
    decisions,
  ))
    expect({ order, content }).toEqual({
      order,
      content: [
        {
          type: "paragraph",
          paraId: "00000001",
          content: [link([bidi([text("x"), { type: "bookmarkEnd", id: 1 }])])],
        },
      ],
    });
});
