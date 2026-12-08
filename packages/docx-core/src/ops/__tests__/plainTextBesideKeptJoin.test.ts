/**
 * Text typed beside a link, joining only plain runs when accepted, refuses
 * the join a kept revision of the link hands on: the seam waits on the
 * text's rejection instead, so rejecting it rejoins the link pieces around
 * it, with the markers they keep, whichever order the revisions are
 * resolved in.
 */
import { expect, test } from "bun:test";

import type {
  Document,
  Hyperlink,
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
  joins: Record<string, unknown>,
): ParagraphContent =>
  ({
    type: "insertion",
    info: { id, author: "C", date: `2026-03-04T05:00:0${second}Z` },
    content,
    resolutionJoins: { before: 0, after: 0, remove: 0, ...joins },
  }) as ParagraphContent;

const documentOf = (content: Paragraph[]): Document => ({
  package: { document: { content } },
});

test("a bookmark kept in a link stays in it across plain-run text typed beside the link, in every order", () => {
  // A link holding a bookmark (1); text typed at its start twice (2, 3);
  // then plain-run text typed after the first, beside the link (4).
  const tracked = documentOf([
    {
      type: "paragraph",
      paraId: "00000001",
      content: [
        inserted(3, 2, [link([text("x")])], { after: 4 }),
        inserted(4, 3, [text("a")], {
          acceptance: "merge-plain-runs",
        }),
        inserted(2, 1, [link([text("x")])], { after: 4 }),
        inserted(
          1,
          0,
          [link([text("a"), { type: "bookmarkStart", id: 1, name: "_Link" }])],
          {},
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
