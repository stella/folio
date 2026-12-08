/**
 * Markers an earlier rejection kept standing beside the boundaries a removal
 * seam takes stood inside the cut that seam joins, whether the removal joins
 * them itself or a change it deferred on does once rejected: rejecting
 * everything puts them into the joined record in every order.
 */
import { expect, test } from "bun:test";

import { projectReview } from "../../../../../test/reviewProjection";
import type { Document, ParagraphContent } from "../../model/document";
import { applyDocumentOp } from "../apply";
import { OP_STORIES, REVISION_DECISIONS } from "../types";

const reject = (document: Document, ids: readonly number[]): Document => {
  const applied = applyDocumentOp(document, {
    type: "resolveRevision",
    story: OP_STORIES.MAIN,
    revisionIds: ids,
    decision: REVISION_DECISIONS.REJECT,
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

const bidi = (texts: readonly string[]): ParagraphContent => ({
  type: "inlineWrapper",
  kind: "bidi",
  control: "embedding",
  content: [
    { type: "run", content: texts.map((text) => ({ type: "text", text })) },
  ],
});

const linkedBookmark = (id: number): ParagraphContent => ({
  type: "hyperlink",
  rId: "rId9",
  href: "https://example.org",
  children: [{ type: "bookmarkStart", id, name: "_Link" }],
});

const unjoined = { before: 0, after: 0, remove: 0 };

test("markers kept beside a deferred removal seam go into the record it joins, in every order", () => {
  const tracked = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "00000001",
            content: [
              bidi(["a"]),
              {
                type: "insertion",
                info: { id: 3, author: "C", date: "2026-03-04T05:00:02Z" },
                content: [linkedBookmark(2)],
                resolutionJoins: unjoined,
              },
              {
                type: "insertion",
                info: { id: 2, author: "A", date: "2026-03-04T05:00:01Z" },
                content: [bidi(["a"])],
                resolutionJoins: unjoined,
              },
              {
                type: "insertion",
                info: { id: 1, author: "C", date: "2026-03-04T05:00:00Z" },
                content: [linkedBookmark(1)],
                resolutionJoins: { ...unjoined, remove: 3 },
              },
              bidi(["a", "a"]),
            ],
          },
        ],
      },
    },
  } as Document;
  const project = (document: Document) =>
    projectReview({ document, projection: "π′" });
  const atOnce = project(reject(tracked, [1, 2, 3]));
  expect(atOnce).toEqual([
    {
      type: "paragraph",
      content: [
        {
          type: "inlineWrapper",
          kind: "bidi",
          control: "embedding",
          content: [
            { type: "run", content: [{ type: "text", text: "a" }] },
            { type: "bookmarkStart", id: 2, name: "_Link" },
            { type: "bookmarkStart", id: 1, name: "_Link" },
            { type: "run", content: [{ type: "text", text: "aa" }] },
          ],
        },
      ],
    },
  ]);
  for (const order of permutations([3, 1, 2])) {
    let inTurn = tracked;
    for (const id of order) inTurn = reject(inTurn, [id]);
    expect({ order, body: project(inTurn) }).toEqual({ order, body: atOnce });
  }
});
