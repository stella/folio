/**
 * Content that cuts a record keeps its cut whichever order its revisions are
 * resolved in. A link inserted inside a link splits it: it is no piece of
 * that link, so no join of the link reaches into it, and accepting it keeps
 * it apart from the pieces in every order. A paragraph split inside an
 * insertion that itself cut a link rejoins, once that insertion is rejected,
 * only as deep as the insertion's own cut. A bookmark kept inside a link
 * stays in it when text inserted inside that link before it is accepted, in
 * every order. An insertion that cut a record, with text made inside it and a
 * later paragraph split taking the record's first piece away, rejoins that
 * record once everything is rejected, in every order.
 */
import { expect, test } from "bun:test";

import type {
  Document,
  Hyperlink,
  InlineWrapper,
  ParagraphContent,
  Run,
} from "../../model/document";
import { applyDocumentOp } from "../apply";
import {
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const NEW_IDS = {
  revision: [700, 701, 702, 703, 704, 705, 706, 707],
  control: [800, 801, 802],
};

const apply = (document: Document, op: DocumentOp): Document => {
  const applied = applyDocumentOp(document, op);
  if (applied.isErr()) throw applied.error;
  return applied.value.document;
};

const resolve = (
  document: Document,
  ids: readonly number[],
  decision: RevisionDecision,
): Document =>
  ids.length === 0
    ? document
    : apply(document, {
        type: "resolveRevision",
        story: OP_STORIES.MAIN,
        revisionIds: ids,
        decision,
      });

const revision = (id: number, second: number) => ({
  id,
  author: "C",
  date: `2026-03-04T05:00:0${second}Z`,
});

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

const text = (value: string): Run => ({
  type: "run",
  content: [{ type: "text", text: value }],
});

const documentOf = (content: ParagraphContent[]): Document => ({
  package: {
    document: {
      content: [{ type: "paragraph", paraId: "00000001", content }],
    },
  },
});

const permutations = <T>(items: readonly T[]): T[][] =>
  items.length <= 1
    ? [[...items]]
    : items.flatMap((item, index) =>
        permutations(items.filter((_, at) => at !== index)).map((rest) =>
          [item].concat(rest),
        ),
      );

/**
 * The body each way of resolving `groups` with `decisions` gives: one
 * revision group at a time in every order, and the accepted and rejected
 * groups as two batches in either order.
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

test("a link inserted inside a link stays apart from its pieces in every order", () => {
  // Text goes in at the link's start, then an empty link goes in after it.
  const withText = apply(documentOf([link([bidi([text("a")])])]), {
    type: "insertText",
    at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 },
    text: "x",
    runProps: INHERIT_RUN_PROPS,
    newIds: NEW_IDS,
    revision: revision(1, 0),
  });
  const tracked = apply(withText, {
    type: "insertContent",
    at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 1 },
    slice: { content: [link([])], openStart: 0, openEnd: 0 },
    newIds: NEW_IDS,
    revision: revision(2, 1),
  });
  const accepted = [
    REVISION_DECISIONS.ACCEPT,
    REVISION_DECISIONS.ACCEPT,
  ] as const;
  for (const [order, content] of everyOrder(tracked, [[1], [2]], accepted))
    expect({ order, content }).toEqual({
      order,
      content: [
        {
          type: "paragraph",
          paraId: "00000001",
          content: [
            link([bidi([text("x")])]),
            link([]),
            link([bidi([text("a")])]),
          ],
        },
      ],
    });
});

test("a split inside an insertion that cut a link rejoins only that link once both are rejected", () => {
  // Text goes in after an empty wrapper in a link, cutting the link; a
  // paragraph split then goes in inside that text, and more text before it.
  const withText = apply(documentOf([link([bidi([]), bidi([text("b")])])]), {
    type: "insertContent",
    at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 },
    slice: { content: [text("aa")], openStart: 0, openEnd: 0 },
    newIds: NEW_IDS,
    revision: revision(1, 0),
  });
  const split = apply(withText, {
    type: "splitBlock",
    at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 1 },
    newBlockId: "10000000",
    newIds: NEW_IDS,
    revision: revision(2, 1),
  });
  const tracked = apply(split, {
    type: "insertText",
    at: { story: OP_STORIES.MAIN, blockId: "10000000", offset: 0 },
    text: "x",
    runProps: INHERIT_RUN_PROPS,
    newIds: NEW_IDS,
    revision: revision(3, 2),
  });
  const rejected = [
    REVISION_DECISIONS.REJECT,
    REVISION_DECISIONS.REJECT,
    REVISION_DECISIONS.REJECT,
  ] as const;
  // The text's two pieces, one in each paragraph, go together.
  for (const [order, content] of everyOrder(
    tracked,
    [[1, 700], [2], [3]],
    rejected,
  ))
    expect({ order, content }).toEqual({
      order,
      content: [
        {
          type: "paragraph",
          paraId: "00000001",
          content: [link([bidi([]), bidi([text("b")])])],
        },
      ],
    });
});

test("a bookmark kept in a link stays in it with text accepted inside the link, in every order", () => {
  // A link holding a bookmark goes in; then text goes in at its start, twice.
  const inserted = apply(documentOf([]), {
    type: "insertContent",
    at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 },
    slice: {
      content: [
        link([text("a"), { type: "bookmarkStart", id: 1, name: "_Link" }]),
      ],
      openStart: 0,
      openEnd: 0,
    },
    newIds: NEW_IDS,
    revision: revision(1, 0),
  });
  const insertX = (document: Document, id: number, second: number) =>
    apply(document, {
      type: "insertText",
      at: { story: OP_STORIES.MAIN, blockId: "00000001", offset: 0 },
      text: "x",
      runProps: INHERIT_RUN_PROPS,
      newIds: NEW_IDS,
      revision: revision(id, second),
    });
  const tracked = insertX(insertX(inserted, 2, 1), 3, 2);
  const decisions = [
    REVISION_DECISIONS.REJECT,
    REVISION_DECISIONS.REJECT,
    REVISION_DECISIONS.ACCEPT,
  ] as const;
  for (const [order, content] of everyOrder(
    tracked,
    [[1], [2], [3]],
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

test("an insertion cut across a later paragraph split rejoins its record once everything is rejected", () => {
  // Text and a bookmark went in inside a bidi wrapper, cutting it (1, two
  // pieces); a paragraph split then took the first piece away (2); text went
  // in inside the insertion (3).
  const made = (id: number, second: number) => ({
    id,
    author: "C",
    date: `2026-03-04T05:00:0${second}Z`,
  });
  const tracked: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "10000000",
            content: [bidi([text("a")])],
            pPrMark: { kind: "ins", info: made(2, 1), resolutionJoin: 0 },
          },
          {
            type: "paragraph",
            paraId: "00000001",
            content: [
              {
                type: "insertion",
                info: made(1, 0),
                content: [text("q")],
                resolutionJoins: { before: 0, after: 0, remove: 3 },
              },
              {
                type: "insertion",
                info: made(3, 2),
                content: [text("x")],
                resolutionJoins: { before: 3, after: 2, remove: 2 },
              },
              {
                type: "insertion",
                info: made(4, 0),
                content: [{ type: "bookmarkStart", id: 1, name: "_Ref1" }],
                resolutionJoins: { before: 0, after: 0, remove: 3 },
              },
              bidi([text("z")]),
            ],
          },
        ],
      },
    },
  };
  const rejected = [
    REVISION_DECISIONS.REJECT,
    REVISION_DECISIONS.REJECT,
    REVISION_DECISIONS.REJECT,
  ] as const;
  for (const [order, content] of everyOrder(
    tracked,
    [[1, 4], [2], [3]],
    rejected,
  ))
    expect({ order, content }).toEqual({
      order,
      content: [
        {
          type: "paragraph",
          paraId: "00000001",
          content: [
            bidi([
              text("a"),
              { type: "bookmarkStart", id: 1, name: "_Ref1" },
              text("z"),
            ]),
          ],
        },
      ],
    });
});
