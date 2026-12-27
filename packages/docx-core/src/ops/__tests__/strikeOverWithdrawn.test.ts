/**
 * Striking a range that holds the author's own pending insertion withdraws
 * that insertion and strikes the text either side of it. The text struck is
 * one change, as the range was: one decision settles it, and rejecting it
 * leaves the paragraph as it was before the insertion.
 */
import { describe, expect, test } from "bun:test";

import type {
  Document,
  ParagraphContent,
  Run,
  TrackedRunContent,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { childNodes, type InlineNode } from "../leaves";
import { isTrackedWrapper } from "../review";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const BLOCK_ID = "00000001";
const TYPED_AT = "2026-10-01T12:00:00Z";
const STRUCK_AT = "2026-10-01T12:01:00Z";
const stamp = (id: number, date = STRUCK_AT, author = "Editor") => ({
  id,
  author,
  date,
});
const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});
const documentOf = (content: ParagraphContent[]): Document => ({
  package: {
    document: { content: [{ type: "paragraph", paraId: BLOCK_ID, content }] },
  },
});
const contentOf = (document: Document): readonly InlineNode[] =>
  document.package.document.content.flatMap((block) =>
    block.type === "paragraph" ? block.content : [],
  );
/** Every tracked change, whatever holds it. */
const changesIn = (nodes: readonly InlineNode[]): InlineNode[] =>
  nodes.flatMap((node) => [
    ...(isTrackedWrapper(node) ? [node] : []),
    ...changesIn(childNodes(node) ?? []),
  ]);
const textOf = (nodes: readonly InlineNode[]): string =>
  nodes
    .map((node) =>
      node.type === "text" ? node.text : textOf(childNodes(node) ?? []),
    )
    .join("");
const at = (offset: number) => ({
  story: OP_STORIES.MAIN,
  blockId: BLOCK_ID,
  offset,
});

/** The document after the ops, whose undoing leaves it as it was. */
const applied = (document: Document, ops: readonly DocumentOp[]): Document => {
  const result = applyDocumentOps(document, ops).unwrap();
  const undone = applyDocumentOps(result.document, result.inverse).unwrap();
  expect(undone.document).toStrictEqual(document);
  return result.document;
};
const decided = (document: Document, decision: RevisionDecision): Document => {
  const [change] = changesIn(contentOf(document));
  if (change === undefined || !isTrackedWrapper(change))
    throw new TypeError("No tracked change.");
  return applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [change.info.id],
    decision,
  }).unwrap().document;
};
const typed = (offset: number): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.INSERT_TEXT,
  at: at(offset),
  text: "Q",
  runProps: INHERIT_RUN_PROPS,
  revision: stamp(1, TYPED_AT),
});
const struck = (from: number, to: number, id: number): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.DELETE_RANGE,
  from: at(from),
  to: at(to),
  revision: stamp(id),
});
/** The strike as an editor sends it: from the end, the insertion outright. */
const strikeOver = (offset: number, to: number, from = 0): DocumentOp[] => [
  struck(offset + 1, to, 2),
  {
    type: DOCUMENT_OP_TYPES.DELETE_RANGE,
    from: at(offset),
    to: at(offset + 1),
  },
  struck(from, offset, 3),
];

const CONTAINERS: [string, () => ParagraphContent[]][] = [
  ["plain text", () => [run("abcd")]],
  [
    "a link",
    () => [{ type: "hyperlink", anchor: "target", children: [run("abcd")] }],
  ],
  [
    "a content control",
    () => [
      {
        type: "inlineSdt",
        properties: { sdtType: "plainText", id: 40, tag: "party" },
        content: [run("abcd")],
      },
    ],
  ],
];

describe("a strike over the author's own pending insertion", () => {
  for (const [name, content] of CONTAINERS)
    test.each([
      [1, 5],
      [1, 4],
      [2, 5],
      [3, 5],
    ])(`in ${name}, typed at %i, struck to %i, is one change`, (offset, to) => {
      const source = documentOf(content());
      const document = applied(
        applied(source, [typed(offset)]),
        strikeOver(offset, to),
      );
      expect(changesIn(contentOf(document))).toHaveLength(1);
      expect(decided(document, REVISION_DECISIONS.REJECT)).toStrictEqual(
        source,
      );
      const accepted = contentOf(decided(document, REVISION_DECISIONS.ACCEPT));
      expect(changesIn(accepted)).toEqual([]);
      expect(textOf(accepted)).toBe("abcd".slice(to - 1));
    });
});

describe("a strike that leaves text on both sides of a pending insertion", () => {
  for (const [name, content] of CONTAINERS)
    test.each([
      [2, 1, 4],
      [1, 0, 3],
      [2, 0, 4],
      [2, 1, 5],
      [3, 1, 5],
      [3, 2, 5],
    ])(
      `in ${name}, typed at %i, struck from %i to %i, joins what is left`,
      (offset, from, to) => {
        const source = documentOf(content());
        const document = applied(
          applied(source, [typed(offset)]),
          strikeOver(offset, to, from),
        );
        expect(changesIn(contentOf(document))).toHaveLength(1);
        expect(decided(document, REVISION_DECISIONS.REJECT)).toStrictEqual(
          source,
        );
        const accepted = contentOf(
          decided(document, REVISION_DECISIONS.ACCEPT),
        );
        expect(textOf(accepted)).toBe(
          `${"abcd".slice(0, from)}${"abcd".slice(to - 1)}`,
        );
        expect(accepted.filter(({ type }) => type !== "run").length).toBe(
          name === "plain text" ? 0 : 1,
        );
      },
    );
});

describe("two strikes that stay two changes", () => {
  const struckText = (
    id: number,
    text: string,
    blockers?: readonly number[],
    edge: "start" | "end" = "start",
    author = "Editor",
  ): ParagraphContent => ({
    type: "deletion",
    info: stamp(id, STRUCK_AT, author),
    content: [run(text)] satisfies TrackedRunContent[],
    resolutionJoins: {
      before: 0,
      after: 0,
      remove: 0,
      ...(blockers && { deferredRemove: [{ depth: 2, blockers, edge }] }),
    },
  });
  /** Strikes the text before a deletion that stands there already. */
  const changesAfterStrike = (beside: ParagraphContent): number =>
    changesIn(
      contentOf(
        applied(documentOf([run("a"), beside, run("z")]), [struck(0, 1, 3)]),
      ),
    ).length;

  test("one waiting for the other alone joins it", () => {
    expect(changesAfterStrike(struckText(2, "bc", [2]))).toBe(1);
  });
  test.each([
    ["the join waits on a third change too", struckText(2, "bc", [2, 9])],
    ["the join stands at the far edge", struckText(2, "bc", [2], "end")],
    ["another author struck the text", struckText(2, "bc", [2], "start", "B")],
  ])("%s", (_name, beside) => {
    expect(changesAfterStrike(beside)).toBe(2);
  });
});
