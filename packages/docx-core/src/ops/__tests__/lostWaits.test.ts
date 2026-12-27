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
  OP_STORIES,
  REVISION_DECISIONS,
} from "../types";

/**
 * A rejected insertion that cut a record leaves its join waiting on the
 * changes beside it. A direct deletion that takes one of them whole must not
 * leave the join waiting on a change the document no longer holds.
 */

const BLOCK_ID = "00000001";
const info = (id: number) => ({
  id,
  author: "Editor",
  date: "2026-10-01T12:00:00Z",
});
const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});
const added = (id: number, text: string, remove = 0): ParagraphContent => ({
  type: "insertion",
  info: info(id),
  content: [run(text)] satisfies TrackedRunContent[],
  resolutionJoins: {
    before: 0,
    after: 0,
    remove,
    acceptance: "merge-plain-runs",
  },
});
const struck = (id: number, text: string): ParagraphContent => ({
  type: "deletion",
  info: info(id),
  content: [run(text)],
  resolutionJoins: { before: 0, after: 0, remove: 0 },
});
const source: Document = {
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: BLOCK_ID,
          content: [
            struck(8, "a"),
            added(44, "bcd"),
            added(1, "eee", 2),
            added(4, "f", 2),
            struck(9, "g"),
          ],
        },
      ],
    },
  },
};
const applied = (document: Document, op: DocumentOp): Document => {
  const result = applyDocumentOp(document, op);
  if (result.isErr()) throw result.error;
  const undone = applyDocumentOps(result.value.document, result.value.inverse);
  if (undone.isErr()) throw undone.error;
  expect(undone.value.document).toStrictEqual(document);
  return result.value.document;
};
const deletion = (from: number, to: number): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.DELETE_RANGE,
  from: { story: OP_STORIES.MAIN, blockId: BLOCK_ID, offset: from },
  to: { story: OP_STORIES.MAIN, blockId: BLOCK_ID, offset: to },
});
const contentOf = (document: Document): readonly InlineNode[] =>
  document.package.document.content.flatMap((block) =>
    block.type === "paragraph" ? block.content : [],
  );
const wrappers = (nodes: readonly InlineNode[]) =>
  nodes.flatMap((node) => (isTrackedWrapper(node) ? [node] : []));
const textOf = (nodes: readonly InlineNode[]): string =>
  nodes
    .map((node) =>
      node.type === "text" ? node.text : textOf(childNodes(node) ?? []),
    )
    .join("");
const expectNoLostWait = (document: Document): void => {
  const standing = wrappers(contentOf(document));
  const ids = new Set(standing.map((node) => node.info.id));
  for (const node of standing)
    for (const { blockers } of node.resolutionJoins?.deferredRemove ?? [])
      expect(blockers.filter((id) => !ids.has(id))).toEqual([]);
};

describe("a direct deletion of what a join waits on", () => {
  test.each([
    ["the struck text after the insertions", 3, 9, "abc"],
    ["the insertions alone", 4, 8, "abcdg"],
    ["the struck text before them, with all it touches", 0, 8, "g"],
    ["everything between the struck texts", 1, 8, "ag"],
  ] as const)("%s", (_name, from, to, left) => {
    const after = applied(source, deletion(from, to));
    expect(textOf(contentOf(after))).toBe(left);
    expectNoLostWait(after);
    const ids = wrappers(contentOf(after)).map((node) => node.info.id);
    for (const decision of [
      REVISION_DECISIONS.ACCEPT,
      REVISION_DECISIONS.REJECT,
    ])
      for (const id of ids)
        expectNoLostWait(
          applied(after, {
            type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
            story: OP_STORIES.MAIN,
            revisionIds: [id],
            decision,
          }),
        );
  });

  test("a second deletion of what is left applies", () => {
    const first = applied(source, deletion(3, 9));
    const second = applied(first, deletion(0, 2));
    expect(textOf(contentOf(second))).toBe("c");
    expectNoLostWait(second);
  });

  test("a join across a paragraph split keeps its changes named", () => {
    const first = applied(source, deletion(4, 8));
    const split = applied(first, {
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: { story: OP_STORIES.MAIN, blockId: BLOCK_ID, offset: 1 },
      newBlockId: "00000002",
    });
    const blocks = split.package.document.content;
    expect(blocks).toHaveLength(2);
    for (const block of blocks) {
      if (block.type !== "paragraph" || block.paraId === undefined) continue;
      if (textOf(block.content) !== "bcdg") continue;
      const after = applied(split, {
        type: DOCUMENT_OP_TYPES.DELETE_RANGE,
        from: { story: OP_STORIES.MAIN, blockId: block.paraId, offset: 0 },
        to: { story: OP_STORIES.MAIN, blockId: block.paraId, offset: 3 },
      });
      expect(textOf(contentOf(after))).toBe("ag");
      expectNoLostWait(after);
      return;
    }
    throw new Error("The inserted words stand in a paragraph of their own.");
  });
});
