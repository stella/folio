import { describe, expect, test } from "bun:test";

import type {
  Deletion,
  Document,
  Insertion,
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
import { decisionsStoppedByLostWaits } from "./lostWaitsOf";

/**
 * A rejected insertion that cut a record leaves its join waiting on the
 * changes beside it. A direct deletion that takes one of them whole leaves
 * its name in the join, and must not stop a decision on the others.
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
const added = (id: number, text: string, remove = 0): Insertion => ({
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
const struck = (id: number, text: string): Deletion => ({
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
/** Every order of accepting and rejecting what is left goes through. */
const expectDecidable = (document: Document): void => {
  expect(decisionsStoppedByLostWaits(document)).toEqual([]);
  const ids = new Set(
    document.package.document.content.flatMap((block) =>
      block.type === "paragraph"
        ? wrappers(block.content).map((node) => node.info.id)
        : [],
    ),
  );
  for (const id of ids)
    for (const decision of Object.values(REVISION_DECISIONS))
      expectDecidable(
        applied(document, {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: [id],
          decision,
        }),
      );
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
    expectDecidable(after);
  });

  test.each([
    ["the struck text before it", 0, 1, "bcdg"],
    ["the struck text after it", 4, 5, "abcd"],
    ["the insertion between them", 1, 4, "ag"],
    ["the struck text after it, with the insertion", 1, 5, "a"],
  ] as const)("after a rejection, %s", (_name, from, to, left) => {
    const rejected = applied(source, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [1, 4],
      decision: REVISION_DECISIONS.REJECT,
    });
    const after = applied(rejected, deletion(from, to));
    expect(textOf(contentOf(after))).toBe(left);
    expectDecidable(after);
  });

  test("a second deletion of what is left applies", () => {
    const first = applied(source, deletion(3, 9));
    const second = applied(first, deletion(0, 2));
    expect(textOf(contentOf(second))).toBe("c");
    expectDecidable(second);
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
      expectDecidable(after);
      return;
    }
    throw new Error("The inserted words stand in a paragraph of their own.");
  });

  test.each([1, 2, 3, 4])(
    "a whole paragraph deleted after a split at %i leaves the rest decidable",
    (offset) => {
      const split = applied(applied(source, deletion(4, 8)), {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        at: { story: OP_STORIES.MAIN, blockId: BLOCK_ID, offset },
        newBlockId: "00000002",
        // Splitting a change needs an id for its second piece.
        newIds: { revision: [50] },
      });
      for (const [blockId, rest] of [
        [BLOCK_ID, "00000002"],
        ["00000002", BLOCK_ID],
      ] as const) {
        const after = applied(split, {
          type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
          story: OP_STORIES.MAIN,
          blockIds: [blockId],
        });
        // The other paragraph's content is not the deletion's to change.
        const left = split.package.document.content.flatMap((block) =>
          block.type === "paragraph" && block.paraId === rest
            ? block.content
            : [],
        );
        expect(contentOf(after)).toEqual(left);
        expectDecidable(after);
      }
    },
  );

  test("a join naming a record that is no such change stays refused", () => {
    const { resolutionJoins: _joins, ...plain } = added(70, "z");
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: BLOCK_ID,
              content: [
                {
                  ...struck(8, "a"),
                  resolutionJoins: {
                    before: 0,
                    after: 0,
                    remove: 0,
                    deferredRemove: [
                      { depth: 1, blockers: [8, 70], edge: "end" },
                    ],
                  },
                },
                plain,
              ],
            },
          ],
        },
      },
    };
    const result = applyDocumentOp(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [8],
      decision: REVISION_DECISIONS.REJECT,
    });
    expect(result.isErr()).toBe(true);
  });
});
