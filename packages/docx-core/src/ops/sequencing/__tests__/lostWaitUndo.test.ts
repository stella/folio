import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import {
  type Document,
  NO_READER_CAPTURES,
  type ParagraphContent,
  type Run,
  type TrackedRunContent,
} from "../../../model/document";
import {
  decisionsStoppedByLostWaits,
  waitsIn,
} from "../../__tests__/lostWaitsOf";
import { applyDocumentOp } from "../../apply";
import { storyParagraphs } from "../../blocks";
import { equalForStaleness } from "../../equality";
import { childNodes, type InlineNode } from "../../leaves";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  REVISION_DECISIONS,
} from "../../types";
import { createClient } from "../client";
import { createSequencer } from "../sequencer";

/**
 * A deletion that takes a change a join in another paragraph waits on leaves
 * that paragraph as it is. Another person's edit there, before, during or
 * after it, is taken, the deletion can be undone, and the changes left can be
 * decided.
 */

const { MAIN } = OP_STORIES;
const NEAR = "00000001";
const FAR = "00000002";
const LAST = "00000003";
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
const applied = (document: Document, op: DocumentOp): Document =>
  applyDocumentOp(document, op).unwrap().document;
const range = (blockId: string, from: number, to: number): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.DELETE_RANGE,
  from: { story: MAIN, blockId, offset: from },
  to: { story: MAIN, blockId, offset: to },
});
const paragraphs = (document: Document) =>
  storyParagraphs(document.package.document).map(({ paragraph }) => paragraph);
const textOf = (nodes: readonly InlineNode[]): string =>
  nodes
    .map((node) =>
      node.type === "text" ? node.text : textOf(childNodes(node) ?? []),
    )
    .join("");
const textIn = (document: Document): string =>
  paragraphs(document)
    .map(({ content }) => textOf(content))
    .join("|");

/** Struck 8 stands before the split and struck 9 after it; one join waits on both. */
const base = (): Document => {
  const whole: Document = {
    package: {
      readerCaptures: NO_READER_CAPTURES,
      document: {
        content: [
          {
            type: "paragraph",
            paraId: NEAR,
            content: [
              run("One "),
              struck(8, "a"),
              added(44, "bcd"),
              added(1, "eee", 2),
              struck(9, "g"),
              run(" end"),
            ],
          },
          // The last paragraph's id passes to the one before it when it goes.
          { type: "paragraph", paraId: LAST, content: [run("Low")] },
        ],
      },
    },
  };
  const rejected = applied(whole, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: MAIN,
    revisionIds: [1],
    decision: REVISION_DECISIONS.REJECT,
  });
  return applied(rejected, {
    type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
    at: { story: MAIN, blockId: NEAR, offset: 5 },
    newBlockId: FAR,
  });
};

const other = (document: Document) => {
  const holding = (text: string) =>
    paragraphs(document).find(({ content }) => textOf(content) === text)
      ?.paraId ?? panic(`No paragraph reads ${text}.`);
  return { first: holding("One a"), second: holding("bcdg end") };
};
const typed = (blockId: string, offset: number): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
  at: { story: MAIN, blockId, offset },
  slice: { content: [run("Q")], openStart: 0, openEnd: 0 },
});

type Edit = { op: (blockId: string) => DocumentOp; kept: string };
const EDITS: Record<string, Edit> = {
  "types before the struck text": {
    op: (blockId) => typed(blockId, 2),
    kept: "OnQe a|bcdg end|Low",
  },
  "types right before it": {
    op: (blockId) => typed(blockId, 4),
    kept: "One Qa|bcdg end|Low",
  },
  "types after it": {
    op: (blockId) => typed(blockId, 5),
    kept: "One aQ|bcdg end|Low",
  },
  "deletes words before it": {
    op: (blockId) => range(blockId, 0, 2),
    kept: "e a|bcdg end|Low",
  },
};

const expectDecidable = (document: Document): void =>
  expect(decisionsStoppedByLostWaits(document)).toEqual([]);

const DELETIONS: Record<string, (blockId: string) => DocumentOp> = {
  "the struck text": (blockId) => range(blockId, 3, 4),
  "the whole paragraph": (blockId) => ({
    type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
    story: MAIN,
    blockIds: [blockId],
  }),
};

describe("deleting what a join in another paragraph waits on", () => {
  test("the join does reach across the split", () => {
    const { first } = other(base());
    const before = paragraphs(base()).filter(({ paraId }) => paraId === first);
    const { waiting } = waitsIn(before.map(({ content }) => content));
    expect([...waiting.values()].flat()).toContain(9);
  });

  test.each(
    Object.entries(EDITS).flatMap(([name, edit]) =>
      (["after it", "at the same time"] as const).flatMap((when) =>
        Object.entries(DELETIONS).map(
          ([deleted, deletionOf]) =>
            [name, when, deleted, edit, deletionOf] as const,
        ),
      ),
    ),
  )(
    "somebody %s %s as %s goes, and it is undone",
    (_name, when, _deleted, { op, kept }, deletionOf) => {
      const document = base();
      const { first, second } = other(document);
      const room = createSequencer(document);
      const watcher = createClient(document);
      const submit = (actor: string, baseRev: number, ops: DocumentOp[]) => {
        const answer = room.submit({
          schema: DOCUMENT_OP_SCHEMA_VERSION,
          opId: `${actor} ${baseRev}`,
          actor,
          baseRev,
          ops,
        });
        if (answer.type !== "ack") throw answer.reason;
      };
      const deletion = deletionOf(second);
      const { inverse } = applyDocumentOp(document, deletion).unwrap();
      submit("deleter", 0, [deletion]);
      submit("other", when === "after it" ? 1 : 0, [op(first)]);
      expectDecidable(room.document);
      // The undo was made before the other edit arrived.
      submit("deleter", 1, [...inverse]);
      expect(textIn(room.document)).toBe(kept);
      expectDecidable(room.document);
      for (const broadcast of room.broadcasts)
        watcher.receiveBroadcast(broadcast).unwrap();
      expect(equalForStaleness(watcher.document, room.document)).toBe(true);
      for (const id of [8, 44, 9])
        for (const decision of Object.values(REVISION_DECISIONS))
          expectDecidable(
            applied(room.document, {
              type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
              story: MAIN,
              revisionIds: [id],
              decision,
            }),
          );
    },
  );

  test.each(Object.entries(DELETIONS))(
    "somebody's own undo there is taken as %s goes",
    (_deleted, deletionOf) => {
      const document = base();
      const { first, second } = other(document);
      // Their undo states the paragraph's content, the names in it included.
      const edit = applyDocumentOp(document, range(first, 0, 2)).unwrap();
      const paragraph = paragraphs(edit.document).find(
        ({ paraId }) => paraId === first,
      );
      const restoration: DocumentOp = {
        type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
        story: MAIN,
        blockId: first,
        expected: paragraph?.content ?? panic("The paragraph stands."),
        content:
          paragraphs(document).find(({ paraId }) => paraId === first)
            ?.content ?? panic("The paragraph stood."),
      };
      const room = createSequencer(edit.document);
      for (const [actor, op] of [
        ["deleter", deletionOf(second)],
        ["other", restoration],
      ] as const) {
        const answer = room.submit({
          schema: DOCUMENT_OP_SCHEMA_VERSION,
          opId: actor,
          actor,
          baseRev: 0,
          ops: [op],
        });
        expect(answer.type).toBe("ack");
      }
      expect(textIn(room.document)).toStartWith("One a");
      expectDecidable(room.document);
    },
  );
});
