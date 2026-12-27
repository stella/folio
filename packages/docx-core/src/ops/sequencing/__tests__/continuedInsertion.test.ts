/**
 * Text typed into a standing record crosses other edits of its paragraph by
 * its offset, beside the record it continues, and stands on its own under
 * the record's id where a concurrent deletion took the record.
 */

import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { NO_READER_CAPTURES } from "../../../model/content";
import type { Document, ParagraphContent, Run } from "../../../model/document";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type InlineSlice,
  type InsertContentOp,
  OP_STORIES,
} from "../../types";
import { placeAtSharedGap } from "../continuedInsertion";
import type { DocumentBatch } from "../envelope";
import { createSequencer } from "../sequencer";

const at = (offset: number) => ({
  story: OP_STORIES.MAIN,
  blockId: "10000001",
  offset,
  zeroWidthBefore: 0,
});

const INFO = { id: 7, author: "Reviewer", date: "2026-01-01T00:00:00Z" };

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const insertion = (text: string): ParagraphContent => ({
  type: "insertion",
  info: INFO,
  content: [run(text)],
});

/** "ab", a pending insertion of "1" and "cd". */
const base = (): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [
        {
          type: "paragraph",
          paraId: at(0).blockId,
          content: [run("ab"), insertion("1"), run("cd")],
        },
      ],
    },
  },
});

const typed = (offset: number, slice: InlineSlice): InsertContentOp => ({
  type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
  at: at(offset),
  slice,
});

const plain = (text: string): InlineSlice => ({
  content: [run(text)],
  openStart: 0,
  openEnd: 0,
});

const continued = (
  text: string,
  ends: { openStart: number; openEnd: number },
): InlineSlice => ({ content: [insertion(text)], ...ends });

const batch = (actor: string, ops: readonly DocumentOp[]): DocumentBatch => ({
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId: `${actor}-1`,
  actor,
  baseRev: 0,
  ops,
});

/**
 * The paragraph after two batches made at once, the first one first. The
 * first may name a revision of its own.
 */
const sequence = (
  first: (revisionId: number) => readonly DocumentOp[],
  second: readonly DocumentOp[],
) => {
  const sequencer = createSequencer(base());
  const revisionId = sequencer
    .grantIdLease("first")
    .unwrap()
    .blocks.find(({ kind }) => kind === "revision")?.start;
  if (revisionId === undefined) panic("A lease must hold revision ids.");
  const answers: string[] = [
    sequencer.submit(batch("first", first(revisionId))),
    sequencer.submit(batch("second", second)),
  ].map(({ type }) => type);
  const [paragraph] = sequencer.document.package.document.content;
  return {
    answers,
    content: paragraph?.type === "paragraph" ? paragraph.content : undefined,
  };
};

const ACCEPTED = ["ack", "ack"];

describe("text continuing a pending insertion", () => {
  const letter = typed(3, continued("2", { openStart: 1, openEnd: 0 }));

  test.each([
    ["elsewhere", 0],
    ["right before the insertion", 2],
    ["right after the insertion", 3],
  ])("crosses text typed %s in either order", (_, offset) => {
    const other = typed(offset, plain("p"));
    const letterFirst = sequence(() => [letter], [other]);
    expect(letterFirst.answers).toEqual(ACCEPTED);
    expect(sequence(() => [other], [letter])).toEqual(letterFirst);
    expect(
      letterFirst.content?.filter(({ type }) => type === "insertion"),
    ).toHaveLength(1);
  });

  test("stands on its own where the insertion was deleted first", () => {
    const { answers, content } = sequence(
      () => [{ type: DOCUMENT_OP_TYPES.DELETE_RANGE, from: at(2), to: at(3) }],
      [letter],
    );
    expect(answers).toEqual(ACCEPTED);
    expect(content?.find(({ type }) => type === "insertion")).toMatchObject({
      info: INFO,
      content: [run("2")],
    });
  });

  test("goes to the end of text struck around it", () => {
    const { answers, content } = sequence(
      (revisionId) => [
        {
          type: DOCUMENT_OP_TYPES.DELETE_RANGE,
          from: at(0),
          to: at(2),
          revision: { ...INFO, id: revisionId },
        },
      ],
      [typed(1, plain("p"))],
    );
    expect(answers).toEqual(ACCEPTED);
    expect(content?.map(({ type }) => type)).toEqual([
      "deletion",
      "run",
      "insertion",
      "run",
    ]);
  });
});

describe("an insertion that would cut a control and brings no id for it", () => {
  const link = (text: string, anchor: string): ParagraphContent => ({
    type: "hyperlink",
    anchor,
    children: [run(text)],
  });
  const control = (
    id: number,
    content: Extract<ParagraphContent, { type: "inlineSdt" }>["content"],
  ): Extract<ParagraphContent, { type: "inlineSdt" }> => ({
    type: "inlineSdt",
    properties: { sdtType: "richText", id },
    content,
  });
  const STANDING = { type: "hyperlink", anchor: "standing" } as const;
  const standing = (text: string) => ({ ...STANDING, children: [run(text)] });
  const inserted = (
    content: ParagraphContent[],
    pasted: (controlId: number) => ParagraphContent,
  ) => {
    const sequencer = createSequencer({
      package: {
        readerCaptures: NO_READER_CAPTURES,
        document: {
          content: [{ type: "paragraph", paraId: at(0).blockId, content }],
        },
      },
    });
    const controlId = sequencer
      .grantIdLease("first")
      .unwrap()
      .blocks.find(({ kind }) => kind === "control")?.start;
    if (controlId === undefined) panic("A lease must hold control ids.");
    const slice = pasted(controlId);
    const { type } = sequencer.submit(
      batch("first", [
        typed(2, { content: [slice], openStart: 0, openEnd: 0 }),
      ]),
    );
    const [paragraph] = sequencer.document.package.document.content;
    if (paragraph?.type !== "paragraph") panic("The paragraph stands.");
    return { answer: type, slice, content: paragraph.content };
  };

  // A link holds neither a link nor a control, so each goes beside its pieces.
  test.each([
    ["a link", () => link("Q", "pasted")],
    ["a control", (id: number) => control(id, [run("Q")])],
  ] as const)(
    "%s goes into the control, not into the link in it",
    (_, pasted) => {
      const { answer, slice, content } = inserted(
        [control(70, [standing("abcd")])],
        pasted,
      );
      expect(answer).toBe("ack");
      expect(content).toEqual([
        {
          ...control(70, []),
          content: [standing("ab"), slice, standing("cd")],
        },
      ]);
    },
  );

  test("a link goes into the inner of two controls", () => {
    const { answer, slice, content } = inserted(
      [control(70, [control(71, [standing("abcd")])])],
      () => link("Q", "pasted"),
    );
    expect(answer).toBe("ack");
    expect(content).toEqual([
      {
        ...control(70, []),
        content: [
          {
            ...control(71, []),
            content: [standing("ab"), slice, standing("cd")],
          },
        ],
      },
    ]);
  });

  test("a link is refused where a link holds the control", () => {
    const content: ParagraphContent[] = [
      {
        ...STANDING,
        children: [
          {
            type: "inlineWrapper",
            kind: "bidi",
            control: "embedding",
            content: [control(70, [run("abcd")])],
          },
        ],
      },
    ];
    expect(inserted(content, () => link("Q", "pasted"))).toMatchObject({
      answer: "reject",
      content,
    });
  });
});

describe("a gap two insertions share", () => {
  const LEFT = { openStart: 1, openEnd: 0 };
  const RIGHT = { openStart: 0, openEnd: 1 };
  const BOTH = { openStart: 1, openEnd: 1 };
  const place = (op: InlineSlice, over: InlineSlice) =>
    (["before", "after"] as const).map(
      (order) => placeAtSharedGap(typed(3, op), typed(3, over), order)?.order,
    );

  test("text stays against the record it continues", () => {
    expect(place(continued("2", LEFT), plain("p"))).toEqual([
      "before",
      "before",
    ]);
    expect(place(continued("2", RIGHT), plain("p"))).toEqual([
      "after",
      "after",
    ]);
    expect(place(plain("p"), continued("2", LEFT))).toEqual(["after", "after"]);
  });

  test("the sequence decides between two insertions into one record", () => {
    expect(place(continued("2", BOTH), continued("3", BOTH))).toEqual([
      "before",
      "after",
    ]);
  });
});
