import { describe, expect, test } from "bun:test";

import type { Paragraph, Run } from "../../../model/content";
import { type Document, NO_READER_CAPTURES } from "../../../model/document";
import { DOCUMENT_OP_TYPES, type DocumentOp, OP_STORIES } from "../../types";
import { applyBatch } from "../applyBatch";

/*
 * Every reader of the current operation schema refuses a batch with a field
 * it does not know, so an ordinary edit is sent with exactly the effect it
 * has always had. These bytes are pinned: a change here needs a new schema.
 */

const { MAIN } = OP_STORIES;
const FIRST = "00000001";
const SECOND = "00000002";

const run = (...content: Run["content"]): Run => ({ type: "run", content });
const text = (value: string) => ({ type: "text" as const, text: value });
const PAGE_BREAK = { type: "renderedPageBreak" } as const;
const paragraph = (paraId: string, ...content: Run[]): Paragraph => ({
  type: "paragraph",
  paraId,
  content,
});
const documentOf = (...content: Paragraph[]): Document => ({
  package: { readerCaptures: NO_READER_CAPTURES, document: { content } },
});

const at = (offset: number) => ({ story: MAIN, blockId: FIRST, offset });
const join = (depth: number): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.JOIN_BLOCKS,
  story: MAIN,
  blockId: FIRST,
  nextBlockId: SECOND,
  depth,
});

const PLAIN = documentOf(
  paragraph(FIRST, run(text("one")), run(PAGE_BREAK, text("two"))),
  paragraph(SECOND, run(text("three"))),
);

const EDITS: readonly { name: string; ops: DocumentOp[]; effects: string }[] = [
  {
    name: "typing",
    ops: [
      {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at: at(1),
        slice: { openStart: 0, openEnd: 0, content: [run(text("x"))] },
        newIds: { revision: [], control: [] },
      },
    ],
    effects:
      '[{"type":"insertContent","cutIdentified":false,"paragraphLength":6}]',
  },
  {
    name: "deleting inside a run",
    ops: [{ type: DOCUMENT_OP_TYPES.DELETE_RANGE, from: at(1), to: at(2) }],
    effects: '[{"type":"deleteRange"}]',
  },
  {
    name: "deleting across runs",
    ops: [{ type: DOCUMENT_OP_TYPES.DELETE_RANGE, from: at(1), to: at(5) }],
    effects: '[{"type":"deleteRange"}]',
  },
  {
    name: "formatting inside a run",
    ops: [
      {
        type: DOCUMENT_OP_TYPES.SET_RUN_PROPS,
        from: at(1),
        to: at(2),
        patch: { bold: true },
      },
    ],
    effects:
      '[{"type":"setRunProps","cutRecords":[{"from":{"offset":0,"zeroWidthBefore":0},"to":{"offset":3,"zeroWidthBefore":0}},{"from":{"offset":0,"zeroWidthBefore":0},"to":{"offset":3,"zeroWidthBefore":0}}]}]',
  },
  {
    name: "splitting",
    ops: [
      {
        type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
        at: at(2),
        newBlockId: "00000003",
      },
    ],
    effects: '[{"type":"splitBlock","newHalf":"first"}]',
  },
  {
    name: "joining",
    ops: [join(0)],
    effects: '[{"type":"joinBlocks","firstLength":6}]',
  },
  {
    name: "joining the records at the boundary",
    ops: [join(1)],
    effects: '[{"type":"joinBlocks","firstLength":6}]',
  },
];

describe("sequenced effects on the wire", () => {
  test.each(EDITS)("$name", ({ ops, effects }) => {
    expect(JSON.stringify(applyBatch(PLAIN, ops).unwrap().effects)).toBe(
      effects,
    );
  });

  test("a join counts the zero-width leaves ending its first paragraph", () => {
    const base = documentOf(
      paragraph(FIRST, run(text("one"), PAGE_BREAK)),
      paragraph(SECOND, run(text("three"))),
    );
    expect(JSON.stringify(applyBatch(base, [join(1)]).unwrap().effects)).toBe(
      '[{"type":"joinBlocks","firstLength":3,"firstZeroWidth":1}]',
    );
  });
});
