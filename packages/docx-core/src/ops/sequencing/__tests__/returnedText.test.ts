/**
 * Text of a refused batch waits in the client until its author's session types
 * it again. It is offered once, only when the authority settled the batch, and
 * only while there is a place for it.
 */

import { panic } from "better-result";
import { expect, test } from "bun:test";

import { itemAt } from "../../../../../../test/itemAt";
import {
  type BlockContent,
  type Document,
  NO_READER_CAPTURES,
  type Paragraph,
} from "../../../model/document";
import { storyParagraphs } from "../../blocks";
import { paragraphLogicalText } from "../../offsets";
import { storyBody } from "../../stories";
import { captureStoryParts } from "../../storyLifecycle";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
  type OpStory,
} from "../../types";
import { createClient } from "../client";
import { clientOver } from "../clientOver";
import {
  BATCH_REJECTION_REASONS,
  BatchRejection,
  type DocumentBatch,
} from "../envelope";
import { SEQUENCING_KERNEL } from "../kernel";
import { type ReturningText, textOf } from "../returningText";
import { type BatchReject, createSequencer } from "../sequencer";

const HOME = "10000001";
const NEXT = "10000002";
const HEADER: OpStory = { kind: "header", rId: "rIdHeader" };
const NOTE: OpStory = { kind: "footnote", id: 7 };

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const row = (paraId: string) => ({
  type: "tableRow" as const,
  cells: [{ type: "tableCell" as const, content: [paragraph(paraId, "cell")] }],
});

const body = (...content: BlockContent[]): Document => ({
  package: { readerCaptures: NO_READER_CAPTURES, document: { content } },
});

const batch = (
  opId: string,
  ops: readonly DocumentOp[],
  baseRev = 0,
): DocumentBatch => ({
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId,
  actor: opId.startsWith("own") ? "writer" : "other",
  baseRev,
  ops,
});

const typing = (
  text: string,
  {
    story = OP_STORIES.MAIN,
    offset = 1,
  }: { story?: OpStory; offset?: number } = {},
): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.INSERT_TEXT,
  at: { story, blockId: HOME, offset },
  text,
  runProps: INHERIT_RUN_PROPS,
});

const refusal = (opId: string): BatchReject => ({
  type: "reject",
  opId,
  reason: new BatchRejection({
    reason: BATCH_REJECTION_REASONS.CONFLICT,
    message: "Refused.",
  }),
  headRev: 0,
});

const textAt = (document: Document) =>
  storyParagraphs(storyBody(document, OP_STORIES.MAIN)).map((held) =>
    paragraphLogicalText(held.paragraph),
  );

/** What the client offers to type again; none of it is typed. */
const offered = (client: ReturnType<typeof createClient>): string[] => {
  const texts: string[] = [];
  client.returnText((text: ReturningText) => {
    texts.push(textOf(text.runs));
    return false;
  });
  return texts;
};

test("a batch the authority accepts after all is not typed again", () => {
  const document = body(paragraph(HOME, "ab"));
  // This client cannot rebase its batch; the authority can.
  const client = clientOver(document, {
    ...SEQUENCING_KERNEL,
    transformBatch: (moved, over, options) =>
      moved.opId === "own"
        ? SEQUENCING_KERNEL.transformBatch(
            batch("own", [
              {
                type: DOCUMENT_OP_TYPES.DELETE_RANGE,
                from: { story: OP_STORIES.MAIN, blockId: HOME, offset: 0 },
                to: { story: OP_STORIES.MAIN, blockId: NEXT, offset: 0 },
              },
            ]),
            over,
            options,
          )
        : SEQUENCING_KERNEL.transformBatch(moved, over, options),
  });
  const sequencer = createSequencer(document);
  client.enqueue(batch("own", [typing("X")]), { typed: true }).unwrap();
  const sent = client.nextSubmission();
  sequencer.submit(batch("other", [typing("Y", { offset: 2 })]));
  client.receiveBroadcast(itemAt(sequencer.broadcasts, -1)).unwrap();
  expect(textAt(client.document)).toEqual(["abY"]);
  expect(client.waitingTexts).toBe(1);
  expect(offered(client)).toEqual([]);
  expect(client.waitingTexts).toBe(1);

  if (sent === undefined) return panic("The batch is in flight.");
  expect(sequencer.submit(sent).type).toBe("ack");
  client.receiveBroadcast(itemAt(sequencer.broadcasts, -1)).unwrap();
  expect(textAt(client.document)).toEqual(["aXbY"]);
  expect(client.document).toEqual(sequencer.document);
  expect(offered(client)).toEqual([]);
  expect(client.waitingTexts).toBe(0);
  expect(client.notices).toEqual([]);
});

test("the same refusal arriving twice gives the text back once", () => {
  const client = createClient(body(paragraph(HOME, "ab")));
  client.enqueue(batch("own", [typing("X")]), { typed: true }).unwrap();
  client.nextSubmission();
  expect(client.receiveReject(refusal("own"))).toHaveLength(1);
  const typed: string[] = [];
  const type = ({ at, runs }: ReturningText): boolean => {
    typed.push(textOf(runs));
    return client
      .enqueue(
        batch(`own-${String(typed.length)}`, [
          typing(textOf(runs), { offset: at.offset }),
        ]),
        { typed: true },
      )
      .isOk();
  };
  client.returnText(type);
  expect(client.receiveReject(refusal("own"))).toEqual([]);
  client.returnText(type);
  expect(typed).toEqual(["X"]);
  expect(textAt(client.document)).toEqual(["aXb"]);
  expect(client.notices).toMatchObject([{ opId: "own", textReturned: true }]);
});

test("a batch nobody typed is not offered", () => {
  const client = createClient(body(paragraph(HOME, "ab")));
  client.enqueue(batch("own", [typing("X")])).unwrap();
  client.nextSubmission();
  client.receiveReject(refusal("own"));
  expect(offered(client)).toEqual([]);
  expect(client.notices).toHaveLength(1);
  expect(client.notices).not.toMatchObject([{ textReturned: true }]);
});

const headed = (): Document => {
  const document = body(paragraph(NEXT, "body"));
  document.package.headers = new Map([
    [
      "rIdHeader",
      {
        type: "header",
        hdrFtrType: "default",
        content: [paragraph(HOME, "head")],
      },
    ],
  ]);
  return document;
};

const noted = (): Document => {
  const document = body(paragraph(NEXT, "body"));
  document.package.footnotes = [
    { type: "footnote", id: 7, content: [paragraph(HOME, "note")] },
  ];
  return document;
};

const withoutParts = (
  document: Document,
  parts: { headers: null } | { footnotes: null },
): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.RESTORE_STORY_PARTS,
  expected: captureStoryParts(document, parts),
  parts,
});

const REMOVALS: readonly {
  what: string;
  document: Document;
  story?: OpStory;
  removal: DocumentOp;
}[] = [
  {
    what: "paragraph",
    document: body(paragraph(HOME, "gone"), paragraph(NEXT, "stays")),
    removal: {
      type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
      story: OP_STORIES.MAIN,
      blockIds: [HOME],
    },
  },
  {
    what: "table row",
    document: body(
      {
        type: "table",
        columnWidths: [2400],
        rows: [row(HOME), row("10000003")],
      },
      paragraph(NEXT, "stays"),
    ),
    removal: {
      type: DOCUMENT_OP_TYPES.DELETE_ROW,
      story: OP_STORIES.MAIN,
      blockId: HOME,
    },
  },
  {
    what: "header",
    document: headed(),
    story: HEADER,
    removal: withoutParts(headed(), { headers: null }),
  },
  {
    what: "note",
    document: noted(),
    story: NOTE,
    removal: withoutParts(noted(), { footnotes: null }),
  },
];

test.each(REMOVALS)(
  "text typed in a $what that stays is offered",
  ({ document, story = OP_STORIES.MAIN }) => {
    const client = createClient(document);
    client
      .enqueue(batch("own", [typing("X", { story })]), { typed: true })
      .unwrap();
    client.nextSubmission();
    client.receiveReject(refusal("own"));
    expect(offered(client)).toEqual(["X"]);
  },
);

test.each(REMOVALS)(
  "text typed in a $what someone removes has no place",
  ({ document, story = OP_STORIES.MAIN, removal }) => {
    const client = createClient(document);
    client
      .enqueue(batch("own", [typing("X", { story })]), { typed: true })
      .unwrap();
    const sent = client.nextSubmission();
    if (sent === undefined) return panic("The batch is in flight.");
    const sequencer = createSequencer(document);
    expect(sequencer.submit(batch("other", [removal])).type).toBe("ack");
    client.receiveBroadcast(itemAt(sequencer.broadcasts, -1)).unwrap();
    const answer = sequencer.submit(sent);
    if (answer.type === "ack") return panic("The place is gone.");
    client.receiveReject(answer);
    expect(offered(client)).toEqual([]);
    expect(client.waitingTexts).toBe(0);
    expect(client.document).toEqual(sequencer.document);
    expect(client.notices).toHaveLength(1);
    expect(client.notices).not.toMatchObject([{ textReturned: true }]);
  },
);
