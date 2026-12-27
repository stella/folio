import { describe, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";

import { NO_READER_CAPTURES } from "@stll/docx-core/model";
import {
  createClient,
  createSequencer,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
  paragraphLogicalText,
  REVISION_DECISIONS,
  storyParagraphs,
  type TextPosition,
} from "@stll/docx-core/ops";

import {
  type CanonicalCommit,
  type CanonicalHistoryDrop,
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import type { Document, ParagraphContent, Run } from "../types/document";
import { readModel } from "../types/documentModel";

/*
 * A direct deletion of a suggestion that cut a record makes the record whole,
 * so undoing it puts the cut back. Where somebody else edited there in the
 * meantime, or decided the suggestion, the undo is refused as any other undo
 * is: the deletion stays, the step goes with those beneath it, everyone holds
 * one document, and what is edited afterwards can be undone and redone.
 */

const CUT = "00000001";
const OTHER = "00000002";
const info = (id: number) => ({
  id,
  author: "second",
  date: "2026-01-01T00:00:00Z",
});
const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});
const link = (text: string): ParagraphContent => ({
  type: "hyperlink",
  anchor: "target",
  children: [run(text)],
});
const added = (id: number, text: string, remove = 0): ParagraphContent => ({
  type: "insertion",
  info: info(id),
  content: [run(text)],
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
const documentWith = (content: ParagraphContent[]): Document => ({
  package: {
    readerCaptures: NO_READER_CAPTURES,
    document: {
      content: [
        { type: "paragraph", paraId: CUT, content },
        { type: "paragraph", paraId: OTHER, content: [run("Second")] },
      ],
    },
  },
});
const at = (blockId: string, offset: number): TextPosition => ({
  story: OP_STORIES.MAIN,
  blockId,
  offset,
});
const typed = (blockId: string, offset: number, text: string): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.INSERT_TEXT,
  at: at(blockId, offset),
  text,
  runProps: INHERIT_RUN_PROPS,
});
const deleted = (from: number, to: number): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.DELETE_RANGE,
  from: at(CUT, from),
  to: at(CUT, to),
});
type ReadDocument = Parameters<typeof readModel>[0];
const contentOf = (document: ReadDocument) =>
  readModel(document).package.document.content;
const textIn = (document: ReadDocument): string =>
  storyParagraphs(readModel(document).package.document)
    .map(({ paragraph }) => paragraphLogicalText(paragraph))
    .join("|");

const createRoom = (content: () => ParagraphContent[]) => {
  const authority = createSequencer(readModel(documentWith(content())));
  const join = (actor: string) => {
    const session = createCanonicalSession(documentWith(content()), undefined, {
      idLease: authority.grantIdLease(actor).unwrap(),
    }).unwrap();
    const client = createClient(readModel(session.document));
    const drops: CanonicalHistoryDrop[] = [];
    session.onHistoryDrop((drop) => drops.push(drop));
    let state = EditorState.create({
      doc: session.projection.doc,
      selection: TextSelection.atStart(session.projection.doc),
    });
    let seen = 0;
    let sent = 0;
    const publish = (commit: CanonicalCommit): void => {
      state = publishCanonicalProjection({ state, commit, session }).unwrap()
        .state;
    };
    /** Publish a local commit; it waits at the client until sent. */
    const commit = (made: CanonicalCommit): void => {
      publish(made);
      for (const ops of made.batches) {
        client
          .enqueue({
            schema: DOCUMENT_OP_SCHEMA_VERSION,
            opId: `${actor}-${String(sent)}`,
            actor,
            baseRev: client.headRev,
            ops,
          })
          .unwrap();
        sent += 1;
      }
    };
    return {
      session,
      client,
      drops,
      edit: (blockId: string, op: DocumentOp): void =>
        commit(
          session
            .prepareOps(state, [op], {
              type: "text",
              anchor: at(blockId, 0),
              head: at(blockId, 0),
            })
            .unwrap(),
        ),
      undo: (): void => commit(session.prepareUndo(state).unwrap()),
      redo: (): void => commit(session.prepareRedo(state).unwrap()),
      send: (): void => {
        const next = client.nextSubmission();
        if (next === undefined) return;
        const answer = authority.submit(next);
        if (answer.type !== "ack") throw answer.reason;
        client.receiveAck(answer);
      },
      /** Take the room's batches, or only the first `count` not yet seen. */
      receive: (count = Number.POSITIVE_INFINITY): void => {
        for (const broadcast of authority.broadcasts.slice(
          seen,
          seen + count,
        )) {
          seen += 1;
          for (const change of client.receiveBroadcast(broadcast).unwrap()) {
            const prepared = session.prepareRemote(state, change);
            // As a room binding does: a change that leaves nothing is done.
            if (prepared.isErr() && prepared.error.reason === "noChange")
              continue;
            publish(prepared.unwrap());
          }
        }
      },
    };
  };
  const first = join("first");
  const second = join("second");
  const deliver = (): void => {
    while (first.client.pending.length + second.client.pending.length > 0)
      for (const peer of [first, second]) {
        peer.receive();
        peer.send();
        peer.receive();
      }
    for (const peer of [first, second]) peer.receive();
    for (const { session } of [first, second])
      expect(contentOf(session.document)).toEqual(
        contentOf(authority.document),
      );
  };
  return { authority, first, second, deliver };
};

/** The other's own edits after a refusal, and that they undo and redo. */
const expectLaterEditsUndo = (
  { authority, first, deliver }: ReturnType<typeof createRoom>,
  text: string,
): void => {
  expect(textIn(authority.document)).toBe(`${text}|1Second`);
  expect([first.session.canUndo, first.session.canRedo]).toEqual([
    false,
    false,
  ]);
  first.edit(OTHER, typed(OTHER, 0, "N"));
  deliver();
  for (const [step, left] of [
    [first.undo, "1Second"],
    [first.redo, "N1Second"],
    [first.undo, "1Second"],
  ] as const) {
    step();
    deliver();
    expect(textIn(authority.document)).toBe(`${text}|${left}`);
  }
};

describe("undoing a direct deletion that made a cut record whole", () => {
  test("is refused once somebody rejected the suggestion it would bring back", () => {
    const room = createRoom(() => [
      link("abc"),
      added(1, "QRS", 3),
      link("def"),
    ]);
    const { first, second, deliver } = room;
    first.edit(OTHER, typed(OTHER, 0, "1"));
    deliver();
    first.edit(CUT, deleted(2, 7));
    second.edit(CUT, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [1],
      decision: REVISION_DECISIONS.REJECT,
    });
    first.send();
    second.receive();
    second.send();
    // The undo is made before the decision arrives.
    first.receive(1);
    first.undo();
    deliver();
    expect(first.client.notices).toHaveLength(1);
    expect(first.drops).toEqual([{ undo: 1, redo: 1 }]);
    expectLaterEditsUndo(room, "abef");
  });

  const seam = () => [
    run("X"),
    struck(8, "a"),
    added(44, "bcd"),
    added(1, "eee", 2),
    added(4, "f", 2),
    struck(9, "g"),
    run("Y"),
  ];

  test("is refused once somebody typed in the place made whole", () => {
    const room = createRoom(seam);
    const { first, second, deliver } = room;
    first.edit(OTHER, typed(OTHER, 0, "1"));
    deliver();
    first.edit(CUT, deleted(5, 9));
    second.edit(CUT, typed(CUT, 9, "Z"));
    first.send();
    deliver();
    // Dropped as the edit arrives, with the step beneath it.
    expect(first.drops).toEqual([{ undo: 2, redo: 0 }]);
    expectLaterEditsUndo(room, "XabcdZgY");
  });

  test("puts the suggestion back where somebody typed elsewhere", () => {
    const { authority, first, second, deliver } = createRoom(seam);
    first.edit(CUT, deleted(5, 9));
    second.edit(CUT, typed(CUT, 1, "Z"));
    first.send();
    deliver();
    expect(first.drops).toEqual([]);
    first.undo();
    deliver();
    expect(textIn(authority.document)).toBe("XZabcdeeefgY|Second");
    first.redo();
    deliver();
    expect(textIn(authority.document)).toBe("XZabcdgY|Second");
  });
});

describe("striking across one's own pending text in a room", () => {
  const stamped = (id: number) => ({
    id,
    author: "first",
    date: "2026-01-02T00:00:00Z",
  });
  const struckThrough = (from: number, to: number, id: number): DocumentOp => ({
    type: DOCUMENT_OP_TYPES.DELETE_RANGE,
    from: at(CUT, from),
    to: at(CUT, to),
    revision: stamped(id),
  });
  const strikes: DocumentOp[] = [
    struckThrough(2, 4, 71),
    deleted(1, 2),
    struckThrough(0, 1, 72),
  ];
  const struckIds = (document: ReadDocument): number[] => [
    ...new Set(
      [
        ...JSON.stringify(contentOf(document)).matchAll(
          /"type":"deletion","info":\{"id":(\d+)/gu,
        ),
      ].map(([, id]) => Number(id)),
    ),
  ];

  test("is one change for both, undone and redone, whatever the other types", () => {
    const room = createRoom(() => [link("abc")]);
    const { authority, first, second, deliver } = room;
    first.edit(CUT, {
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: at(CUT, 1),
      text: "Q",
      runProps: INHERIT_RUN_PROPS,
      revision: stamped(70),
    });
    deliver();
    second.edit(OTHER, typed(OTHER, 0, "N"));
    for (const strike of strikes) first.edit(CUT, strike);
    deliver();
    expect(struckIds(authority.document)).toEqual([71]);
    const struckDocument = contentOf(authority.document);
    for (let step = 0; step < strikes.length; step += 1) first.undo();
    deliver();
    expect(textIn(authority.document)).toBe("aQbc|NSecond");
    for (let step = 0; step < strikes.length; step += 1) first.redo();
    deliver();
    expect(contentOf(authority.document)).toEqual(struckDocument);
    second.edit(CUT, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: struckIds(authority.document),
      decision: REVISION_DECISIONS.REJECT,
    });
    deliver();
    expect(contentOf(authority.document)[0]).toEqual(
      contentOf(documentWith([link("abc")]))[0],
    );
  });
});
