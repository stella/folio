import { expect, test } from "bun:test";

import { itemAt } from "../../../../../../test/itemAt";
import { fixtureRelationshipId } from "../../../../../../test/relationshipId";
import {
  type Document,
  type Image,
  NO_READER_CAPTURES,
  type Paragraph,
  type Run,
  type SdtProperties,
} from "../../../model/document";
import { paragraphNumberingReference } from "../../../model/paragraphNumbering";
import { formatParaId } from "../../ids";
import { paragraphLogicalText } from "../../offsets";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  type DocumentOp,
  type OpStory,
} from "../../types";
import { applyBatch } from "../applyBatch";
import { createClient } from "../client";
import { dependentChanges, removalConflict } from "../dependentContent";
import type { DocumentBatch } from "../envelope";
import { createSequencer } from "../sequencer";

const kinds = ["footnote", "endnote", "reply", "box", "image", "row"] as const;
type Part = (typeof kinds)[number];
type Action = "accept" | "reject" | "delete";
const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});
const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [run(text)],
});
const at = (blockId: string, offset: number, story: OpStory = "main") => ({
  blockId,
  offset,
  story,
});
const stamp = (id: number) => ({
  id,
  author: "B",
  date: "2026-01-01T00:00:00Z",
});
const batch = (actor: string, opId: string, op: DocumentOp): DocumentBatch => ({
  actor,
  opId,
  baseRev: 0,
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  ops: [op],
});
const typed = (story: OpStory): DocumentOp => ({
  type: "insertText",
  at: at("00000004", 3, story),
  text: " 30",
  runProps: "inherit",
  revision: stamp(8),
});

function fixture(kind: Part, action: Action) {
  const host = paragraph("00000001", "Pay"),
    body = paragraph("00000004", "net");
  const document: Document = {
    package: {
      readerCaptures: NO_READER_CAPTURES,
      document: { content: [host, paragraph("00000003", "Q")] },
    },
  };
  const ref = run("x");
  let edit: DocumentOp = typed("main");
  switch (kind) {
    case "footnote":
    case "endnote":
      if (kind === "footnote")
        document.package.footnotes = [{ type: kind, id: 1, content: [body] }];
      else document.package.endnotes = [{ type: kind, id: 1, content: [body] }];
      ref.content = [
        { type: kind === "footnote" ? "footnoteRef" : "endnoteRef", id: 1 },
      ];
      edit = typed({ kind, id: 1 });
      break;
    case "box":
      ref.content = [
        {
          type: "shape",
          shape: {
            type: "shape",
            shapeType: "rect",
            size: { width: 10, height: 10 },
            textBody: { content: [body] },
          },
        },
      ];
      break;
    case "image": {
      const image: Image = {
        type: "image",
        rId: fixtureRelationshipId("rId5"),
        size: { width: 914400, height: 457200 },
        wrap: { type: "inline" },
      };
      ref.content = [{ type: "drawing", image }];
      edit = {
        type: "setDrawing",
        at: at("00000001", 3),
        expected: image,
        image: { ...image, size: { width: 457200, height: 228600 } },
      };
      break;
    }
    case "reply":
      document.package.document.comments = [
        { id: 1, author: "A", anchorKind: "range", content: [body] },
      ];
      host.content.push({ type: "commentRangeStart", id: 1 });
      edit = {
        type: "createComment",
        anchor: { kind: "reply", parentId: 1 },
        comment: {
          id: 5200,
          author: "B",
          content: [paragraph("00000005", " 30")],
        },
      };
      break;
    case "row":
      document.package.document.content.splice(1, 0, {
        type: "table",
        columnWidths: [2400],
        rows: [
          {
            type: "tableRow",
            structuralChange: {
              type:
                action === "reject" ? "tableRowInsertion" : "tableRowDeletion",
              info: stamp(7),
            },
            cells: [{ type: "tableCell", content: [body] }],
          },
          {
            type: "tableRow",
            cells: [
              { type: "tableCell", content: [paragraph("00000005", "kept")] },
            ],
          },
        ],
      });
      break;
  }
  if (kind !== "row")
    host.content.push(
      action === "delete"
        ? ref
        : {
            type: action === "reject" ? "insertion" : "deletion",
            info: stamp(7),
            content: [ref],
          },
    );
  if (kind === "reply")
    host.content.push(
      { type: "commentRangeEnd", id: 1 },
      { type: "commentReference", id: 1 },
    );
  const remove = batch(
    "A",
    "remove",
    action === "delete"
      ? { type: "deleteRange", from: at("00000001", 3), to: at("00000001", 4) }
      : {
          type: "resolveRevision",
          story: "main",
          decision: action,
          revisionIds: [7],
        },
  );
  return { document, remove, change: batch("B", "change", edit) };
}

const prior = batch("A", "prior", {
  type: "insertText",
  at: at("00000003", 1),
  text: ".",
  runProps: "inherit",
});
function check(kind: Part, action: Action, queued: boolean) {
  const { document, remove, change } = fixture(kind, action);
  const room = createSequencer(document);
  room.grantIdLease("B").unwrap();
  const reviewer = createClient(document);
  if (queued) {
    reviewer.enqueue(prior).unwrap();
    expect(reviewer.nextSubmission()?.opId).toBe("prior");
  }
  reviewer.enqueue(remove).unwrap();
  const direct = reviewer.nextSubmission();
  for (const request of queued ? [change, prior] : [change]) {
    const answer = room.submit(request);
    expect(answer.type).toBe("ack");
    reviewer
      .receiveBroadcast(itemAt(room.broadcasts, room.headRev - 1))
      .unwrap();
    if (answer.type === "ack" && request === prior) reviewer.receiveAck(answer);
  }
  const before = room.document;
  if (queued) expect(reviewer.nextSubmission()).toBeUndefined();
  else {
    expect(direct).toEqual(remove);
    const answer = room.submit(remove);
    expect(answer.type).toBe("reject");
    if (answer.type === "reject") reviewer.receiveReject(answer);
  }
  expect(reviewer.notices.map((n) => n.opId)).toEqual(["remove"]);
  expect(room.document).toBe(before);
  expect(reviewer.document).toEqual(before);
}

for (const kind of kinds) {
  for (const action of ["accept", "reject", "delete"] as const) {
    if (action === "delete" && kind !== "footnote" && kind !== "endnote")
      continue;
    test(`direct ${action} keeps an intervening ${kind} edit`, () =>
      check(kind, action, false));
    test(`queued ${action} keeps an intervening ${kind} edit`, () =>
      check(kind, action, true));
  }
}

test.each(["accept", "reject", "delete"] as const)(
  "%s after seeing the note restores the full note on undo",
  (action) => {
    const { document, remove, change } = fixture("footnote", action);
    const room = createSequencer(document);
    room.grantIdLease("B").unwrap();
    expect(room.submit(change).type).toBe("ack");
    const seen = room.document;
    const applied = applyBatch(seen, remove.ops).unwrap();
    expect(room.submit({ ...remove, baseRev: 1 }).type).toBe("ack");
    expect(
      room.submit({ ...remove, opId: "undo", baseRev: 2, ops: applied.inverse })
        .type,
    ).toBe("ack");
    expect(room.document).toEqual(seen);
  },
);

test("a reviewer may remove their own concurrent note text", () => {
  const { document, remove, change } = fixture("footnote", "reject");
  const room = createSequencer(document);
  room.grantIdLease("A").unwrap();
  expect(room.submit({ ...change, actor: "A" }).type).toBe("ack");
  expect(room.submit(remove).type).toBe("ack");
});

test.each(["paragraph", "section", "replacement", "agent"] as const)(
  "%s edit removing a note is refused as a whole after note formatting",
  (kind) => {
    const { document, remove } = fixture("footnote", "delete");
    const host = itemAt(document.package.document.content, 0);
    if (host.type !== "paragraph") throw new Error("Missing host");
    if (kind === "section") host.sectionProperties = { pageWidth: 12000 };
    const story = { kind: "footnote", id: 1 } as const;
    const formatting = batch("user:tab2", "format", {
      type: "setRunProps",
      from: at("00000004", 0, story),
      to: at("00000004", 3, story),
      patch: { bold: true },
    });
    let ops: DocumentOp[];
    if (kind === "section")
      ops = [
        {
          type: "replaceBlocks",
          story: "main",
          expected: [host, paragraph("00000003", "Q")],
          blocks: [paragraph("00000003", "Q")],
          sectionBoundaries: "replace",
        },
      ];
    else if (kind === "paragraph")
      ops = [{ type: "deleteBlocks", story: "main", blockIds: ["00000001"] }];
    else
      ops = [
        ...remove.ops,
        {
          type: "insertText",
          at: at("00000001", 3),
          text: " now",
          runProps: "inherit",
        },
      ];
    const request = {
      ...remove,
      actor: kind === "agent" ? "user:agent" : "user:tab1",
      ops,
    };
    expect(createSequencer(document).submit(request)).toMatchObject({
      type: "ack",
    });
    const room = createSequencer(document);
    expect(room.submit(formatting).type).toBe("ack");
    const seen = room.document;
    expect(room.submit(request).type).toBe("reject");
    expect(room.document).toBe(seen);
  },
);

test.each(["open", "resolved"] as const)(
  "a comment changed to %s stays attached",
  (status) => {
    const { document, remove } = fixture("reply", "reject");
    const root = document.package.document.comments?.at(0);
    if (!root) throw new Error("Missing thread");
    root.done = status === "open";
    const room = createSequencer(document);
    expect(
      room.submit(
        batch("B", "status", { type: "setCommentResolution", id: 1, status }),
      ).type,
    ).toBe("ack");
    expect(room.submit(remove).type).toBe("reject");
  },
);

test("moving a reference within the batch keeps the edited note", () => {
  const { document, remove, change } = fixture("footnote", "delete");
  const room = createSequencer(document);
  room.grantIdLease("B").unwrap();
  expect(room.submit(change).type).toBe("ack");
  const notes = room.document.package.footnotes;
  const add: DocumentOp = {
    type: "insertContent",
    at: at("00000003", 1),
    slice: {
      openStart: 0,
      openEnd: 0,
      content: [{ type: "run", content: [{ type: "footnoteRef", id: 1 }] }],
    },
  };
  expect(room.submit({ ...remove, ops: [add, ...remove.ops] }).type).toBe(
    "ack",
  );
  expect(room.document.package.footnotes).toEqual(notes);
});

test("two tabs of the same user need a fresh decision after a note edit", () => {
  const { document, remove, change } = fixture("footnote", "reject");
  const room = createSequencer(document);
  room.grantIdLease("user:previous").unwrap();
  expect(room.submit({ ...change, actor: "user:previous" }).type).toBe("ack");
  const stale = { ...remove, actor: "user:current" };
  expect(room.submit(stale).type).toBe("reject");
  expect(room.submit({ ...stale, opId: "fresh", baseRev: 1 }).type).toBe("ack");
});

test.each(["undo", "redo"] as const)(
  "a stale %s that removes a note leaves its new text intact",
  (action) => {
    const { document, remove, change } = fixture("footnote", "delete");
    const removed = applyBatch(document, remove.ops).unwrap();
    const restored = applyBatch(removed.document, removed.inverse).unwrap();
    const room = createSequencer(restored.document);
    room.grantIdLease("B").unwrap();
    const ops = action === "undo" ? restored.inverse : remove.ops;
    const request = { ...remove, ops, opId: action };
    expect(createSequencer(restored.document).submit(request).type).toBe("ack");
    expect(room.submit(change).type).toBe("ack");
    const edited = room.document;
    expect(room.submit(request).type).toBe("reject");
    expect(room.document).toBe(edited);
    expect(room.submit({ ...prior, baseRev: 1 }).type).toBe("ack");
    const inverse = applyBatch(edited, prior.ops).unwrap().inverse;
    expect(
      room.submit({ ...prior, opId: "undo-next", baseRev: 2, ops: inverse })
        .type,
    ).toBe("ack");
    expect(room.document).toEqual(edited);
  },
);

test.each(["accept", "reject"] as const)(
  "a note added inside a tracked row survives a late %s",
  (action) => {
    const { document, remove } = fixture("row", action);
    const room = createSequencer(document);
    room.grantIdLease("B").unwrap();
    const add = batch("B", "note", {
      type: "addNote",
      at: at("00000004", 1),
      note: {
        type: "footnote",
        id: 1,
        content: [paragraph("00000006", "Important caveat")],
      },
    });
    expect(room.submit(add).type).toBe("ack");
    const before = room.document;
    expect(room.submit(remove).type).toBe("reject");
    expect(room.document).toBe(before);
  },
);

test("accepting a deletion leaves an image added inside it for review", () => {
  const { document, remove, change } = fixture("image", "accept");
  const host = itemAt(document.package.document.content, 0);
  const resize = itemAt(change.ops, 0);
  if (host.type !== "paragraph" || resize.type !== "setDrawing")
    throw new Error("Missing image");
  const tracked = itemAt(host.content, 1);
  if (tracked.type !== "deletion") throw new Error("Missing deletion");
  tracked.content = [run("Pay")];
  const room = createSequencer(document);
  const edit = batch("B", "drawing", {
    type: "insertContent",
    at: at("00000001", 6),
    slice: {
      openStart: 1,
      openEnd: 0,
      content: [
        {
          type: "deletion",
          info: stamp(7),
          content: [
            {
              type: "run",
              content: [{ type: "drawing", image: resize.expected }],
            },
          ],
        },
      ],
    },
  });
  expect(room.submit(edit).type).toBe("ack");
  const before = room.document;
  expect(room.submit(remove).type).toBe("reject");
  expect(room.document).toBe(before);
});

test("a reply on a note stays with its reference", () => {
  const { document, remove } = fixture("footnote", "accept");
  const reply = fixture("reply", "reject");
  const body = document.package.footnotes?.at(0)?.content.at(0);
  if (body?.type !== "paragraph") throw new Error("Missing note");
  body.content.unshift({ type: "commentRangeStart", id: 1 });
  body.content.push(
    { type: "commentRangeEnd", id: 1 },
    { type: "commentReference", id: 1 },
  );
  document.package.document.comments = [
    {
      id: 1,
      author: "A",
      anchorKind: "range",
      content: [paragraph("00000006", "question")],
    },
  ];
  const room = createSequencer(document);
  room.grantIdLease("B").unwrap();
  const op = itemAt(reply.change.ops, 0);
  if (op.type !== "createComment") throw new Error("Missing reply");
  expect(
    room.submit(
      batch("B", "reply", {
        ...op,
        comment: { ...op.comment, content: [paragraph("00000007", "answer")] },
      }),
    ).type,
  ).toBe("ack");
  expect(room.submit(remove).type).toBe("reject");
});

test("a colleague undoing their note edit still calls for a fresh decision", () => {
  const { document, remove, change } = fixture("footnote", "accept");
  const room = createSequencer(document);
  room.grantIdLease("B").unwrap();
  expect(room.submit(change).type).toBe("ack");
  const inverse = applyBatch(document, change.ops).unwrap().inverse;
  expect(
    room.submit({ ...change, baseRev: 1, opId: "undo", ops: inverse }).type,
  ).toBe("ack");
  expect(room.document).toEqual(document);
  expect(room.submit(remove).type).toBe("reject");
});

test.each(["before", "after", "undo"] as const)(
  "row review and rollback with a concurrent note edit (%s)",
  (when) => {
    const decision = when === "before" ? "reject" : "accept";
    const { document, remove } = fixture("footnote", decision);
    const row = fixture("row", decision);
    const table = itemAt(row.document.package.document.content, 1);
    if (table.type !== "table") throw new Error("Missing table");
    const first = itemAt(table.rows, 0);
    first.structuralChange = {
      type: decision === "accept" ? "tableRowDeletion" : "tableRowInsertion",
      info: stamp(9),
    };
    itemAt(first.cells, 0).content = [
      itemAt(document.package.document.content, 0),
    ];
    document.package.document.content[0] = table;
    const room = createSequencer(document);
    room.grantIdLease("B").unwrap();
    const reviewer = createClient(document);
    reviewer.enqueue(remove).unwrap();
    expect(reviewer.nextSubmission()).toEqual(remove);
    const decideRow = () =>
      reviewer
        .enqueue({
          ...batch("A", reviewer.notices.length ? "fresh" : "row", {
            type: "resolveRevision",
            story: "main",
            decision,
            revisionIds: [9],
          }),
          baseRev: reviewer.headRev,
        })
        .unwrap();
    if (when === "before") decideRow();
    expect(
      room.submit(
        batch("B", "typing", {
          type: "insertText",
          at: at("00000004", 3, { kind: "footnote", id: 1 }),
          text: " 30",
          runProps: "inherit",
        }),
      ).type,
    ).toBe("ack");
    reviewer.receiveBroadcast(itemAt(room.broadcasts, 0)).unwrap();
    expect(reviewer.document.package.footnotes ?? []).toHaveLength(0);
    if (when === "undo") {
      reviewer
        .enqueue({
          ...remove,
          opId: "undo",
          baseRev: reviewer.headRev,
          ops: applyBatch(document, remove.ops).unwrap().inverse,
        })
        .unwrap();
      expect(reviewer.document.package.footnotes).toEqual(
        document.package.footnotes,
      );
    }
    if (when !== "before") decideRow();
    const answer = room.submit(remove);
    if (answer.type !== "reject") throw new Error("Expected first refusal");
    reviewer.receiveReject(answer);
    expect(reviewer.nextSubmission()).toBeUndefined();
    expect(reviewer.notices.map((n) => n.opId).toSorted()).toEqual([
      "remove",
      "row",
      ...(when === "undo" ? ["undo"] : []),
    ]);
    expect(reviewer.document).toEqual(room.document);
    if (when === "undo") {
      decideRow();
      const fresh = reviewer.nextSubmission();
      if (!fresh) throw new Error("Missing fresh decision");
      expect(room.submit(fresh).type).toBe("ack");
    }
  },
);

// Two paragraphs, one joining editor and one writer. This checks a single
// transfer into the second paragraph, not a chain of transfers or a restart.
for (const action of ["accept", "reject", "table", "column"] as const) {
  const checkTransfer = (source: string) => {
    const { document, remove } = fixture(
      "row",
      action === "reject" ? "reject" : "accept",
    );
    const table = itemAt(document.package.document.content, 1);
    if (table.type !== "table") throw new Error("Missing table");
    const row = itemAt(table.rows, 0);
    if (action === "table" || action === "column") delete row.structuralChange;
    itemAt(row.cells, 0).content.push(paragraph("00000002", "due"));
    if (action === "column") {
      table.columnWidths?.push(2400);
      table.rows.forEach((r, index) =>
        r.cells.push({
          type: "tableCell",
          content: [paragraph(formatParaId(20 + index), "side")],
        }),
      );
    }
    const a = createClient(document),
      room = createSequencer(document);
    const join = batch("A", "join", {
      type: "joinBlocks",
      story: "main",
      blockId: "00000004",
      nextBlockId: "00000002",
      survivor: "second",
    });
    a.enqueue(join).unwrap();
    expect(a.nextSubmission()).toEqual(join);
    const target = { story: "main", blockId: "00000005" } as const;
    a.enqueue(
      action === "table"
        ? batch("A", "remove", { type: "deleteTable", ...target })
        : action === "column"
          ? batch("A", "remove", { type: "deleteColumn", column: 0, ...target })
          : remove,
    ).unwrap();
    const typing = batch("B", "typing", {
      type: "insertText",
      at: at(source, 2),
      text: " 30",
      runProps: "inherit",
    });
    expect(room.submit(typing).type).toBe("ack");
    a.receiveBroadcast(itemAt(room.broadcasts, 0)).unwrap();
    const reply = room.submit(join);
    if (reply.type !== "ack") throw new Error(reply.reason.message);
    a.receiveBroadcast(itemAt(room.broadcasts, 1)).unwrap();
    a.receiveAck(reply);
    const later = a.nextSubmission();
    if (later) expect(room.submit(later).type).toBe("ack");
    return {
      notice: a.notices.some((n) => n.opId === "remove"),
      retained: JSON.stringify(room.document).includes(" 30"),
    };
  };
  const expected = { notice: true, retained: true };
  test(`review after joining into the edited paragraph (${action})`, () =>
    expect(checkTransfer("00000002")).toEqual(expected));
  test.failing(
    `review after joining the edited paragraph into its neighbor (${action})`,
    () => expect(checkTransfer("00000004")).toEqual(expected),
  );
}

test.each(["row", "footnote"] as const)(
  "visible %s typing beside our own survives an unrelated broadcast without blocking a fresh decision",
  (kind) => {
    const { document, remove } = fixture(kind, "accept");
    const story: OpStory =
      kind === "row" ? "main" : { kind: "footnote", id: 1 };
    const insert = (actor: string, offset: number, text: string) =>
      batch(actor, text, {
        type: "insertText",
        at: at("00000004", offset, story),
        text,
        runProps: "inherit",
      });
    const room = createSequencer(document);
    const a = createClient(document);
    a.enqueue(insert("A", 0, "x")).unwrap();
    const first = a.nextSubmission();
    if (!first) throw new Error("Missing submission");
    const send = (b: DocumentBatch) => {
      const answer = room.submit(b);
      if (answer.type !== "ack") throw new Error(answer.reason.message);
      a.receiveBroadcast(itemAt(room.broadcasts, room.headRev - 1)).unwrap();
      return answer;
    };
    send(insert("B", 3, " 30"));
    expect(JSON.stringify(a.document)).toContain(" 30");
    a.enqueue({ ...remove, baseRev: a.headRev }).unwrap();
    send({ ...prior, actor: "B", baseRev: a.headRev });
    a.receiveAck(send(first));
    const fresh = a.nextSubmission();
    if (!fresh) throw new Error("Missing fresh decision");
    a.receiveAck(send(fresh));
    expect(a.notices).toHaveLength(0);
    expect(a.document).toEqual(room.document);
  },
);

test.each(["footnote", "endnote"] as const)(
  "pasting over a %s with a new note under its number stays guarded",
  (kind) => {
    const { document, change } = fixture(kind, "delete");
    const room = createSequencer(document);
    room.grantIdLease("A").unwrap();
    const story = { kind, id: 1 } as const;
    expect(
      room.submit(
        batch("B", "typing", {
          type: "insertText",
          at: at("00000004", 3, story),
          text: " 30",
          runProps: "inherit",
        }),
      ).type,
    ).toBe("ack");
    const request = {
      ...change,
      actor: "A",
      opId: "paste",
      ops: [
        { type: "deleteRange", from: at("00000001", 0), to: at("00000001", 4) },
        {
          type: "insertText",
          at: at("00000001", 0),
          text: "Fee",
          runProps: "inherit",
        },
        {
          type: "addNote",
          at: at("00000001", 3),
          note: {
            type: kind,
            id: 1,
            content: [paragraph("00000004", "gross")],
          },
        },
      ] satisfies DocumentOp[],
    };
    expect(room.submit(request).type).toBe("reject");
    expect(room.submit({ ...request, opId: "fresh", baseRev: 1 }).type).toBe(
      "ack",
    );
  },
);

test.each(["header", "footer"] as const)(
  "a section break keeps an edited %s visible",
  (kind) => {
    const host = paragraph("00000001", "Pay");
    host.sectionProperties =
      kind === "header"
        ? { headerReferences: [{ type: "default", rId: "rId1" }] }
        : { footerReferences: [{ type: "default", rId: "rId1" }] };
    const document: Document = {
      package: {
        readerCaptures: NO_READER_CAPTURES,
        document: { content: [host, paragraph("00000003", "Q")] },
      },
    };
    document.package[kind === "header" ? "headers" : "footers"] = new Map([
      [
        "rId1",
        {
          type: kind,
          hdrFtrType: "default",
          content: [paragraph("00000004", "net")],
        },
      ],
    ]);
    const room = createSequencer(document);
    room.grantIdLease("B").unwrap();
    expect(
      room.submit(batch("B", "edit", typed({ kind, rId: "rId1" }))).type,
    ).toBe("ack");
    expect(
      room.submit(
        batch("A", "join", {
          type: "joinBlocks",
          story: "main",
          blockId: "00000001",
          nextBlockId: "00000003",
          sectionBoundary: "remove",
        }),
      ).type,
    ).toBe("reject");
  },
);

test.each(["box", "row"] as const)(
  "joining paragraphs in a %s preserves typing in the retired paragraph",
  (kind) => {
    const { document } = fixture(kind, "reject");
    const content = document.package.document.content;
    const host = itemAt(content, 0);
    const table = itemAt(content, 1);
    let body;
    if (table.type === "table") {
      const row = itemAt(table.rows, 0);
      delete row.structuralChange;
      body = itemAt(row.cells, 0).content;
    } else if (host.type === "paragraph") {
      const wrapper = itemAt(host.content, 1);
      if (wrapper.type !== "insertion") throw new Error("Missing box");
      const node = itemAt(wrapper.content, 0);
      if (node.type !== "run") throw new Error("Missing run");
      const leaf = itemAt(node.content, 0);
      if (leaf.type === "shape") body = leaf.shape.textBody?.content;
      host.content = [node];
    }
    if (!body) throw new Error("Missing body");
    body.push(paragraph("00000002", "due"));
    const room = createSequencer(document);
    expect(
      room.submit(
        batch("B", "typing", {
          type: "insertText",
          at: at("00000004", 2),
          text: " 30",
          runProps: "inherit",
        }),
      ).type,
    ).toBe("ack");
    const join = batch("A", "join", {
      type: "joinBlocks",
      story: "main",
      blockId: "00000004",
      nextBlockId: "00000002",
    });
    const joined = applyBatch(room.document, join.ops).unwrap();
    expect(
      dependentChanges(room.document, joined.document, join.ops).removed.size,
    ).toBe(0);
    // The box join has no sequenced effect yet. Check the guard above,
    // independently of whether that effect can be broadcast.
    if (kind === "row") expect(room.submit(join).type).toBe("ack");
  },
);

test("an unknown nested node cannot be silently removed", () => {
  const { document } = fixture("row", "reject");
  const after = structuredClone(document);
  const table = itemAt(document.package.document.content, 1);
  if (table.type !== "table") throw new Error("Missing table");
  Object.assign(itemAt(itemAt(itemAt(table.rows, 0).cells, 0).content, 0), {
    type: "futureBlock",
  });
  after.package.document.content.splice(1, 1);
  expect(
    removalConflict(dependentChanges(document, after).removed, []),
  ).toBeDefined();
});

test("reusing both comment and paragraph ids does not preserve the edited thread", () => {
  const { document } = fixture("reply", "reject");
  const room = createSequencer(document);
  room.grantIdLease("A").unwrap();
  expect(
    room.submit(
      batch("B", "edit", {
        type: "updateCommentContent",
        id: 1,
        content: [paragraph("00000004", "net 30")],
      }),
    ).type,
  ).toBe("ack");
  const request = {
    ...batch("A", "replace", { type: "deleteComment", scope: "thread", id: 1 }),
    ops: [
      { type: "deleteComment", scope: "thread", id: 1 },
      {
        type: "createComment",
        anchor: {
          kind: "range",
          from: at("00000001", 0),
          to: at("00000001", 2),
        },
        comment: {
          id: 1,
          author: "A",
          content: [paragraph("00000004", "gross")],
        },
      },
    ] satisfies DocumentOp[],
  };
  expect(room.submit(request).type).toBe("reject");
  expect(room.submit({ ...request, baseRev: 1, opId: "fresh" })).toMatchObject({
    type: "ack",
  });
});

// Paired deletion and insertion as produced by replaceInBlock.
test("forty numbered replacements stay reviewable while a colleague edits other parts", () => {
  const terms = [
    ["deliver the ordered goods within", "30", "20"],
    ["acknowledge a complaint within", "10", "5"],
    ["keep inspection records for", "365", "730"],
    ["notify the buyer of a delay within", "4", "2"],
    ["replace a defective item within", "14", "7"],
    ["return loaned equipment within", "21", "14"],
    ["send the final invoice within", "15", "10"],
    ["submit a quarterly forecast at least", "10", "20"],
    ["provide an audit report within", "60", "45"],
    ["respond to a warranty claim within", "8", "3"],
  ] as const;

  const content = [
    "Equipment",
    "Spare parts",
    "Consumables",
    "Support",
  ].flatMap((title, group) =>
    terms.map(([obligation, old, next], index) => {
      const i = group * 10 + index;
      const clause = paragraph(
        formatParaId(1001 + i),
        title + " — The supplier shall " + obligation + " ",
      );
      clause.formatting = {
        numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }),
      };
      clause.content.push(
        { type: "deletion", info: stamp(2 * i + 1), content: [run(old)] },
        { type: "insertion", info: stamp(2 * i + 2), content: [run(next)] },
        run(" days of the relevant notice."),
      );
      return clause;
    }),
  );
  const doc: Document = {
    package: {
      readerCaptures: NO_READER_CAPTURES,
      document: { content },
      numbering: {
        abstractNums: [
          {
            abstractNumId: 1,
            levels: [{ ilvl: 0, numFmt: "decimal", lvlText: "%1." }],
          },
        ],
        nums: [{ numId: 1, abstractNumId: 1 }],
      },
    },
  };
  const p = (n: number, text: string) =>
    paragraph(formatParaId(1000 + n), text);
  const host = p(50, "General terms");
  host.content.unshift({ type: "commentRangeStart", id: 2 });
  host.content.push(
    { type: "commentRangeEnd", id: 2 },
    { type: "commentReference", id: 2 },
    { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
  );
  doc.package.document.content.push(
    host,
    {
      type: "table",
      columnWidths: [2400],
      rows: [
        {
          type: "tableRow",
          cells: [{ type: "tableCell", content: [p(53, "Schedule")] }],
        },
      ],
    },
    p(55, "Signatures"),
  );
  doc.package.document.comments = [
    { id: 2, author: "B", anchorKind: "range", content: [p(51, "Draft")] },
  ];
  doc.package.footnotes = [
    { type: "footnote", id: 1, content: [p(52, "Note")] },
  ];
  doc.package.headers = new Map([
    [
      "rIdH",
      { type: "header", hdrFtrType: "default", content: [p(54, "Annex")] },
    ],
  ]);
  doc.package.document.finalSectionProperties = {
    headerReferences: [{ type: "default", rId: "rIdH" }],
  };

  const room = createSequencer(doc);
  for (let i = 0; i < 40; i++) {
    const baseRev = room.headRev;
    const which = i % 4;
    const stories: OpStory[] = [
      { kind: "footnote", id: 1 },
      "main",
      { kind: "header", rId: "rIdH" },
      "main",
    ];
    const story = itemAt(stories, which);
    const blockId = formatParaId(itemAt([1052, 1051, 1054, 1053], which));
    const edit: DocumentOp =
      which === 1
        ? {
            type: "updateCommentContent",
            id: 2,
            content: [p(51, "Revised " + i)],
          }
        : {
            type: "insertText",
            at: at(blockId, 1, story),
            text: "!",
            runProps: "inherit",
          };
    const request = batch("B", "edit" + i, edit);
    expect(room.submit({ ...request, baseRev }).type).toBe("ack");
    const decision = batch("A", "review" + i, {
      type: "resolveRevision",
      story: "main",
      decision: "accept",
      revisionIds: [2 * i + 1, 2 * i + 2],
    });
    expect(room.submit({ ...decision, baseRev }).type).toBe("ack");
  }
});

test("two copies of the same picture can call for a fresh decision", () => {
  const { document, change, remove } = fixture("image", "reject");
  const host = itemAt(document.package.document.content, 0);
  const resize = itemAt(change.ops, 0);
  if (host.type !== "paragraph" || resize.type !== "setDrawing")
    throw new Error("Missing picture");
  host.content.splice(1, 0, {
    type: "run",
    content: [{ type: "drawing", image: resize.expected }],
  });
  const room = createSequencer(document);
  expect(room.submit(change).type).toBe("ack");
  expect(room.submit(remove).type).toBe("reject");
  expect(room.submit({ ...remove, baseRev: 1, opId: "fresh" }).type).toBe(
    "ack",
  );
});

test("undoing Enter in a table cell retains the other writer's typing", () => {
  const { document } = fixture("row", "reject");
  const table = itemAt(document.package.document.content, 1);
  if (table.type !== "table") throw new Error("Missing table");
  delete itemAt(table.rows, 0).structuralChange;
  const split = applyBatch(document, [
    {
      type: "splitBlock",
      at: at("00000004", 2),
      newBlockId: "00000002",
      newHalf: "first",
    },
  ]).unwrap();
  const room = createSequencer(split.document);
  const edit = batch("B", "typing", {
    type: "insertText",
    at: at("00000002", 1),
    text: "X",
    runProps: "inherit",
  });
  expect(room.submit(edit).type).toBe("ack");
  expect(room.submit({ ...prior, ops: split.inverse }).type).toBe("ack");
  const joined = itemAt(room.document.package.document.content, 1);
  if (joined.type !== "table") throw new Error("Missing table");
  const cell = itemAt(itemAt(joined.rows, 0).cells, 0);
  expect(cell.content).toHaveLength(1);
  const combined = itemAt(cell.content, 0);
  if (combined.type !== "paragraph") throw new Error("Missing cell paragraph");
  expect(paragraphLogicalText(combined)).toBe("nXet");
});

test.each([
  "replace one",
  "delete one",
  "replace all",
  "delete thread",
] as const)(
  "an intervening comment edit precludes a stale operation to %s",
  (kind) => {
    const { document } = fixture("reply", "reject");
    const first = paragraph("00000004", "First");
    const last = paragraph("00000006", "Last");
    itemAt(document.package.document.comments ?? [], 0).content = [first, last];
    const room = createSequencer(document);
    const edit = batch("B", "typing", {
      type: "updateCommentContent",
      id: 1,
      content: [paragraph("00000004", "Changed"), last],
    });
    expect(room.submit(edit).type).toBe("ack");
    const request = batch(
      "A",
      "review",
      kind === "delete thread"
        ? { type: "deleteComment", scope: "thread", id: 1 }
        : {
            type: "updateCommentContent",
            id: 1,
            content:
              kind === "delete one"
                ? [last]
                : [
                    paragraph("00000004", "New"),
                    kind === "replace one"
                      ? last
                      : paragraph("00000006", "New end"),
                  ],
          },
    );
    const refusal = room.submit(request);
    if (refusal.type !== "reject")
      throw new Error("Expected conflicting comment writes");
    expect(refusal.reason.reason).toBe("partConflict");
    expect(room.submit({ ...request, baseRev: 1, opId: "fresh" }).type).toBe(
      "ack",
    );
  },
);

test.each(["reply", "footnote", "endnote"] as const)(
  "an image and a box inside a %s stay in the removal check",
  (kind) => {
    const { document } = fixture(kind, "reject");
    const { comments } = document.package.document;
    const notes =
      kind === "footnote"
        ? document.package.footnotes
        : document.package.endnotes;
    const body =
      kind === "reply" ? comments?.at(0)?.content : notes?.at(0)?.content;
    if (!body) throw new Error("Missing attachment");
    const inner = itemAt(body, 0);
    if (inner.type !== "paragraph") throw new Error("Missing paragraph");
    const resize = itemAt(fixture("image", "reject").change.ops, 0);
    if (resize.type !== "setDrawing") throw new Error("Missing image");
    const drawing = resize.expected;
    const nested = paragraph("0000000A", "Original");
    inner.content.push({
      type: "run",
      content: [
        { type: "drawing", image: drawing },
        {
          type: "shape",
          shape: {
            type: "shape",
            shapeType: "textBox",
            size: { width: 10, height: 10 },
            textBody: { content: [nested] },
          },
        },
      ],
    });
    const before = structuredClone(document);
    nested.content = [run("Edited")];
    drawing.size = resize.image.size;
    const after = structuredClone(document);
    delete after.package.document.comments;
    delete after.package.footnotes;
    delete after.package.endnotes;
    const { changed } = dependentChanges(before, document);
    const { removed } = dependentChanges(document, after);
    for (const key of ["image:rId5", "p:0000000A"]) {
      expect(changed).toContain(key);
      expect(removed.has(key)).toBe(true);
    }
  },
);

test("a removed note includes its nested cell paragraphs", () => {
  const { document } = fixture("footnote", "reject");
  const note = itemAt(document.package.footnotes ?? [], 0);
  const table = itemAt(
    fixture("row", "reject").document.package.document.content,
    1,
  );
  if (table.type !== "table") throw new Error("Missing table");
  note.content = [table, paragraph("0000000A", "Last")];
  const after = structuredClone(document);
  delete after.package.footnotes;
  const { removed } = dependentChanges(document, after);
  expect(removed.has("p:00000004")).toBe(true);
  expect(removed.has("p:00000005")).toBe(true);
});

test.each([1, 2, 3])(
  "reply removal checks the edited comment %i independently",
  (id) => {
    for (const scope of ["reply", "thread"] as const) {
      for (const queued of [true, false]) {
        const { document } = fixture("reply", "reject");
        const comments = document.package.document.comments;
        if (!comments) throw new Error("Missing root");
        for (const n of [2, 3])
          comments.push({
            id: n,
            parentId: 1,
            author: "A",
            content: [paragraph(formatParaId(3 + n), "reply")],
          });
        const room = createSequencer(document);
        const reviewer = createClient(document);
        const remove = batch("A", "remove", {
          type: "deleteComment",
          scope,
          id: scope === "reply" ? 2 : 1,
        });
        const change = batch("B", "typing", {
          type: "updateCommentContent",
          id,
          content: [paragraph(formatParaId(3 + id), "Changed")],
        });
        if (queued) {
          reviewer.enqueue(prior).unwrap();
          reviewer.nextSubmission();
          reviewer.enqueue(remove).unwrap();
        }
        expect(room.submit(change).type).toBe("ack");
        const refuse = scope === "thread" || id === 2;
        if (queued) {
          reviewer.receiveBroadcast(itemAt(room.broadcasts, 0)).unwrap();
          expect(reviewer.notices.map((n) => n.opId)).toEqual(
            refuse ? ["remove"] : [],
          );
        } else expect(room.submit(remove).type).toBe(refuse ? "reject" : "ack");
      }
    }
  },
);

test.each(["checkbox", "dropdown", "date"] as const)(
  "an entered %s value remains visible until reviewed",
  (sdtType) => {
    const expected: SdtProperties = { id: 77, sdtType };
    const properties: SdtProperties = { id: 77, sdtType };
    if (sdtType === "checkbox") {
      expected.checked = false;
      properties.checked = true;
    }
    if (sdtType === "dropdown") {
      expected.listItems = properties.listItems = [
        { displayText: "Yes", value: "yes" },
        { displayText: "No", value: "no" },
      ];
      expected.dropdownLastValue = "no";
      properties.dropdownLastValue = "yes";
    }
    if (sdtType === "date") properties.dateValueISO = "2026-03-01T00:00:00Z";
    for (const inline of [true, false]) {
      const { document, remove } = fixture("row", "accept");
      const table = itemAt(document.package.document.content, 1);
      if (table.type !== "table") throw new Error("Missing table");
      const cell = itemAt(itemAt(table.rows, 0).cells, 0);
      const body = paragraph("00000004", "value");
      if (inline)
        body.content = [
          { type: "inlineSdt", properties: expected, content: [run("value")] },
        ];
      cell.content = inline
        ? [body]
        : [
            { type: "blockSdt", properties: expected, content: [body] },
            paragraph("00000006", "end"),
          ];
      const room = createSequencer(document);
      const edit = batch("B", "value", {
        type: "setContentControl",
        controlId: 77,
        story: "main",
        blockIds: ["00000004"],
        expected,
        properties,
      });
      expect(room.submit(edit)).toMatchObject({ type: "ack" });
      expect(room.submit(remove).type).toBe("reject");
      expect(room.submit({ ...remove, opId: "fresh", baseRev: 1 }).type).toBe(
        "ack",
      );
    }
  },
);

test("a visible note edit can be reviewed behind an unrelated in-flight edit", () => {
  const { document, remove, change } = fixture("footnote", "reject");
  const room = createSequencer(document);
  room.grantIdLease("B").unwrap();
  const reviewer = createClient(document);
  reviewer.enqueue(prior).unwrap();
  expect(reviewer.nextSubmission()).toEqual(prior);
  expect(room.submit(change).type).toBe("ack");
  reviewer.receiveBroadcast(itemAt(room.broadcasts, 0)).unwrap();
  expect(reviewer.document.package.footnotes).toEqual(
    room.document.package.footnotes,
  );
  reviewer.enqueue({ ...remove, baseRev: 1 }).unwrap();
  const answer = room.submit(prior);
  if (answer.type !== "ack") throw new Error("Missing prior edit");
  reviewer.receiveBroadcast(itemAt(room.broadcasts, 1)).unwrap();
  reviewer.receiveAck(answer);
  expect(reviewer.notices).toEqual([]);
  expect(reviewer.nextSubmission()?.opId).toBe("remove");
});
