import { expect, test } from "bun:test";

import { itemAt } from "../../../../../../test/itemAt";
import { fixtureRelationshipId } from "../../../../../../test/relationshipId";
import {
  type Document,
  type Image,
  NO_READER_CAPTURES,
  type Paragraph,
  type Run,
} from "../../../model/document";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  type DocumentOp,
  type OpStory,
} from "../../types";
import { applyBatch } from "../applyBatch";
import { createClient } from "../client";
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
