import { expect, test } from "bun:test";

import {
  createSequencer,
  DOCUMENT_OP_SCHEMA_VERSION,
  type DocumentOp,
} from "@stll/docx-core/ops";

import { FolioDocxReviewer } from "../../ai-edits/headless";
import { createDocx } from "../../docx/rezip";
import { paragraph, run } from "../../docx/server/build";
import { fromMarkdown } from "../../markdown/fromMarkdown";
import type { Hyperlink } from "../../types/document";
import { expectSubmissionRefusal } from "./submissionFailure";

const link = (children: Hyperlink["children"]): Hyperlink => ({
  type: "hyperlink",
  href: "https://example.org",
  children,
});

// Split a pending insertion with a bookmarked link, then paste across the
// link's end. The paste meets an insertion without any recorded join.
const bookmarkedRoom = async () => {
  const source = fromMarkdown("last");
  source.package.document.content.unshift(
    paragraph([
      {
        type: "insertion",
        info: { id: 1, author: "A", date: "2026-01-01T00:00:00Z" },
        content: [run("abcdef"), { type: "bookmarkStart", id: 1, name: "Z1" }],
      },
      run("z"),
      { type: "bookmarkEnd", id: 1 },
    ]),
    paragraph([link([run("site")])]),
  );
  const buffer = await createDocx(source);
  const { document } = await FolioDocxReviewer.openRoomBase(buffer);
  const room = createSequencer(document);
  const actor = "editor";
  const start = room
    .grantIdLease(actor)
    .unwrap()
    .blocks.find((block) => block.kind === "revision")?.start;
  const first = document.package.document.content.at(0);
  if (start === undefined || first?.type !== "paragraph" || !first.paraId)
    throw new Error("Expected a paragraph and revision lease");
  const blockId = first.paraId;
  const submit = (op: DocumentOp) =>
    room.submit({
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      actor,
      opId: String(room.headRev + 1),
      baseRev: room.headRev,
      ops: [op],
    });
  const revision = { id: start, author: "C", date: "2026-03-04T05:00:00Z" };
  expect(
    submit({
      type: "insertContent",
      at: { story: "main", blockId, offset: 3 },
      slice: {
        content: [
          link([{ type: "bookmarkStart", id: 77, name: "L1" }, run("new")]),
        ],
        openStart: 0,
        openEnd: 0,
      },
      newIds: { revision: [start + 1, start + 2, start + 3] },
      revision,
    }).type,
  ).toBe("ack");
  const insertions = () => {
    const p = room.document.package.document.content.at(0);
    if (p?.type !== "paragraph") throw new Error("Expected first paragraph");
    return p.content.filter((node) => node.type === "insertion");
  };
  const right = insertions().at(-1);
  if (!right) throw new Error("Expected right half");
  expect(
    submit({
      type: "insertContent",
      at: { story: "main", blockId, offset: 6 },
      slice: {
        content: [
          { type: "insertion", info: revision, content: [link([run("ew")])] },
          { type: "insertion", info: right.info, content: [run("a")] },
        ],
        openStart: 3,
        openEnd: 2,
      },
      newIds: { revision: [start + 4, start + 5, start + 6] },
      revision: { id: start + 7, author: "A", date: "2026-03-04T05:00:01Z" },
    }).type,
  ).toBe("ack");
  return {
    room,
    blockId,
    buffer,
    submit,
    ids: insertions().map((node) => node.info.id),
  };
};

test("a reviewer rejects adjacent insertions together or individually after reopening", async () => {
  const { room, buffer } = await bookmarkedRoom();
  const live = await FolioDocxReviewer.fromBuffer(buffer);
  live.applyRoomJournal(room.broadcasts);
  const saved = await live.toBuffer();
  const open = () => FolioDocxReviewer.fromBuffer(saved);
  const singles = await open();
  const ids = singles.getChanges().map((change) => change.id);
  expect(ids.length).toBeGreaterThan(2);
  for (const id of ids) expect(singles.rejectChange(id)).toBe(true);
  const expected = singles.toDocument().package.document.content;
  const all = await open();
  expect(all.toResolvedDocument("reject").package.document.content).toEqual(
    expected,
  );
  all.rejectAll();
  expect(all.getChanges()).toEqual([]);
  expect(all.toDocument().package.document.content).toEqual(expected);
  const selected = await open();
  expect(selected.resolveChanges(ids, "reject").status).toBe("resolved");
  expect(selected.toDocument().package.document.content).toEqual(expected);
});

test("a room sequences a single rejection across the bookmarked link", async () => {
  const { room, buffer, submit, ids } = await bookmarkedRoom();
  expect(
    submit({
      type: "resolveRevision",
      story: "main",
      revisionIds: ids,
      decision: "reject",
    }),
  ).toEqual({ type: "ack", opId: "3", rev: 3 });
  const reader = await FolioDocxReviewer.fromBuffer(buffer);
  reader.applyRoomJournal(room.broadcasts);
  expect(reader.getChanges()).toEqual([]);
  expect(reader.toDocument().package.document.content).toEqual(
    room.document.package.document.content,
  );
});

test("a refusal while preparing the grouped decision leaves the room available", async () => {
  const { room, ids, blockId } = await bookmarkedRoom();
  await expectSubmissionRefusal(
    room.document,
    {
      actor: "editor",
      opId: "review",
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      baseRev: 0,
      ops: [
        {
          type: "resolveRevision",
          story: "main",
          revisionIds: ids,
          decision: "reject",
        },
      ],
    },
    blockId,
  );
});
