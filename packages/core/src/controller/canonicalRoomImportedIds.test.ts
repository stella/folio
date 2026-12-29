import { expect, test } from "bun:test";

import {
  createSequencer,
  DOCUMENT_OP_SCHEMA_VERSION,
  type DocumentOp,
  formatParaId,
  storyBody,
  storyParagraphs,
} from "@stll/docx-core/ops";

import { itemAt } from "../../../../test/itemAt";
import { FolioDocxReviewer } from "../ai-edits/headless";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";

async function open(path: string) {
  const input = await Bun.file(new URL(path, import.meta.url)).arrayBuffer();
  const normalized = (await prepareCanonicalDocxInput(input)).unwrap();
  const { document } = await FolioDocxReviewer.openRoomBase(
    normalized.slice().buffer,
  );
  const room = createSequencer(document);
  const paragraphs = storyParagraphs(storyBody(document, "main"));
  function type(index: number): DocumentOp {
    const blockId = itemAt(paragraphs, index).paragraph.paraId;
    if (!blockId) throw new Error("Missing paragraph id");
    return {
      type: "insertText",
      at: { story: "main", blockId, offset: 1 },
      text: "X",
      runProps: "inherit",
    };
  }
  const send = (actor: string, op: DocumentOp) =>
    room.submit({
      opId: actor,
      actor,
      baseRev: 0,
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      ops: [op],
    });
  return { document, room, send, type, paragraphs };
}

test.each([0, 1])(
  "body and cell typing on an imported table, paragraph %i first",
  async (first) => {
    const { send, type, paragraphs } = await open(
      "../docx/__tests__/__fixtures__/corpus/upstream-with-tables.docx",
    );
    expect(paragraphs).toHaveLength(11);
    expect(paragraphs.every((p) => p.paragraph.paraId !== undefined)).toBe(
      true,
    );
    expect(send("A", type(first)).type).toBe("ack");
    expect(send("B", type(1 - first)).type).toBe("ack");
  },
);

test("import gives every note paragraph an address", async () => {
  const { document } = await open(
    "../../../../parity/fixtures/edit-notes-fields-sections-seed.docx",
  );
  for (const notes of [document.package.footnotes, document.package.endnotes]) {
    expect(notes?.length).toBeGreaterThan(0);
    for (const note of notes ?? [])
      for (const block of note.content) {
        if (block.type === "paragraph") expect(block.paraId).toBeDefined();
      }
  }
});

test("a comment imported without paragraph ids can be updated beside body typing", async () => {
  const { document, room, send, type } = await open(
    "../../../../parity/fixtures/edit-comment-range-seed.docx",
  );
  const comment = itemAt(document.package.document.comments ?? [], 0);
  expect(itemAt(comment.content, 0).paraId).toBeUndefined();
  const grant = room
    .grantIdLease("B")
    .unwrap()
    .blocks.find((block) => block.kind === "paragraph");
  if (!grant) throw new Error("Expected paragraph lease");
  expect(send("A", type(0)).type).toBe("ack");
  expect(
    send("B", {
      type: "updateCommentContent",
      id: comment.id,
      content: [
        {
          type: "paragraph",
          paraId: formatParaId(grant.start),
          content: [
            { type: "run", content: [{ type: "text", text: "Revised" }] },
          ],
        },
      ],
    }),
  ).toMatchObject({ type: "ack" });
});
