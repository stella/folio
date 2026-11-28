import { expect, test } from "bun:test";

import type {
  Document,
  Paragraph,
  ParagraphContent,
} from "../../model/document";
import { applyDocumentOps } from "../apply";
import { settledNativeMoveRangeEdits } from "../tableNativeMoves";
import { DOCUMENT_OP_TYPES, OP_STORIES } from "../types";

test("retiring two native range pairs in one paragraph composes their inline edits", () => {
  const first = {
    type: "moveFrom",
    info: { id: 11, author: "Prior" },
    content: [{ type: "run", content: [{ type: "text", text: "Earlier" }] }],
  } satisfies ParagraphContent;
  const second = {
    type: "moveTo",
    info: { id: 22, author: "Prior" },
    content: [{ type: "run", content: [{ type: "text", text: "Separate" }] }],
  } satisfies ParagraphContent;
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    content: [
      { type: "moveFromRangeStart", id: 10, name: "Shared", author: "Prior" },
      first,
      { type: "moveFromRangeEnd", id: 10 },
      { type: "moveToRangeStart", id: 20, name: "Separate", author: "Prior" },
      second,
      { type: "moveToRangeEnd", id: 20 },
    ],
  };
  const document: Document = {
    package: { document: { content: [paragraph] } },
  };
  const shared = {
    type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
    story: OP_STORIES.MAIN,
    blockId: "00000001",
    expected: paragraph.content,
    content: paragraph.content.filter(
      (node) =>
        node.type !== "moveFromRangeStart" && node.type !== "moveFromRangeEnd",
    ),
  };
  const edits = settledNativeMoveRangeEdits({
    document,
    story: OP_STORIES.MAIN,
    moves: [
      {
        name: "Separate",
        fromRange: 19,
        fromRevision: 21,
        toRange: 20,
        toRevision: 22,
      },
    ],
    preceding: [shared],
  });
  expect(edits).toHaveLength(1);
  const output = applyDocumentOps(document, edits)
    .unwrap()
    .document.package.document.content.at(0);
  expect(output).toStrictEqual({ ...paragraph, content: [first, second] });
});
