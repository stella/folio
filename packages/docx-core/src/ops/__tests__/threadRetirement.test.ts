/**
 * Retiring a comment thread removes its markers, and a record, link,
 * control or wrapper they leave holding nothing goes with them, however the
 * thread retires: a comment deletion, an edit retiring it, or a reply
 * retired on its own.
 */
import { expect, test } from "bun:test";

import type {
  Document,
  Hyperlink,
  ParagraphContent,
  Run,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { retireThreads } from "../comments";
import { DOCUMENT_OP_TYPES, OP_STORIES } from "../types";

const PARA_ID = "00000001";

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});

const linked = (content: Hyperlink["children"]): Hyperlink => ({
  type: "hyperlink",
  rId: "rId9",
  href: "https://example.org",
  children: content,
});

const documentOf = (content: ParagraphContent[]): Document => ({
  package: {
    document: {
      content: [{ type: "paragraph", paraId: PARA_ID, content }],
      comments: [
        { id: 1, author: "A", anchorKind: "range", content: [] },
        { id: 2, parentId: 1, author: "B", anchorKind: "range", content: [] },
      ],
    },
  },
});

const contentOf = (document: Document) => {
  const [block] = document.package.document.content;
  return block?.type === "paragraph" ? block.content : [];
};

const commentIds = (document: Document) =>
  (document.package.document.comments ?? []).map(({ id }) => id);

test("deleting a comment drops a link holding only its markers", () => {
  const deleted = applyDocumentOp(
    documentOf([
      run("Keep "),
      { type: "commentRangeStart", id: 1 },
      run("words"),
      { type: "commentRangeEnd", id: 1 },
      linked([{ type: "commentReference", id: 1 }]),
      linked([run("link")]),
    ]),
    { type: DOCUMENT_OP_TYPES.DELETE_COMMENT, id: 1, scope: "thread" },
  ).unwrap().document;
  expect(contentOf(deleted)).toEqual([
    run("Keep words"),
    linked([run("link")]),
  ]);
  expect(commentIds(deleted)).toEqual([]);
});

test("retiring a reply on its own keeps its thread", () => {
  const source = documentOf([
    { type: "commentRangeStart", id: 1 },
    { type: "commentRangeStart", id: 2 },
    run("words"),
    { type: "commentRangeEnd", id: 2 },
    { type: "commentRangeEnd", id: 1 },
    { type: "commentReference", id: 1 },
    linked([{ type: "commentReference", id: 2 }]),
  ]);
  const retired = retireThreads({
    document: source,
    ids: [2],
    applyOps: applyDocumentOps,
  }).unwrap();
  expect(retired.ops).toEqual([
    { type: DOCUMENT_OP_TYPES.DELETE_COMMENT, id: 2, scope: "reply" },
  ]);
  expect(commentIds(retired.document)).toEqual([1]);
  expect(contentOf(retired.document)).toEqual([
    { type: "commentRangeStart", id: 1 },
    run("words"),
    { type: "commentRangeEnd", id: 1 },
    { type: "commentReference", id: 1 },
  ]);
});

test("a direct deletion owning only a comment's opening marker retires the comment", () => {
  const deleted = applyDocumentOp(
    documentOf([
      run("Keep"),
      { type: "commentRangeStart", id: 1 },
      run("words"),
      { type: "commentRangeEnd", id: 1 },
      { type: "commentReference", id: 1 },
    ]),
    {
      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
      from: {
        story: OP_STORIES.MAIN,
        blockId: PARA_ID,
        offset: 4,
        zeroWidthBefore: 0,
      },
      to: {
        story: OP_STORIES.MAIN,
        blockId: PARA_ID,
        offset: 4,
        zeroWidthBefore: 1,
      },
      deletesCommentAnchors: [1],
    },
  ).unwrap().document;
  expect(commentIds(deleted)).toEqual([]);
  expect(contentOf(deleted)).toEqual([run("Keepwords")]);
});
