/**
 * A comment range holding nothing, or only pending insertions, keeps its
 * comment when a tracked replacement writes into it and is rejected, across
 * saves and reloads before and after.
 */
import { expect, test } from "bun:test";

import {
  applyDocumentOps,
  compileEditorIntent,
  createEditorIntentIdAllocator,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
} from "@stll/docx-core/ops";

import type { Document, ParagraphContent } from "../types/document";
import { parseDocx } from "./parser";
import { createDocx } from "./rezip";

const DATE = "2026-01-01T00:00:00Z";
const IDS = ["12345678", "12345679", "1234567A"] as const;

const run = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

const reload = async (document: Document) =>
  parseDocx(await createDocx(document), { preloadFonts: false });

const commentIds = (document: Document) =>
  (document.package.document.comments ?? []).map(({ id }) => id);

const CONTENTS: ParagraphContent[][] = [
  [run("ab"), { type: "commentRangeStart", id: 2 }],
  [
    { type: "commentRangeStart", id: 1 },
    { type: "commentRangeEnd", id: 2 },
    run("f"),
  ],
  [
    { type: "commentRangeEnd", id: 1 },
    { type: "commentReference", id: 1 },
    run("cde"),
    { type: "commentReference", id: 2 },
  ],
];

test("a tracked replacement beside a range holding nothing keeps that comment through a reload and a rejection", async () => {
  const source = await reload({
    package: {
      document: {
        content: CONTENTS.map((content, index) => ({
          type: "paragraph",
          paraId: IDS[index] ?? "",
          content,
        })),
        comments: [1, 2].map((id) => ({
          id,
          author: "R",
          date: DATE,
          content: [
            {
              type: "paragraph",
              paraId: `0A00000${id}`,
              content: [run("Note.")],
            },
          ],
        })),
      },
    },
  });
  expect(
    source.package.document.comments?.map(({ anchorKind }) => anchorKind),
  ).toEqual(["range", "point"]);
  const at = (offset: number) => ({
    story: OP_STORIES.MAIN,
    blockId: IDS[1],
    offset,
  });
  const intent = {
    type: "replaceText" as const,
    from: at(0),
    to: at(1),
    text: "new",
  };
  const ids = createEditorIntentIdAllocator()(source, intent);
  const { ops } = compileEditorIntent(source, {
    intent,
    mode: {
      type: "suggesting",
      revision: { id: ids.revisionId, author: "A", date: DATE },
      newIds: ids.newIds,
    },
  }).unwrap();
  const reopened = await reload(
    applyDocumentOps(source, ops).unwrap().document,
  );
  const rejected = applyDocumentOps(reopened, [
    {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: reopened.package.document.content.flatMap((block) =>
        block.type === "paragraph"
          ? block.content.flatMap((node) =>
              node.type === "insertion" || node.type === "deletion"
                ? [node.info.id]
                : [],
            )
          : [],
      ),
      decision: REVISION_DECISIONS.REJECT,
    },
  ]).unwrap().document;
  expect(commentIds(rejected)).toEqual([1, 2]);
  expect(commentIds(await reload(rejected))).toEqual([1, 2]);
});
