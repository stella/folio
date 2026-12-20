import { expect, test } from "bun:test";

import type {
  BlockContent,
  Document,
  ParagraphContent,
} from "../../model/document";
import { applyDocumentOps } from "../apply";
import { commentRetirementCheck, TAKE_BACK } from "../comments";
import { allocateEditorIntentIds, compileEditorIntent } from "../editorIntent";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const DATE = "2026-01-01T00:00:00Z";
const PARA = "10000000";
const TEXT = "new";

const run = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

const commentIds = (document: Document) =>
  (document.package.document.comments ?? []).map(({ id }) => id);

const resolveAll = (document: Document, decision: RevisionDecision) =>
  applyDocumentOps(document, [
    {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: document.package.document.content.flatMap((block) =>
        block.type === "paragraph"
          ? block.content.flatMap((node) =>
              node.type === "insertion" || node.type === "deletion"
                ? [node.info.id]
                : [],
            )
          : [],
      ),
      decision,
    },
  ]).unwrap().document;

type Gap = { blockId: string; offset: number; zeroWidthBefore: number };

const replace = (
  document: Document,
  { from, to, text }: { from: Gap; to: Gap; text: string },
  tracked: boolean,
): Document => {
  const intent = {
    type: "replaceText" as const,
    from: { story: OP_STORIES.MAIN, ...from },
    to: { story: OP_STORIES.MAIN, ...to },
    text,
  };
  const ids = allocateEditorIntentIds(document, intent).unwrap();
  const { ops } = compileEditorIntent(document, {
    intent,
    mode: tracked
      ? {
          type: "suggesting",
          revision: { id: ids.revisionId, author: "A", date: DATE },
          newIds: ids.newIds,
        }
      : { type: "editing", newIds: ids.newIds },
  }).unwrap();
  return applyDocumentOps(document, ops).unwrap().document;
};

test("a tracked replacement of a range's last standing words, which ends inside the author's deletion, retires it once accepted as the direct edit does", () => {
  const document: Document = {
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: PARA,
            content: [
              { type: "commentRangeStart", id: 1 },
              run("ab"),
              {
                type: "deletion",
                info: { id: 10, author: "A", date: DATE },
                content: [run("old"), { type: "commentRangeEnd", id: 1 }],
              },
              run("cd"),
              { type: "commentReference", id: 1 },
            ],
          },
        ],
        comments: [
          {
            id: 1,
            author: "R",
            date: DATE,
            content: [
              { type: "paragraph", paraId: "0A000001", content: [run("N")] },
            ],
          },
        ],
      },
    },
  };
  const words = (offset: number) => ({
    from: { blockId: PARA, offset, zeroWidthBefore: 0 },
    to: { blockId: PARA, offset: offset + 2, zeroWidthBefore: 0 },
    text: TEXT,
  });
  const tracked = resolveAll(
    replace(document, words(0), true),
    REVISION_DECISIONS.ACCEPT,
  );
  const direct = replace(
    resolveAll(document, REVISION_DECISIONS.ACCEPT),
    words(0),
    false,
  );
  expect(commentIds(tracked)).toEqual(commentIds(direct));
});

test("a point enclosing only an inserted row or text box has no standing words", () => {
  const start = { type: "commentRangeStart", id: 1 } as const;
  const end = { type: "commentRangeEnd", id: 1 } as const;
  const info = { id: 10, author: "A", date: DATE };
  const doc = (content: BlockContent[]): Document => ({
    package: {
      document: {
        content,
        comments: [{ id: 1, author: "R", content: [], anchorKind: "point" }],
      },
    },
  });
  const point = doc([{ type: "paragraph", content: [start, end] }]);
  for (const pending of [true, false]) {
    const row = doc([
      start,
      {
        type: "table",
        columnWidths: [1000],
        rows: [
          {
            type: "tableRow",
            ...(pending
              ? {
                  structuralChange: {
                    type: "tableRowInsertion" as const,
                    info,
                  },
                }
              : {}),
            cells: [
              {
                type: "tableCell",
                content: [{ type: "paragraph", content: [run("word")] }],
              },
            ],
          },
        ],
      },
      end,
    ]);
    const box = {
      type: "run" as const,
      content: [
        {
          type: "shape" as const,
          shape: {
            type: "shape" as const,
            shapeType: "textBox" as const,
            size: { width: 100, height: 100 },
            textBody: {
              content: [
                {
                  type: "paragraph" as const,
                  content: [start, run("word"), end],
                },
              ],
            },
          },
        },
      ],
    };
    const drawing = doc([
      {
        type: "paragraph",
        content: [pending ? { type: "insertion", info, content: [box] } : box],
      },
    ]);
    for (const before of [row, drawing]) {
      expect(commentRetirementCheck(before, point, TAKE_BACK)(1)).toBe(
        !pending,
      );
    }
  }
});
