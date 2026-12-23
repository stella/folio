/**
 * Oracle property test for incremental projection (`projectChangedBlocks` /
 * `projectDraft` / `updatedStoryFacts`):
 *
 * After every operation of a generated sequence — including single-paragraph
 * comments, multi-paragraph comments, reply and point comments, a comment
 * sharing a paragraph with an older one, bookmarks, deletion of a commented
 * paragraph, and undo — the incrementally updated projection must equal a
 * fresh projection of the same document from nothing (doc structure, paragraph
 * addresses, index lookups, and story facts).
 */
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import {
  applyDocumentOps,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  paragraphLength,
  SPLIT_HALVES,
} from "@stll/docx-core/ops";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { Document } from "../types/document";
import { readModel } from "../types/documentModel";
import {
  type CanonicalProjection,
  createCanonicalSession,
} from "./canonicalSession";

const projectionSummary = (proj: CanonicalProjection, doc: Document) => {
  const blockIds = doc.package.document.content.flatMap((b) =>
    b.type === "paragraph" && b.paraId !== undefined ? [b.paraId] : [],
  );
  const addresses = blockIds.map((id) => {
    const p = proj.paragraph(id);
    return p === undefined
      ? null
      : { blockId: p.blockId, start: p.start, text: p.text };
  });
  return {
    docJson: proj.doc.toJSON(),
    addresses,
    facts: {
      pairedBookmarkIds: [...proj.facts.pairedBookmarkIds].sort(
        (a, b) => a - b,
      ),
      rangedIds: [...proj.facts.rangedIds].sort((a, b) => a - b),
      pointIds: [...proj.facts.pointIds].sort((a, b) => a - b),
      commentIds: [...proj.facts.commentIds].sort((a, b) => a - b),
    },
  };
};

type Action =
  | { kind: "commentBlock"; idx: number }
  | { kind: "commentPoint"; idx: number }
  | { kind: "commentMultiPara"; idx: number }
  | { kind: "commentReply" }
  | { kind: "deleteBlock"; idx: number; tracked: boolean }
  | { kind: "insertAfter"; idx: number }
  | { kind: "split"; idx: number }
  | { kind: "insertText"; idx: number }
  | { kind: "undo" };

const actionArb: fc.Arbitrary<Action> = fc.oneof(
  fc.record({
    kind: fc.constant("commentBlock" as const),
    idx: fc.integer({ min: 0, max: 6 }),
  }),
  fc.record({
    kind: fc.constant("commentPoint" as const),
    idx: fc.integer({ min: 0, max: 6 }),
  }),
  fc.record({
    kind: fc.constant("commentMultiPara" as const),
    idx: fc.integer({ min: 0, max: 5 }),
  }),
  fc.record({ kind: fc.constant("commentReply" as const) }),
  fc.record({
    kind: fc.constant("deleteBlock" as const),
    idx: fc.integer({ min: 0, max: 6 }),
    tracked: fc.boolean(),
  }),
  fc.record({
    kind: fc.constant("insertAfter" as const),
    idx: fc.integer({ min: 0, max: 6 }),
  }),
  fc.record({
    kind: fc.constant("split" as const),
    idx: fc.integer({ min: 0, max: 6 }),
  }),
  fc.record({
    kind: fc.constant("insertText" as const),
    idx: fc.integer({ min: 0, max: 6 }),
  }),
  fc.record({ kind: fc.constant("undo" as const) }),
);

describe("incremental projection oracle", () => {
  test(
    "incremental projection equals fresh projection after comments, bookmarks, deletions, and undo",
    () => {
      const baseDoc = fromMarkdown(
        [
          "Alpha one two three.",
          "Beta four five six.",
          "Gamma seven eight nine.",
          "Delta ten eleven twelve.",
          "Epsilon closing words.",
        ].join("\n\n"),
      );
      baseDoc.package.document.content.forEach((block, index) => {
        if (block.type === "paragraph")
          block.paraId = (0x100 + index)
            .toString(16)
            .toUpperCase()
            .padStart(8, "0");
      });
      // Seed paragraph 1 with a paired bookmark.
      const p1 = baseDoc.package.document.content[1];
      if (p1?.type === "paragraph") {
        p1.content = [
          { type: "bookmarkStart", id: 1, name: "bm1" },
          ...p1.content,
          { type: "bookmarkEnd", id: 1 },
        ];
      }

      fc.assert(
        fc.property(
          fc.array(actionArb, { minLength: 2, maxLength: 10 }),
          (actions) => {
            const session = createCanonicalSession(baseDoc).unwrap();
            let currentDoc: Document = structuredClone(
              readModel(session.document),
            );
            let liveProjection = session.projectStory(OP_STORIES.MAIN).unwrap();
            const undoStack: (readonly DocumentOp[])[] = [];
            let nextCommentId = 100;
            let nextParaNum = 0x1000;
            let nextRev = 10;
            const freshParaId = () =>
              (nextParaNum++).toString(16).toUpperCase().padStart(8, "0");

            for (const action of actions) {
              const paras = currentDoc.package.document.content.flatMap((b) =>
                b.type === "paragraph" && b.paraId !== undefined ? [b] : [],
              );
              if (paras.length === 0) break;
              const target = paras[action.idx % paras.length];
              if (target?.paraId === undefined) continue;
              const len = paragraphLength(target);

              let ops: readonly DocumentOp[] = [];
              let isUndo = false;

              switch (action.kind) {
                case "undo": {
                  const inv = undoStack.pop();
                  if (inv === undefined) continue;
                  ops = inv;
                  isUndo = true;
                  break;
                }
                case "commentBlock": {
                  if (len === 0) continue;
                  const id = nextCommentId++;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
                      comment: {
                        id,
                        author: "Reviewer",
                        date: "2026-12-23T00:00:00Z",
                        done: false,
                        content: [
                          {
                            type: "paragraph",
                            paraId: freshParaId(),
                            content: [
                              {
                                type: "run",
                                content: [{ type: "text", text: "Note" }],
                              },
                            ],
                          },
                        ],
                      },
                      anchor: {
                        kind: "range",
                        from: {
                          story: OP_STORIES.MAIN,
                          blockId: target.paraId,
                          offset: 0,
                        },
                        to: {
                          story: OP_STORIES.MAIN,
                          blockId: target.paraId,
                          offset: Math.min(len, 5),
                        },
                      },
                    },
                  ];
                  break;
                }
                case "commentPoint": {
                  const id = nextCommentId++;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
                      comment: {
                        id,
                        author: "Reviewer",
                        date: "2026-12-23T00:00:00Z",
                        done: false,
                        content: [
                          {
                            type: "paragraph",
                            paraId: freshParaId(),
                            content: [
                              {
                                type: "run",
                                content: [{ type: "text", text: "Point" }],
                              },
                            ],
                          },
                        ],
                      },
                      anchor: {
                        kind: "point",
                        at: {
                          story: OP_STORIES.MAIN,
                          blockId: target.paraId,
                          offset: 0,
                        },
                      },
                    },
                  ];
                  break;
                }
                case "commentMultiPara": {
                  const next = paras[(action.idx % paras.length) + 1];
                  if (next?.paraId === undefined) continue;
                  const nextLen = paragraphLength(next);
                  if (nextLen === 0) continue;
                  const id = nextCommentId++;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
                      comment: {
                        id,
                        author: "Reviewer",
                        date: "2026-12-23T00:00:00Z",
                        done: false,
                        content: [
                          {
                            type: "paragraph",
                            paraId: freshParaId(),
                            content: [
                              {
                                type: "run",
                                content: [{ type: "text", text: "Span" }],
                              },
                            ],
                          },
                        ],
                      },
                      anchor: {
                        kind: "range",
                        from: {
                          story: OP_STORIES.MAIN,
                          blockId: target.paraId,
                          offset: 0,
                        },
                        to: {
                          story: OP_STORIES.MAIN,
                          blockId: next.paraId,
                          offset: Math.min(nextLen, 2),
                        },
                      },
                    },
                  ];
                  break;
                }
                case "commentReply": {
                  const existing = currentDoc.package.comments?.comments.at(0);
                  if (existing === undefined) continue;
                  const id = nextCommentId++;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
                      comment: {
                        id,
                        parentId: existing.id,
                        author: "Reviewer",
                        date: "2026-12-23T00:00:00Z",
                        done: false,
                        content: [
                          {
                            type: "paragraph",
                            paraId: freshParaId(),
                            content: [
                              {
                                type: "run",
                                content: [{ type: "text", text: "Reply" }],
                              },
                            ],
                          },
                        ],
                      },
                      anchor: { kind: "reply", parentId: existing.id },
                    },
                  ];
                  break;
                }
                case "deleteBlock": {
                  if (paras.length <= 1) continue;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
                      story: OP_STORIES.MAIN,
                      blockIds: [target.paraId],
                      ...(action.tracked
                        ? {
                            revision: {
                              id: nextRev++,
                              author: "Reviewer",
                              date: "2026-12-23T00:00:00Z",
                            },
                          }
                        : {}),
                    },
                  ];
                  break;
                }
                case "insertAfter": {
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
                      story: OP_STORIES.MAIN,
                      at: { type: "after", blockId: target.paraId },
                      blocks: [
                        {
                          type: "paragraph",
                          paraId: freshParaId(),
                          content: [
                            {
                              type: "run",
                              content: [{ type: "text", text: "Inserted." }],
                            },
                          ],
                        },
                      ],
                    },
                  ];
                  break;
                }
                case "split": {
                  if (len < 2) continue;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
                      at: {
                        story: OP_STORIES.MAIN,
                        blockId: target.paraId,
                        offset: 2,
                      },
                      newBlockId: freshParaId(),
                      newHalf: SPLIT_HALVES.SECOND,
                    },
                  ];
                  break;
                }
                case "insertText": {
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                      at: {
                        story: OP_STORIES.MAIN,
                        blockId: target.paraId,
                        offset: Math.min(len, 1),
                      },
                      text: "XYZ",
                    },
                  ];
                  break;
                }
              }

              const applied = applyDocumentOps(currentDoc, ops);
              if (applied.isErr()) continue;
              currentDoc = applied.value.document;
              if (!isUndo) undoStack.push(applied.value.inverse);

              const nextDraft = session.projectDraft(
                currentDoc,
                OP_STORIES.MAIN,
                liveProjection,
              );
              expect(nextDraft.isOk()).toBe(true);
              if (nextDraft.isErr()) break;
              liveProjection = nextDraft.value;

              const freshSession = createCanonicalSession(currentDoc).unwrap();
              const freshProjection = freshSession
                .projectStory(OP_STORIES.MAIN)
                .unwrap();

              expect(projectionSummary(liveProjection, currentDoc)).toEqual(
                projectionSummary(freshProjection, currentDoc),
              );
            }
          },
        ),
        propertyConfig({ numRuns: 50 }),
      );
    },
    propertyTestTimeout(30_000),
  );
});
