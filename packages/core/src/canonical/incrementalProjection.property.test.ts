/**
 * Oracle property test + targeted regression tests for incremental projection
 * (`patchProseDocWindow` / `projectChangedBlocks` / `projectDraft` /
 * `updatedStoryFacts`):
 *
 * Compares the incrementally updated projection against a fresh projection of
 * the same document from nothing (same salt), node by node, across:
 * - style definition, theme, and numbering changes
 * - suggested comments (added, accepted, rejected)
 * - hyperlinks, text boxes, footnote references (including deleting blocks that hold them)
 * - numbered lists with a REF field outside the edited window
 * - tables, block content controls, bookmarks, multi-paragraph/point/reply comments, and undo
 */
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { paragraphNumberingReference } from "@stll/docx-core/model";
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
import { markupViewSources } from "../prosemirror/conversion/markupViewSource";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document, Paragraph } from "../types/document";
import { readModel } from "../types/documentModel";
import {
  type CanonicalProjection,
  createCanonicalSession,
} from "./canonicalSession";
import {
  preservePropertySources,
  preservePropertySourcesWholeStories,
} from "./propertySourcePreservation";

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

const para = (
  paraId: string,
  text: string,
  extra?: Partial<Paragraph>,
): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
  ...extra,
});

const assertDraftMatchesFresh = (
  draft: CanonicalProjection,
  doc: Document,
): void => {
  const salt = markupViewSources.get(draft.doc)?.options.textBoxGroupSalt;
  const freshDoc = toProseDoc(doc, {
    tableReviewGeometry: "physical",
    ...(salt === undefined ? {} : { textBoxGroupSalt: salt }),
  });
  expect(draft.doc.toJSON()).toEqual(freshDoc.toJSON());

  const fresh = createCanonicalSession(doc)
    .unwrap()
    .projectStory(OP_STORIES.MAIN)
    .unwrap();
  expect(projectionSummary(draft, doc)).toEqual(projectionSummary(fresh, doc));
};

describe("patchProseDocWindow regression cases (1a–1d)", () => {
  test("1a: style/theme/numbering change with no body block changed updates projection", () => {
    const doc: Document = {
      package: {
        styles: {
          styles: [
            {
              styleId: "Accent",
              name: "Accent",
              type: "paragraph",
              rPr: { bold: false },
            },
          ],
        },
        document: {
          content: [
            para("00000100", "Styled text", {
              formatting: { styleId: "Accent" },
            }),
            para("00000101", "Plain text"),
          ],
        },
      },
    };
    const session = createCanonicalSession(doc).unwrap();
    const prev = session.projectStory(OP_STORIES.MAIN).unwrap();

    // Mutate style definition (`bold: true`) while leaving `body.content` untouched.
    const nextDoc: Document = {
      ...readModel(session.document),
      package: {
        ...readModel(session.document).package,
        styles: {
          styles: [
            {
              styleId: "Accent",
              name: "Accent",
              type: "paragraph",
              rPr: { bold: true },
            },
          ],
        },
      },
    };
    const draft = session.projectDraft(nextDoc, OP_STORIES.MAIN, prev).unwrap();
    const freshDoc = toProseDoc(nextDoc);
    expect(draft.doc.toJSON()).toEqual(freshDoc.toJSON());
  });

  test("1b: accepting/removing a suggested comment updates marks on untouched blocks", () => {
    const doc: Document = {
      package: {
        document: {
          comments: [
            {
              id: 1,
              author: "AI",
              date: "2026-12-23T00:00:00Z",
              suggestionId: "sug-1",
              content: [para("00000900", "Suggested note")],
            },
          ],
          content: [
            {
              type: "paragraph",
              paraId: "00000100",
              content: [
                { type: "commentRangeStart", id: 1 },
                { type: "run", content: [{ type: "text", text: "Target" }] },
                { type: "commentRangeEnd", id: 1 },
                { type: "commentReference", id: 1 },
              ],
            },
            para("00000101", "Unrelated"),
          ],
        },
      },
    };
    const session = createCanonicalSession(doc).unwrap();
    const prev = session.projectStory(OP_STORIES.MAIN).unwrap();

    // Accept the suggestion: comment loses `suggestionId`, body blocks untouched.
    const base = readModel(session.document);
    const nextDoc: Document = {
      ...base,
      package: {
        ...base.package,
        document: {
          ...base.package.document,
          comments: [
            {
              id: 1,
              author: "AI",
              date: "2026-12-23T00:00:00Z",
              content: [para("00000900", "Suggested note")],
            },
          ],
        },
      },
    };
    const draft = session.projectDraft(nextDoc, OP_STORIES.MAIN, prev).unwrap();
    assertDraftMatchesFresh(draft, nextDoc);
  });

  test("1c: deleting a block holding a hyperlink shifts later hyperlink ordinals", () => {
    const doc: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000100",
              content: [
                {
                  type: "hyperlink",
                  href: "https://example.com/1",
                  children: [
                    {
                      type: "run",
                      content: [{ type: "text", text: "Link 1" }],
                    },
                  ],
                },
              ],
            },
            {
              type: "paragraph",
              paraId: "00000101",
              content: [
                {
                  type: "hyperlink",
                  href: "https://example.com/2",
                  children: [
                    {
                      type: "run",
                      content: [{ type: "text", text: "Link 2" }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const session = createCanonicalSession(doc).unwrap();
    const prev = session.projectStory(OP_STORIES.MAIN).unwrap();
    const applied = applyDocumentOps(readModel(session.document), [
      {
        type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
        story: OP_STORIES.MAIN,
        blockIds: ["00000100"],
      },
    ]).unwrap();
    const draft = session
      .projectDraft(applied.document, OP_STORIES.MAIN, prev)
      .unwrap();
    assertDraftMatchesFresh(draft, applied.document);
  });

  test("1d: numbered REF field outside the edited window updates when an earlier list item is deleted", () => {
    const doc: Document = {
      package: {
        numbering: {
          abstractNums: [
            {
              abstractNumId: 1,
              levels: [
                {
                  ilvl: 0,
                  start: 1,
                  numFmt: "decimal",
                  lvlText: "%1.",
                },
              ],
            },
          ],
          nums: [{ numId: 1, abstractNumId: 1 }],
        },
        document: {
          content: [
            para("00000100", "First clause", {
              formatting: {
                numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }),
              },
            }),
            {
              type: "paragraph",
              paraId: "00000101",
              formatting: {
                numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }),
              },
              content: [
                { type: "bookmarkStart", id: 7, name: "clause_two" },
                {
                  type: "run",
                  content: [{ type: "text", text: "Second clause" }],
                },
                { type: "bookmarkEnd", id: 7 },
              ],
            },
            {
              type: "paragraph",
              paraId: "00000102",
              content: [
                { type: "run", content: [{ type: "text", text: "See " }] },
                {
                  type: "simpleField",
                  fieldType: "REF",
                  instruction: "REF clause_two \\r",
                  content: [
                    { type: "run", content: [{ type: "text", text: "2" }] },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const session = createCanonicalSession(doc).unwrap();
    const prev = session.projectStory(OP_STORIES.MAIN).unwrap();
    const applied = applyDocumentOps(readModel(session.document), [
      {
        type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
        story: OP_STORIES.MAIN,
        blockIds: ["00000100"],
      },
    ]).unwrap();
    const draft = session
      .projectDraft(applied.document, OP_STORIES.MAIN, prev)
      .unwrap();
    assertDraftMatchesFresh(draft, applied.document);
  });
});

type Action =
  | { kind: "commentBlock"; idx: number }
  | { kind: "commentPoint"; idx: number }
  | { kind: "commentMultiPara"; idx: number }
  | { kind: "commentReply" }
  | { kind: "deleteBlock"; idx: number; tracked: boolean }
  | { kind: "insertAfter"; idx: number }
  | { kind: "split"; idx: number }
  | { kind: "insertText"; idx: number }
  | { kind: "changeStyle" }
  | { kind: "changeNumbering" }
  | { kind: "changeTheme" }
  | { kind: "toggleSuggestedComment" }
  | { kind: "undo" };

const actionArb: fc.Arbitrary<Action> = fc.oneof(
  fc.record({
    kind: fc.constant("commentBlock" as const),
    idx: fc.integer({ min: 0, max: 7 }),
  }),
  fc.record({
    kind: fc.constant("commentPoint" as const),
    idx: fc.integer({ min: 0, max: 7 }),
  }),
  fc.record({
    kind: fc.constant("commentMultiPara" as const),
    idx: fc.integer({ min: 0, max: 6 }),
  }),
  fc.record({ kind: fc.constant("commentReply" as const) }),
  fc.record({
    kind: fc.constant("deleteBlock" as const),
    idx: fc.integer({ min: 0, max: 7 }),
    tracked: fc.boolean(),
  }),
  fc.record({
    kind: fc.constant("insertAfter" as const),
    idx: fc.integer({ min: 0, max: 7 }),
  }),
  fc.record({
    kind: fc.constant("split" as const),
    idx: fc.integer({ min: 0, max: 7 }),
  }),
  fc.record({
    kind: fc.constant("insertText" as const),
    idx: fc.integer({ min: 0, max: 7 }),
  }),
  fc.record({ kind: fc.constant("changeStyle" as const) }),
  fc.record({ kind: fc.constant("changeNumbering" as const) }),
  fc.record({ kind: fc.constant("changeTheme" as const) }),
  fc.record({ kind: fc.constant("toggleSuggestedComment" as const) }),
  fc.record({ kind: fc.constant("undo" as const) }),
);

const withUpdatedStyle = (doc: Document, bold: boolean): Document => ({
  ...doc,
  package: {
    ...doc.package,
    styles: {
      styles: [
        {
          styleId: "Clause",
          name: "Clause",
          type: "paragraph",
          rPr: { bold },
        },
      ],
    },
  },
});

const withUpdatedNumbering = (doc: Document, start: number): Document => ({
  ...doc,
  package: {
    ...doc.package,
    numbering: {
      abstractNums: [
        {
          abstractNumId: 1,
          levels: [
            {
              ilvl: 0,
              start,
              numFmt: "decimal",
              lvlText: "%1.",
            },
          ],
        },
      ],
      nums: [{ numId: 1, abstractNumId: 1 }],
    },
  },
});

const withUpdatedTheme = (doc: Document, alt: boolean): Document => ({
  ...doc,
  package: {
    ...doc.package,
    theme: {
      colorScheme: {
        dk1: alt ? "112233" : "000000",
        lt1: "FFFFFF",
        dk2: "1F497D",
        lt2: "EEECE1",
        accent1: "4F81BD",
        accent2: "C0504D",
        accent3: "9BBB59",
        accent4: "8064A2",
        accent5: "4BACC6",
        accent6: "F79646",
        hlink: "0000FF",
        folHlink: "800080",
      },
      fontScheme: {
        majorLatin: "Calibri",
        minorLatin: "Calibri",
      },
    },
  },
});

const withToggledSuggestedComment = (
  doc: Document,
  suggested: boolean,
): Document => {
  const existing = doc.package.document.comments ?? [];
  const nextComments = [];
  for (const comment of existing) {
    if (comment.id === 1) {
      nextComments.push({
        ...comment,
        ...(suggested
          ? { suggestionId: "sug-1" }
          : { suggestionId: undefined }),
      });
    } else {
      nextComments.push(comment);
    }
  }
  return {
    ...doc,
    package: {
      ...doc.package,
      document: {
        ...doc.package.document,
        comments: nextComments,
      },
    },
  };
};

describe("incremental projection oracle", () => {
  test(
    "incremental projection equals fresh projection across comments, links, notes, lists/REF, tables, controls, package edits, and undo",
    () => {
      const baseDoc: Document = {
        package: {
          styles: {
            styles: [
              {
                styleId: "Clause",
                name: "Clause",
                type: "paragraph",
                rPr: { bold: false },
              },
            ],
          },
          numbering: {
            abstractNums: [
              {
                abstractNumId: 1,
                levels: [
                  { ilvl: 0, start: 1, numFmt: "decimal", lvlText: "%1." },
                ],
              },
            ],
            nums: [{ numId: 1, abstractNumId: 1 }],
          },
          footnotes: [
            {
              type: "footnote",
              id: 1,
              content: [para("0000F001", "Footnote body")],
            },
          ],
          document: {
            comments: [
              {
                id: 1,
                author: "AI",
                date: "2026-12-23T00:00:00Z",
                suggestionId: "sug-1",
                content: [para("0000C001", "Existing suggestion")],
              },
            ],
            content: [
              {
                type: "paragraph",
                paraId: "00000100",
                formatting: {
                  styleId: "Clause",
                  numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }),
                },
                content: [
                  {
                    type: "hyperlink",
                    href: "https://example.com/a",
                    children: [
                      {
                        type: "run",
                        content: [{ type: "text", text: "Alpha link" }],
                      },
                    ],
                  },
                ],
              },
              {
                type: "paragraph",
                paraId: "00000101",
                formatting: {
                  numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }),
                },
                content: [
                  { type: "bookmarkStart", id: 1, name: "bm_clause" },
                  { type: "commentRangeStart", id: 1 },
                  {
                    type: "run",
                    content: [{ type: "text", text: "Beta four" }],
                  },
                  { type: "commentRangeEnd", id: 1 },
                  { type: "commentReference", id: 1 },
                  { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
                  { type: "bookmarkEnd", id: 1 },
                ],
              },
              {
                type: "paragraph",
                paraId: "00000104",
                content: [
                  {
                    type: "run",
                    content: [
                      { type: "text", text: "Box host" },
                      {
                        type: "shape",
                        shape: {
                          type: "shape",
                          shapeType: "textBox",
                          size: { width: 914_400, height: 457_200 },
                          textBody: {
                            content: [para("000001D0", "Box note")],
                          },
                        },
                      },
                    ],
                  },
                ],
              },
              {
                type: "table",
                rows: [
                  {
                    cells: [{ content: [para("000001E0", "Cell text")] }],
                  },
                ],
              },
              {
                type: "blockSdt",
                properties: { id: 42 },
                content: [para("000001F0", "Control paragraph")],
              },
              {
                type: "paragraph",
                paraId: "00000102",
                content: [
                  { type: "run", content: [{ type: "text", text: "See " }] },
                  {
                    type: "simpleField",
                    fieldType: "REF",
                    instruction: "REF bm_clause \\r",
                    content: [
                      { type: "run", content: [{ type: "text", text: "2" }] },
                    ],
                  },
                ],
              },
              {
                type: "paragraph",
                paraId: "00000103",
                content: [
                  {
                    type: "hyperlink",
                    href: "https://example.com/b",
                    children: [
                      {
                        type: "run",
                        content: [{ type: "text", text: "Trailing link" }],
                      },
                    ],
                  },
                ],
              },
            ],
          },
        },
      };

      const seen = new Set<Action["kind"]>();

      fc.assert(
        fc.property(
          fc.array(actionArb, { minLength: 2, maxLength: 8 }),
          (actions) => {
            const session = createCanonicalSession(baseDoc).unwrap();
            let currentDoc: Document = structuredClone(
              readModel(session.document),
            );
            let liveProjection = session.projectStory(OP_STORIES.MAIN).unwrap();
            const undoStack: (readonly DocumentOp[])[] = [];
            let nextCommentId = 100;
            let nextParaNum = 0x2000;
            let nextRev = 10;
            let styleToggle = false;
            let numStart = 1;
            let themeToggle = false;
            let suggestedToggle = true;
            const freshParaId = () =>
              (nextParaNum++).toString(16).toUpperCase().padStart(8, "0");

            for (const action of actions) {
              const paras = currentDoc.package.document.content.flatMap((b) =>
                b.type === "paragraph" && b.paraId !== undefined ? [b] : [],
              );
              if (paras.length === 0) break;

              if (action.kind === "changeStyle") {
                seen.add(action.kind);
                styleToggle = !styleToggle;
                currentDoc = withUpdatedStyle(currentDoc, styleToggle);
              } else if (action.kind === "changeNumbering") {
                seen.add(action.kind);
                numStart += 1;
                currentDoc = withUpdatedNumbering(currentDoc, numStart);
              } else if (action.kind === "changeTheme") {
                seen.add(action.kind);
                themeToggle = !themeToggle;
                currentDoc = withUpdatedTheme(currentDoc, themeToggle);
              } else if (action.kind === "toggleSuggestedComment") {
                seen.add(action.kind);
                suggestedToggle = !suggestedToggle;
                currentDoc = withToggledSuggestedComment(
                  currentDoc,
                  suggestedToggle,
                );
              } else {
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
                  case "commentReply": {
                    const existing =
                      currentDoc.package.document.comments?.at(0);
                    if (existing === undefined) continue;
                    const id = nextCommentId++;
                    ops = [
                      {
                        type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
                        comment: {
                          id,
                          author: "Reviewer",
                          date: "2026-12-23T00:00:00Z",
                          done: false,
                          content: [para(freshParaId(), "Reply")],
                        },
                        anchor: { kind: "reply", parentId: existing.id },
                      },
                    ];
                    break;
                  }
                  case "commentBlock": {
                    const target = paras[action.idx % paras.length];
                    if (target?.paraId === undefined) continue;
                    const len = paragraphLength(target);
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
                          content: [para(freshParaId(), "Note")],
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
                            offset: Math.min(len, 4),
                          },
                        },
                      },
                    ];
                    break;
                  }
                  case "commentPoint": {
                    const target = paras[action.idx % paras.length];
                    if (target?.paraId === undefined) continue;
                    const id = nextCommentId++;
                    ops = [
                      {
                        type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
                        comment: {
                          id,
                          author: "Reviewer",
                          date: "2026-12-23T00:00:00Z",
                          done: false,
                          content: [para(freshParaId(), "Point")],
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
                    const target = paras[action.idx % paras.length];
                    if (target?.paraId === undefined) continue;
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
                          content: [para(freshParaId(), "Span")],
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
                  case "deleteBlock": {
                    const target = paras[action.idx % paras.length];
                    if (target?.paraId === undefined) continue;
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
                    const target = paras[action.idx % paras.length];
                    if (target?.paraId === undefined) continue;
                    ops = [
                      {
                        type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
                        story: OP_STORIES.MAIN,
                        at: { type: "after", blockId: target.paraId },
                        blocks: [para(freshParaId(), "Inserted.")],
                      },
                    ];
                    break;
                  }
                  case "split": {
                    const target = paras[action.idx % paras.length];
                    if (target?.paraId === undefined) continue;
                    const len = paragraphLength(target);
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
                    const target = paras[action.idx % paras.length];
                    if (target?.paraId === undefined) continue;
                    const len = paragraphLength(target);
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
                seen.add(action.kind);
                currentDoc = applied.value.document;
                if (!isUndo) undoStack.push(applied.value.inverse);
              }

              const nextDraft = session.projectDraft(
                currentDoc,
                OP_STORIES.MAIN,
                liveProjection,
              );
              expect(nextDraft.isOk()).toBe(true);
              if (nextDraft.isErr()) break;
              liveProjection = nextDraft.value;
              assertDraftMatchesFresh(liveProjection, currentDoc);
            }
          },
        ),
        propertyConfig({ numRuns: 50 }),
      );

      // Every action kind must have actually executed in the generated runs.
      const expectedKinds: Action["kind"][] = [
        "commentBlock",
        "commentPoint",
        "commentMultiPara",
        "commentReply",
        "deleteBlock",
        "insertAfter",
        "split",
        "insertText",
        "changeStyle",
        "changeNumbering",
        "changeTheme",
        "toggleSuggestedComment",
        "undo",
      ];
      expect([...seen].sort()).toEqual([...expectedKinds].sort());
    },
    propertyTestTimeout(30_000),
  );

  test(
    "step-by-step touched property source carry matches whole-document carry",
    () => {
      const seedDoc: Document = {
        package: {
          document: {
            content: [
              para("00000100", "Alpha clause text"),
              para("00000101", "Bravo clause text"),
              para("00000102", "Charlie clause text"),
              para("00000103", "Delta clause text"),
            ],
          },
        },
      };
      const stepArb = fc.oneof(
        fc.record({
          kind: fc.constant("insertText" as const),
          idx: fc.integer({ min: 0, max: 5 }),
        }),
        fc.record({
          kind: fc.constant("insertAfter" as const),
          idx: fc.integer({ min: 0, max: 5 }),
        }),
        fc.record({
          kind: fc.constant("deleteBlock" as const),
          idx: fc.integer({ min: 0, max: 5 }),
          tracked: fc.boolean(),
        }),
        fc.record({
          kind: fc.constant("split" as const),
          idx: fc.integer({ min: 0, max: 5 }),
        }),
      );
      fc.assert(
        fc.property(
          fc.array(stepArb, { minLength: 1, maxLength: 6 }),
          (steps) => {
            const session = createCanonicalSession(seedDoc).unwrap();
            const initial = readModel(session.document);
            let incremental = initial;
            let raw = initial;
            let nextParaNum = 0x3000;
            let nextRev = 20;
            const freshId = () =>
              (nextParaNum++).toString(16).toUpperCase().padStart(8, "0");

            for (const step of steps) {
              const paras = incremental.package.document.content.flatMap((b) =>
                b.type === "paragraph" && b.paraId !== undefined ? [b] : [],
              );
              if (paras.length === 0) break;
              const target = paras[step.idx % paras.length];
              if (target?.paraId === undefined) continue;
              const len = paragraphLength(target);
              let ops: readonly DocumentOp[] = [];
              switch (step.kind) {
                case "insertText":
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
                      at: {
                        story: OP_STORIES.MAIN,
                        blockId: target.paraId,
                        offset: Math.min(len, 2),
                      },
                      text: "XY",
                    },
                  ];
                  break;
                case "insertAfter":
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
                      story: OP_STORIES.MAIN,
                      at: { type: "after", blockId: target.paraId },
                      blocks: [para(freshId(), "Added")],
                    },
                  ];
                  break;
                case "deleteBlock":
                  if (paras.length <= 1) continue;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
                      story: OP_STORIES.MAIN,
                      blockIds: [target.paraId],
                      ...(step.tracked
                        ? {
                            revision: {
                              id: nextRev++,
                              author: "R",
                              date: "2026-12-23T00:00:00Z",
                            },
                          }
                        : {}),
                    },
                  ];
                  break;
                case "split":
                  if (len < 3) continue;
                  ops = [
                    {
                      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
                      at: {
                        story: OP_STORIES.MAIN,
                        blockId: target.paraId,
                        offset: 2,
                      },
                      newBlockId: freshId(),
                      newHalf: SPLIT_HALVES.SECOND,
                    },
                  ];
                  break;
              }
              const incApplied = applyDocumentOps(incremental, ops);
              const rawApplied = applyDocumentOps(raw, ops);
              if (incApplied.isErr() || rawApplied.isErr()) continue;
              incremental =
                incApplied.value.touched.modified.length === 0 &&
                incApplied.value.touched.inserted.length === 0
                  ? incApplied.value.document
                  : preservePropertySources({
                      target: incApplied.value.document,
                      source: incremental,
                      stories: [OP_STORIES.MAIN],
                    });
              raw = rawApplied.value.document;
            }

            const whole = preservePropertySourcesWholeStories({
              target: raw,
              source: initial,
              stories: [OP_STORIES.MAIN],
            });
            expect(
              toProseDoc(incremental, {
                tableReviewGeometry: "physical",
              }).toJSON(),
            ).toEqual(
              toProseDoc(whole, { tableReviewGeometry: "physical" }).toJSON(),
            );
          },
        ),
        propertyConfig({ numRuns: 40 }),
      );
    },
    propertyTestTimeout(20_000),
  );
});
