import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import { assertExactModel } from "../../../../../test/exactModel";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  BlockContent,
  Comment,
  Document,
  Paragraph,
  ParagraphContent,
} from "../../model/document";
import { applyDocumentOps } from "../apply";
import { normalizeForOps } from "../contract";
import {
  allocateEditorIntentIds,
  compileEditorIntent,
  compileParagraphFormatIntents,
  type EditorIntent,
} from "../editorIntent";
import { formatParaId } from "../idLease";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  type OpStory,
  type ParagraphPropsPatch,
} from "../types";

setDefaultTimeout(propertyTestTimeout(30_000));

const textParagraph = (
  id: number,
  text: string,
  extra?: Partial<Paragraph>,
): Paragraph => ({
  type: "paragraph",
  paraId: formatParaId(id),
  content:
    text.length === 0
      ? []
      : [{ type: "run", content: [{ type: "text", text }] }],
  ...extra,
});

const makeDoc = (
  content: BlockContent[],
  extra?: Partial<Document["package"]> & { comments?: Comment[] },
): Document => {
  const { comments, ...pkgExtra } = extra ?? {};
  return normalizeForOps({
    package: {
      document: {
        content,
        sections: [{ content: [...content], properties: {} }],
        ...(comments === undefined ? {} : { comments }),
      },
      ...pkgExtra,
    },
  });
};

describe("PR A review regression tests (replaceText semantics)", () => {
  test("1. block-level bookmark boundary between middle paragraphs is accepted and round-trips", () => {
    const doc = makeDoc([
      textParagraph(1, "a"),
      textParagraph(2, "b"),
      { type: "bookmarkStart", id: 1, name: "bm" },
      textParagraph(3, "c"),
      textParagraph(4, "d"),
      { type: "bookmarkEnd", id: 1 },
    ]);
    for (const text of ["", "x"]) {
      const intent: EditorIntent = {
        type: "replaceText",
        from: { story: OP_STORIES.MAIN, blockId: formatParaId(1), offset: 0 },
        to: { story: OP_STORIES.MAIN, blockId: formatParaId(4), offset: 1 },
        text,
      };
      const compiled = compileEditorIntent(doc, {
        intent,
        mode: { type: "editing" },
      });
      expect(compiled.isOk()).toBe(true);
      const applied = applyDocumentOps(doc, compiled.unwrap().ops).unwrap();
      const undone = applyDocumentOps(
        applied.document,
        applied.inverse,
      ).unwrap();
      assertExactModel(undone.document, doc);
    }
  });

  test("2. typing or pasting over text inside an open or resolved comment keeps the comment thread and replies", () => {
    for (const resolved of [false, true]) {
      const comments: Comment[] = [
        {
          id: 1,
          author: "Alice",
          date: "2026-01-01T00:00:00Z",
          ...(resolved ? { done: true } : {}),
          content: [textParagraph(100, "Root comment")],
        },
        {
          id: 2,
          parentId: 1,
          author: "Bob",
          date: "2026-01-01T01:00:00Z",
          content: [textParagraph(101, "Reply comment")],
        },
      ];
      const doc = makeDoc(
        [
          {
            type: "paragraph",
            paraId: formatParaId(1),
            content: [
              { type: "run", content: [{ type: "text", text: "a" }] },
              { type: "commentRangeStart", id: 1 },
            ],
          },
          textParagraph(2, "b"),
          {
            type: "paragraph",
            paraId: formatParaId(3),
            content: [
              { type: "commentRangeEnd", id: 1 },
              { type: "commentReference", id: 1 },
              { type: "run", content: [{ type: "text", text: "c" }] },
            ],
          },
        ],
        { comments },
      );
      const intent: EditorIntent = {
        type: "replaceText",
        from: { story: OP_STORIES.MAIN, blockId: formatParaId(1), offset: 1 },
        to: { story: OP_STORIES.MAIN, blockId: formatParaId(3), offset: 0 },
        text: "x",
      };
      const compiled = compileEditorIntent(doc, {
        intent,
        mode: { type: "editing" },
      }).unwrap();
      const applied = applyDocumentOps(doc, compiled.ops).unwrap();
      const remainingIds = (
        applied.document.package.document.comments ?? []
      ).map(({ id }) => id);
      expect(remainingIds).toEqual([1, 2]);
      const undone = applyDocumentOps(
        applied.document,
        applied.inverse,
      ).unwrap();
      assertExactModel(undone.document, doc);
    }
  });

  test("3. after a paragraph with a pending mark deletion, survivor keeps its own formatting instead of the deleted middle paragraph's", () => {
    const doc = makeDoc([
      textParagraph(1, "a", {
        pPrMark: {
          kind: "del",
          info: { id: 1, author: "Alice", date: "2026-01-01T00:00:00Z" },
        },
      }),
      textParagraph(2, "b", { formatting: { alignment: "center" } }),
      textParagraph(3, "c", { formatting: { alignment: "right" } }),
    ]);
    const intent: EditorIntent = {
      type: "replaceText",
      from: { story: OP_STORIES.MAIN, blockId: formatParaId(1), offset: 0 },
      to: { story: OP_STORIES.MAIN, blockId: formatParaId(3), offset: 0 },
      text: "",
    };
    const compiled = compileEditorIntent(doc, {
      intent,
      mode: { type: "editing" },
    }).unwrap();
    const applied = applyDocumentOps(doc, compiled.ops).unwrap();
    const survivor = applied.document.package.document.content[0];
    expect(
      survivor?.type === "paragraph" && survivor.formatting?.alignment,
    ).toBe("right");
    const undone = applyDocumentOps(applied.document, applied.inverse).unwrap();
    assertExactModel(undone.document, doc);
  });
});

type RandomParaSpec = {
  align: "none" | "left" | "center" | "right";
  pendingProp: "none" | "same" | "other";
  pendingMark: "none" | "same" | "other";
  container: "top" | "table" | "sdt";
};

const randomParaSpecArb: fc.Arbitrary<RandomParaSpec> = fc.record({
  align: fc.constantFrom("none", "left", "center", "right"),
  pendingProp: fc.constantFrom("none", "none", "same", "other"),
  pendingMark: fc.constantFrom("none", "none", "same", "other"),
  container: fc.constantFrom("top", "top", "table", "sdt"),
});

const buildRandomFormatDoc = (
  specs: readonly RandomParaSpec[],
): { doc: Document; targets: { story: OpStory; blockId: string }[] } => {
  const blocks: BlockContent[] = [];
  const targets: { story: OpStory; blockId: string }[] = [];
  let nextPara = 1;
  let nextRev = 10;
  let nextCtrl = 500;

  const makePara = (spec: RandomParaSpec): Paragraph => {
    const id = nextPara;
    nextPara += 1;
    const extra: Partial<Paragraph> = {};
    if (spec.align !== "none") {
      extra.formatting = { alignment: spec.align };
    }
    if (spec.pendingProp !== "none") {
      extra.propertyChanges = [
        {
          type: "paragraphPropertyChange",
          info: {
            id: nextRev++,
            author: spec.pendingProp === "same" ? "Tester" : "Other",
            date: "2026-01-01T00:00:00Z",
          },
          previousFormatting: { alignment: "left" },
        },
      ];
    }
    if (spec.pendingMark !== "none") {
      extra.markPropertyChange = {
        type: "paragraphMarkPropertyChange",
        info: {
          id: nextRev++,
          author: spec.pendingMark === "same" ? "Tester" : "Other",
          date: "2026-01-01T00:00:00Z",
        },
        previousFormatting: { runProperties: { italic: true } },
      };
    }
    return textParagraph(id, `P${id}`, extra);
  };

  for (const spec of specs) {
    const p = makePara(spec);
    targets.push({ story: OP_STORIES.MAIN, blockId: p.paraId ?? "" });
    if (spec.container === "top") {
      blocks.push(p);
    } else if (spec.container === "table") {
      blocks.push({
        type: "table",
        rows: [
          { type: "tableRow", cells: [{ type: "tableCell", content: [p] }] },
        ],
      });
    } else {
      blocks.push({
        type: "blockSdt",
        properties: { sdtType: "richText", id: nextCtrl++ },
        content: [p],
      });
    }
  }

  // Ensure main story has at least one trailing paragraph
  const tail = textParagraph(nextPara++, "Tail");
  blocks.push(tail);
  targets.push({ story: OP_STORIES.MAIN, blockId: tail.paraId ?? "" });

  const headerPara = textParagraph(nextPara++, "Header text");
  const headerStory: OpStory = { kind: "header", rId: "rIdH1" };
  const notePara = textParagraph(nextPara++, "Footnote text");
  const noteStory: OpStory = { kind: "footnote", id: 1 };

  const headers = new Map([
    [
      "rIdH1",
      {
        type: "header" as const,
        hdrFtrType: "default" as const,
        content: [headerPara],
      },
    ],
  ]);

  const doc = makeDoc(blocks, {
    headers,
    footnotes: [{ type: "footnote", id: 1, content: [notePara] }],
  });
  return {
    doc,
    targets: [
      ...targets,
      { story: headerStory, blockId: headerPara.paraId ?? "" },
      { story: noteStory, blockId: notePara.paraId ?? "" },
    ],
  };
};

describe("bulk selection actions random-document property tests", () => {
  test("compileParagraphFormatIntents equals sequential compileEditorIntent over random documents, mark formatting, pending changes, headers, and notes", async () => {
    const patches: ParagraphPropsPatch[] = [
      { alignment: "center" },
      { alignment: "right" },
      { indentLeft: 720 },
      { runProperties: { bold: true } },
      { alignment: "center", runProperties: { bold: true } },
      { styleId: "Heading1" },
    ];
    const date = "2026-01-02T00:00:00Z";

    await assertProperty(
      fc.property(
        fc.array(randomParaSpecArb, { minLength: 2, maxLength: 6 }),
        fc.integer({ min: 0, max: patches.length - 1 }),
        fc.constantFrom("editing" as const, "suggesting" as const),
        fc.constantFrom("main" as const, "allStories" as const),
        (specs, patchIndex, modeKind, storyScope) => {
          const { doc, targets } = buildRandomFormatDoc(specs);
          const selected =
            storyScope === "main"
              ? targets.filter(({ story }) => story === OP_STORIES.MAIN)
              : targets;
          const patch = patches[patchIndex] ?? { alignment: "center" };
          const intents: Extract<EditorIntent, { type: "formatParagraph" }>[] =
            selected.map(({ story, blockId }) => ({
              type: "formatParagraph",
              at: { story, blockId, offset: 0 },
              patch,
            }));

          // Oracle: sequential compileEditorIntent + applyDocumentOps
          let oracleDoc = doc;
          const oracleRevisions: number[] = [];
          const oracleInverses: DocumentOp[] = [];
          let oracleErr: string | undefined;
          for (const intent of intents) {
            const mode =
              modeKind === "editing"
                ? ({ type: "editing" } as const)
                : (() => {
                    const allocated = allocateEditorIntentIds(
                      oracleDoc,
                      intent,
                    ).unwrap();
                    return {
                      type: "suggesting" as const,
                      revision: {
                        id: allocated.revisionId,
                        author: "Tester",
                        date,
                      },
                      newIds: allocated.newIds,
                    };
                  })();
            const compiled = compileEditorIntent(oracleDoc, {
              intent,
              mode,
            });
            if (compiled.isErr()) {
              oracleErr = compiled.error.reason;
              break;
            }
            const applied = applyDocumentOps(oracleDoc, compiled.value.ops);
            if (applied.isErr()) {
              oracleErr = applied.error.reason;
              break;
            }
            oracleDoc = applied.value.document;
            oracleRevisions.push(...applied.value.revisions);
            oracleInverses.unshift(...applied.value.inverse);
          }

          // Batched: compileParagraphFormatIntents + single applyDocumentOps
          const batchOps = compileParagraphFormatIntents(doc, {
            intents,
            mode:
              modeKind === "editing"
                ? { type: "editing" }
                : { type: "suggesting", author: "Tester", date },
          }).unwrap();
          expect(batchOps).not.toBeNull();
          const batched = applyDocumentOps(doc, batchOps ?? []);

          if (oracleErr !== undefined) {
            expect(batched.isErr()).toBe(true);
            if (batched.isErr())
              expect(String(batched.error.reason)).toBe(oracleErr);
            return;
          }
          expect(batched.isOk()).toBe(true);
          if (batched.isOk()) {
            assertExactModel(batched.value.document, oracleDoc);
            expect(batched.value.revisions).toEqual(oracleRevisions);
            expect(batched.value.inverse).toEqual(oracleInverses);
            const undone = applyDocumentOps(
              batched.value.document,
              batched.value.inverse,
            ).unwrap();
            assertExactModel(undone.document, doc);
          }
        },
      ),
      {
        id: "compileParagraphFormatIntents random-document oracle equivalence",
        numRuns: 50,
      },
    );
  });

  test("compileParagraphFormatIntents returns null for duplicate paragraph targets so later intent sees earlier state", () => {
    const doc = makeDoc([textParagraph(1, "One"), textParagraph(2, "Two")]);
    const intents: Extract<EditorIntent, { type: "formatParagraph" }>[] = [
      {
        type: "formatParagraph",
        at: { story: OP_STORIES.MAIN, blockId: formatParaId(1), offset: 0 },
        patch: { alignment: "center" },
      },
      {
        type: "formatParagraph",
        at: { story: OP_STORIES.MAIN, blockId: formatParaId(1), offset: 0 },
        patch: { alignment: "right" },
      },
    ];
    expect(
      compileParagraphFormatIntents(doc, {
        intents,
        mode: { type: "editing" },
      }).unwrap(),
    ).toBeNull();
  });

  test("replaceText with and without new text preserves block boundaries, open/resolved comments, pending marks, and round-trips", async () => {
    await assertProperty(
      fc.property(
        fc.integer({ min: 3, max: 6 }),
        fc.boolean(),
        fc.constantFrom("none" as const, "open" as const, "resolved" as const),
        fc.boolean(),
        fc.constantFrom("", "x", "hello"),
        fc.integer({ min: 0, max: 2 }),
        fc.integer({ min: 0, max: 2 }),
        (
          paraCount,
          hasBlockBookmark,
          commentState,
          hasPendingDelMark,
          replacementText,
          startOffset,
          endOffset,
        ) => {
          const blocks: BlockContent[] = [];
          const comments: Comment[] = [];
          for (let i = 1; i <= paraCount; i += 1) {
            const content: ParagraphContent[] = [
              { type: "run", content: [{ type: "text", text: `ab${i}` }] },
            ];
            if (commentState !== "none" && i === 1) {
              content.push({ type: "commentRangeStart", id: 1 });
            }
            if (commentState !== "none" && i === paraCount) {
              content.unshift(
                { type: "commentRangeEnd", id: 1 },
                { type: "commentReference", id: 1 },
              );
            }
            blocks.push({
              type: "paragraph",
              paraId: formatParaId(i),
              content,
              ...(i === 1 && hasPendingDelMark
                ? {
                    pPrMark: {
                      kind: "del" as const,
                      info: {
                        id: 50,
                        author: "Other",
                        date: "2026-01-01T00:00:00Z",
                      },
                    },
                  }
                : {}),
              ...(i === 2
                ? { formatting: { alignment: "center" as const } }
                : {}),
              ...(i === paraCount
                ? { formatting: { alignment: "right" as const } }
                : {}),
            });
            if (hasBlockBookmark && i === 2) {
              blocks.push({ type: "bookmarkStart", id: 7, name: "bm7" });
            }
          }
          if (hasBlockBookmark) {
            blocks.push({ type: "bookmarkEnd", id: 7 });
          }
          if (commentState !== "none") {
            comments.push({
              id: 1,
              author: "Alice",
              date: "2026-01-01T00:00:00Z",
              ...(commentState === "resolved" ? { done: true } : {}),
              content: [textParagraph(99, "Note")],
            });
          }
          const doc = makeDoc(
            blocks,
            comments.length > 0 ? { comments } : undefined,
          );
          const intent: EditorIntent = {
            type: "replaceText",
            from: {
              story: OP_STORIES.MAIN,
              blockId: formatParaId(1),
              offset: startOffset,
            },
            to: {
              story: OP_STORIES.MAIN,
              blockId: formatParaId(paraCount),
              offset: endOffset,
            },
            text: replacementText,
          };
          const allocated = allocateEditorIntentIds(doc, intent).unwrap();
          const compiled = compileEditorIntent(doc, {
            intent,
            mode: { type: "editing", newIds: allocated.newIds },
          }).unwrap();
          // Must not use DELETE_BLOCKS shortcut
          expect(
            compiled.ops.some(
              (op) => op.type === DOCUMENT_OP_TYPES.DELETE_BLOCKS,
            ),
          ).toBe(false);
          const applied = applyDocumentOps(doc, compiled.ops).unwrap();
          if (commentState !== "none" && replacementText.length > 0) {
            expect(
              (applied.document.package.document.comments ?? []).some(
                ({ id }) => id === 1,
              ),
            ).toBe(true);
          }
          const undone = applyDocumentOps(
            applied.document,
            applied.inverse,
          ).unwrap();
          assertExactModel(undone.document, doc);
        },
      ),
      {
        id: "replaceText preserves block boundaries, comments, pending marks, and round-trips",
        numRuns: 40,
      },
    );
  });

  test("a direct replacement or paste that cuts pending insertions takes the ids it needs", async () => {
    const TEXT = "abcdef";
    await assertProperty(
      fc.property(
        fc.integer({ min: 1, max: 3 }),
        fc.nat({ max: TEXT.length }),
        fc.nat({ max: TEXT.length }),
        fc.constantFrom("", "text", "one", "two"),
        fc.boolean(),
        (paraCount, left, right, payload, joinsFollower) => {
          const doc = makeDoc([
            ...Array.from({ length: paraCount }, (_, index) => ({
              type: "paragraph" as const,
              paraId: formatParaId(index + 1),
              content: [
                {
                  type: "insertion" as const,
                  info: {
                    id: index + 1,
                    author: "Other",
                    date: "2026-01-01T00:00:00Z",
                  },
                  content: [
                    {
                      type: "run" as const,
                      content: [{ type: "text" as const, text: TEXT }],
                    },
                  ],
                },
              ],
              ...(joinsFollower && index === paraCount - 1
                ? {
                    pPrMark: {
                      kind: "del" as const,
                      info: {
                        id: 50,
                        author: "Other",
                        date: "2026-01-01T00:00:00Z",
                      },
                    },
                  }
                : {}),
            })),
            textParagraph(90, "after", { formatting: { alignment: "center" } }),
          ]);
          const [start, end] =
            paraCount === 1
              ? [Math.min(left, right), Math.max(left, right)]
              : [left, right];
          const range = {
            from: {
              story: OP_STORIES.MAIN,
              blockId: formatParaId(1),
              offset: start,
            },
            to: {
              story: OP_STORIES.MAIN,
              blockId: formatParaId(paraCount),
              offset: end,
            },
          };
          const intent: EditorIntent =
            payload === "" || payload === "text"
              ? { type: "replaceText", ...range, text: payload }
              : {
                  type: "replaceFragment",
                  ...range,
                  paragraphs: (payload === "one" ? ["new"] : ["n", "ew"]).map(
                    (text, index) => textParagraph(100 + index, text),
                  ),
                  openStart: 1,
                  openEnd: 1,
                };
          const { newIds } = allocateEditorIntentIds(doc, intent).unwrap();
          const { ops } = compileEditorIntent(doc, {
            intent,
            mode: { type: "editing", newIds },
          }).unwrap();
          const taken = ops.flatMap((op) =>
            "newIds" in op ? (op.newIds?.revision ?? []) : [],
          );
          expect(new Set(taken).size).toBe(taken.length);
          const applied = applyDocumentOps(doc, ops).unwrap();
          assertExactModel(
            applyDocumentOps(applied.document, applied.inverse).unwrap()
              .document,
            doc,
          );
        },
      ),
      {
        id: "direct edits that cut pending insertions take the ids they need",
        numRuns: 60,
      },
    );
  });

  test("formatRun ops do not carry unused newIds pools", () => {
    const content = Array.from({ length: 50 }, (_, i) =>
      textParagraph(i + 1, `Line ${i + 1}`),
    );
    const doc = makeDoc(content);
    const intent: EditorIntent = {
      type: "formatRun",
      from: { story: OP_STORIES.MAIN, blockId: formatParaId(1), offset: 0 },
      to: { story: OP_STORIES.MAIN, blockId: formatParaId(50), offset: 7 },
      patch: { bold: true },
    };
    const allocated = allocateEditorIntentIds(doc, intent).unwrap();
    const editingCompiled = compileEditorIntent(doc, {
      intent,
      mode: { type: "editing", newIds: allocated.newIds },
    }).unwrap();
    for (const op of editingCompiled.ops) {
      expect("newIds" in op ? op.newIds : undefined).toBeUndefined();
    }

    const trackedCompiled = compileEditorIntent(doc, {
      intent,
      mode: {
        type: "suggesting",
        revision: {
          id: allocated.revisionId,
          author: "Tester",
          date: "2026-01-01T00:00:00Z",
        },
        newIds: allocated.newIds,
      },
    }).unwrap();
    for (const op of trackedCompiled.ops) {
      if ("newIds" in op && op.newIds !== undefined) {
        expect(op.newIds.revision ?? []).toEqual([]);
        expect(op.newIds.control ?? []).toEqual([]);
      }
    }
    const applied = applyDocumentOps(doc, trackedCompiled.ops).unwrap();
    const undone = applyDocumentOps(applied.document, applied.inverse).unwrap();
    assertExactModel(undone.document, doc);
  });
});
