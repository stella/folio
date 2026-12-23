import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { assertExactModel } from "../../../../../test/exactModel";
import { assertProperty } from "../../../../../test/property-testing";
import type {
  BlockContent,
  Document,
  Paragraph,
  ParagraphFormatting,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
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
  OP_STORIES,
  type ParagraphPropsPatch,
} from "../types";

const textParagraph = (
  id: number,
  text: string,
  extra?: Partial<Paragraph>,
): Paragraph => ({
  type: "paragraph",
  paraId: formatParaId(id),
  content: [{ type: "run", content: [{ type: "text", text }] }],
  ...extra,
});

const richDocument = (): Document => {
  const blocks: BlockContent[] = [
    textParagraph(1, "First paragraph"),
    textParagraph(2, "Second plain paragraph"),
    textParagraph(3, "Third plain paragraph", {
      formatting: { alignment: "left" },
    }),
    // Paragraph with bookmark
    {
      type: "paragraph",
      paraId: formatParaId(4),
      content: [
        { type: "bookmarkStart", id: 1, name: "bm1" },
        { type: "run", content: [{ type: "text", text: "Bookmarked text" }] },
        { type: "bookmarkEnd", id: 1 },
      ],
    },
    textParagraph(5, "Fifth plain paragraph"),
    textParagraph(6, "Sixth plain paragraph"),
    // Paragraph with existing tracked insertion by another author
    {
      type: "paragraph",
      paraId: formatParaId(7),
      content: [
        { type: "run", content: [{ type: "text", text: "Before " }] },
        {
          type: "insertion",
          info: { id: 42, author: "Other", date: "2026-01-01T00:00:00Z" },
          content: [
            { type: "run", content: [{ type: "text", text: "inserted" }] },
          ],
        },
      ],
    },
    // Paragraph inside a table
    {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              content: [
                textParagraph(8, "Cell one"),
                textParagraph(9, "Cell two"),
              ],
            },
          ],
        },
      ],
    },
    // Paragraph inside a block content control
    {
      type: "blockSdt",
      properties: { id: 100 },
      content: [textParagraph(10, "In SDT")],
    },
    textParagraph(11, "Penultimate plain paragraph"),
    textParagraph(12, "Last paragraph"),
  ];
  return normalizeForOps({
    package: {
      document: {
        content: blocks,
        sections: [{ content: [...blocks], properties: {} }],
      },
    },
  });
};

describe("bulk selection actions oracle equivalence", () => {
  test("compileParagraphFormatIntents matches sequential compileEditorIntent in editing and suggesting modes", () => {
    const doc = richDocument();
    const patches: ParagraphPropsPatch[] = [
      { alignment: "center" },
      { alignment: "right" },
      { indentLeft: 720 },
      { alignment: "left" },
      { styleId: "Heading1" },
    ];
    const date = "2026-01-02T00:00:00Z";

    assertProperty(
      fc.property(
        fc.shuffledSubarray([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12], {
          minLength: 2,
          maxLength: 10,
        }),
        fc.integer({ min: 0, max: patches.length - 1 }),
        fc.constantFrom("editing" as const, "suggesting" as const),
        (ids, patchIndex, modeKind) => {
          const patch = patches[patchIndex] ?? { alignment: "center" };
          const intents: Extract<EditorIntent, { type: "formatParagraph" }>[] =
            ids.map((id) => ({
              type: "formatParagraph",
              at: {
                story: OP_STORIES.MAIN,
                blockId: formatParaId(id),
                offset: 0,
              },
              patch,
            }));

          // Oracle: sequential compileEditorIntent + applyDocumentOps
          let oracleDoc = doc;
          const oracleRevisions: number[] = [];
          const oracleInverses = [];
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
            }).unwrap();
            const applied = applyDocumentOps(oracleDoc, compiled.ops).unwrap();
            oracleDoc = applied.document;
            oracleRevisions.push(...applied.revisions);
            oracleInverses.unshift(...applied.inverse);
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
          const batched = applyDocumentOps(doc, batchOps ?? []).unwrap();

          assertExactModel(batched.document, oracleDoc);
          expect(batched.revisions).toEqual(oracleRevisions);
          expect(batched.inverse).toEqual(oracleInverses);

          const undone = applyDocumentOps(
            batched.document,
            batched.inverse,
          ).unwrap();
          assertExactModel(undone.document, doc);
        },
      ),
      { id: "compileParagraphFormatIntents oracle equivalence", numRuns: 30 },
    );
  });

  test("compileParagraphFormatIntents returns null for duplicate paragraph targets so later intent sees earlier state", () => {
    const doc = richDocument();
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

  test("replaceText bulk-deletes clean interior paragraphs with one DELETE_BLOCKS and preserves bookmarks/revisions", () => {
    const doc = richDocument();
    // Select across paragraphs 1..12 (contains plain runs, bookmark at 4, insertion at 7, table at 8-9, SDT at 10)
    const from = {
      story: OP_STORIES.MAIN,
      blockId: formatParaId(1),
      offset: 2,
    };
    const to = { story: OP_STORIES.MAIN, blockId: formatParaId(12), offset: 4 };
    const intent: EditorIntent = {
      type: "replaceText",
      from,
      to,
      text: "",
    };
    const allocated = allocateEditorIntentIds(doc, intent).unwrap();
    const compiled = compileEditorIntent(doc, {
      intent,
      mode: { type: "editing", newIds: allocated.newIds },
    }).unwrap();

    // Clean interior runs (2-3, 5-6) should use DELETE_BLOCKS
    expect(
      compiled.ops.some((op) => op.type === DOCUMENT_OP_TYPES.DELETE_BLOCKS),
    ).toBe(true);

    const applied = applyDocumentOps(doc, compiled.ops).unwrap();
    // Undo restores the exact original document including bookmarks, table, SDT, and tracked insertion
    const undone = applyDocumentOps(applied.document, applied.inverse).unwrap();
    assertExactModel(undone.document, doc);

    // Also test a pure plain-paragraph document: 20 paragraphs -> 1 DELETE_BLOCKS, undo has 1 INSERT_BLOCKS
    const plainContent = Array.from({ length: 20 }, (_, i) =>
      textParagraph(
        i + 1,
        `Paragraph ${i + 1}`,
        i === 0
          ? { formatting: { alignment: "center" } as ParagraphFormatting }
          : undefined,
      ),
    );
    const plainDoc = normalizeForOps({
      package: {
        document: {
          content: plainContent,
          sections: [{ content: [...plainContent], properties: {} }],
        },
      },
    });
    const plainDel: EditorIntent = {
      type: "replaceText",
      from: { story: OP_STORIES.MAIN, blockId: formatParaId(1), offset: 0 },
      to: { story: OP_STORIES.MAIN, blockId: formatParaId(20), offset: 12 },
      text: "",
    };
    const plainCompiled = compileEditorIntent(plainDoc, {
      intent: plainDel,
      mode: { type: "editing" },
    }).unwrap();
    const deleteBlocksOps = plainCompiled.ops.filter(
      (op) => op.type === DOCUMENT_OP_TYPES.DELETE_BLOCKS,
    );
    expect(deleteBlocksOps).toHaveLength(1);
    const plainApplied = applyDocumentOps(plainDoc, plainCompiled.ops).unwrap();
    expect(
      plainApplied.inverse.filter(
        (op) =>
          op.type === DOCUMENT_OP_TYPES.INSERT_BLOCKS ||
          op.type === DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
      ),
    ).toHaveLength(1);
    expect(plainApplied.inverse.length).toBeLessThanOrEqual(4);
    assertExactModel(
      applyDocumentOps(plainApplied.document, plainApplied.inverse).unwrap()
        .document,
      plainDoc,
    );
  });

  test("formatRun ops do not carry unused newIds pools", () => {
    const content = Array.from({ length: 50 }, (_, i) =>
      textParagraph(i + 1, `Line ${i + 1}`),
    );
    const doc = normalizeForOps({
      package: {
        document: {
          content,
          sections: [{ content: [...content], properties: {} }],
        },
      },
    });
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

    // Tracked formatRun also carries no unused pools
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
    // Applying the compiled ops succeeds and undoes cleanly
    const applied = applyDocumentOps(doc, trackedCompiled.ops).unwrap();
    const undone = applyDocumentOps(applied.document, applied.inverse).unwrap();
    assertExactModel(undone.document, doc);
    void applyDocumentOp;
  });
});
