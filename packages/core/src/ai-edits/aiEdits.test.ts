import { describe, expect, spyOn, test } from "bun:test";
import { type MarkSpec, Schema } from "prosemirror-model";
import { EditorState } from "prosemirror-state";
import type { Transaction } from "prosemirror-state";
import { TableMap } from "prosemirror-tables";
import { ReplaceStep } from "prosemirror-transform";

import { expectParagraphBlock } from "../../../../test/paragraphBlock";
import { requireMarkType, requireNodeType } from "../../../../test/schemaTypes";
import {
  applyFolioAIEditOperations,
  previewFolioAIEditOperationsWithResult,
} from "../__tests__/reference-editor/apply";
import {
  acceptAIEditRevision,
  acceptAllChanges,
  rejectAIEditRevision,
  rejectAllChanges,
} from "../__tests__/reference-editor/comments";
import { applyFolioDocumentOperations } from "../__tests__/reference-editor/document-operations-apply";
import { NO_NUMBERING_IDS_IN_USE } from "../docx/numberingIds";
import { RUN_FORMATTING_MARK_NAMES } from "../prosemirror/runFormattingMarkNames";
import { schema as editorSchema } from "../prosemirror/schema";
import { createStyleResolver } from "../prosemirror/styles/styleResolver";
import { type FolioWordDiffOptions } from "./applyTypes";
import { resolveFolioAITextRange } from "./blockRange";
import { getTrackedChangesFromDoc } from "./read";
import {
  createFolioAIEditSnapshot,
  createFolioAIEditSnapshotWithStyleResolver,
  createFolioAITextRangeHandle,
} from "./snapshot";
import type { FolioAIEditApplyMode, FolioAIEditOperation } from "./types";
import {
  createScopedWordDiffOptions,
  wordDiffSessionFromOptions,
} from "./word-diff";

/**
 * The test's own marks, plus the editor's run-formatting marks it lacks:
 * formatting is written with the marks of the schema the text belongs to.
 */
const withEditorRunMarks = (
  own: Record<string, MarkSpec>,
): Record<string, MarkSpec> => {
  const marks = { ...own };
  editorSchema.spec.marks.forEach((name, spec) => {
    if (!(name in marks) && RUN_FORMATTING_MARK_NAMES.has(name))
      marks[name] = spec;
  });
  return marks;
};

const schema = new Schema({
  nodes: {
    doc: { content: "block+" },
    paragraph: {
      content: "inline*",
      group: "block",
      attrs: {
        listMarker: { default: null },
        pageBreakBefore: { default: null },
        pPrMark: { default: null },
        styleId: { default: null },
        // Identity attrs — must NOT be copied when a new block is
        // synthesized from a sibling, otherwise downstream tracking
        // sees duplicate IDs.
        paraId: { default: null },
        textId: { default: null },
        defaultTextFormatting: { default: null },
      },
    },
    text: { group: "inline" },
    // An inline image is content a block deletion has to take with it; a
    // bookmark boundary is a zero-width anchor it must leave alone, because
    // the format cannot say one was deleted outside a hyperlink.
    image: {
      inline: true,
      group: "inline",
      atom: true,
      attrs: { src: { default: "" } },
    },
    pageBreakRun: {
      inline: true,
      group: "inline",
      atom: true,
      attrs: { clear: { default: null } },
    },
    math: {
      inline: true,
      group: "inline",
      atom: true,
      attrs: {
        display: { default: "inline" },
        ommlXml: { default: "" },
        plainText: { default: "" },
      },
    },
    bookmarkBoundary: requireNodeType(editorSchema, "bookmarkBoundary").spec,
    table: {
      content: "tableRow+",
      group: "block",
      tableRole: "table",
      attrs: {
        columnWidths: { default: null },
        _originalFormatting: { default: null },
      },
    },
    tableRow: {
      content: "tableCell*",
      tableRole: "row",
      attrs: {
        trIns: { default: null },
        trDel: { default: null },
        hidden: { default: false },
      },
    },
    tableCell: {
      content: "block+",
      tableRole: "cell",
      attrs: {
        colspan: { default: 1 },
        rowspan: { default: 1 },
        colwidth: { default: null },
        verticalAlign: { default: null },
        tcPrChange: { default: null },
        cellMarker: { default: null },
        _originalFormatting: { default: null },
        _preserveVMergeRestart: { default: null },
        _docxVMergeContinuationCells: { default: null },
      },
    },
  },
  marks: withEditorRunMarks({
    insertion: {
      attrs: {
        revisionId: {},
        author: {},
        date: {},
      },
      toDOM: () => ["ins", 0],
    },
    deletion: {
      attrs: {
        revisionId: {},
        author: {},
        date: {},
      },
      toDOM: () => ["del", 0],
    },
    runPropertyChange: {
      attrs: {
        changes: { default: [] },
      },
      toDOM: () => ["span", 0],
    },
    comment: {
      attrs: {
        commentId: {},
      },
      toDOM: (mark) => [
        "span",
        { "data-comment-id": mark.attrs["commentId"] },
        0,
      ],
    },
    bold: {
      toDOM: () => ["strong", 0],
    },
    italic: {
      toDOM: () => ["em", 0],
    },
    fontSize: {
      attrs: {
        size: { default: 24 },
      },
      toDOM: (mark) => [
        "span",
        { style: `font-size: ${Number(mark.attrs["size"]) / 2}pt` },
        0,
      ],
    },
    fontFamily: {
      attrs: {
        ascii: { default: null },
        hAnsi: { default: null },
      },
      toDOM: () => ["span", 0],
    },
    underline: {
      attrs: {
        style: { default: "single" },
      },
      toDOM: () => ["u", 0],
    },
  }),
});

type BlockSpec =
  | string
  | {
      text: string;
      listMarker?: string;
      pageBreakBefore?: boolean;
      paraId?: string;
      styleId?: string;
      textId?: string;
    };

const makeState = (blocks: BlockSpec[]) =>
  EditorState.create({
    schema,
    doc: schema.node(
      "doc",
      null,
      blocks.map((block) => {
        const text = typeof block === "string" ? block : block.text;
        const attrs =
          typeof block === "string"
            ? {}
            : {
                listMarker: block.listMarker ?? null,
                pageBreakBefore: block.pageBreakBefore ?? null,
                paraId: block.paraId ?? null,
                styleId: block.styleId ?? null,
                textId: block.textId ?? null,
              };
        return schema.node(
          "paragraph",
          attrs,
          text.length === 0 ? [] : [schema.text(text)],
        );
      }),
    ),
  });

const makeView = (state: EditorState) => {
  const view = {
    state,
    dispatch(transaction: Transaction) {
      view.state = view.state.apply(transaction);
    },
  };
  return view;
};

const makePageBreakState = () =>
  EditorState.create({
    schema,
    doc: schema.node("doc", null, [
      schema.node("paragraph", { paraId: "AAAA0001" }, [
        schema.text("A"),
        schema.node("pageBreakRun", { clear: "all" }),
        schema.text("B"),
      ]),
    ]),
  });

/**
 * Helpers for the boundary tests below: build a single-paragraph
 * doc whose runs carry pre-existing tracked-change marks. Lets us
 * write declarative input like ["plain", ["del", "shall"], ["ins",
 * "must"], "plain"] instead of hand-rolling schema.text per call.
 */
type PreexistingRun = string | ["ins" | "del", string, number?]; // [kind, text, optional revisionId]

const makeTrackedDoc = (
  runs: PreexistingRun[],
): { state: EditorState; doc: ReturnType<typeof schema.node> } => {
  const insertionType = requireMarkType(schema, "insertion");
  const deletionType = requireMarkType(schema, "deletion");
  const date = "2026-01-01T00:00:00.000Z";
  const textNodes = runs.flatMap((run) => {
    if (typeof run === "string") {
      return run.length === 0 ? [] : [schema.text(run)];
    }
    const [kind, text, revisionId = 100] = run;
    if (text.length === 0) {
      return [];
    }
    const mark =
      kind === "ins"
        ? insertionType.create({ revisionId, author: "PriorUser", date })
        : deletionType.create({ revisionId, author: "PriorUser", date });
    return [schema.text(text, [mark])];
  });
  const doc = schema.node("doc", null, [
    schema.node("paragraph", {}, textNodes),
  ]);
  return { state: EditorState.create({ schema, doc }), doc };
};

const collectMarksByText = (state: EditorState): Record<string, string[]> => {
  const marksByText: Record<string, string[]> = {};
  state.doc.descendants((node) => {
    if (!node.isText) {
      return;
    }
    marksByText[node.text ?? ""] = node.marks.map((m) => m.type.name);
  });
  return marksByText;
};

describe("Folio AI edit operations", () => {
  test("reads a vertical merge revision preserved on a collapsed continuation cell", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node(
            "tableCell",
            {
              rowspan: 3,
              _docxVMergeContinuationCells: [
                {
                  type: "tableCell",
                  formatting: { vMerge: "continue" },
                  structuralChange: {
                    type: "tableCellMerge",
                    info: { id: 90, author: "Reviewer", date: "2026-07-16" },
                    verticalMerge: "continue",
                  },
                  content: [{ type: "paragraph", content: [] }],
                },
                {
                  type: "tableCell",
                  formatting: { vMerge: "continue" },
                  structuralChange: {
                    type: "tableCellMerge",
                    info: { id: 90, author: "Reviewer", date: "2026-07-16" },
                    verticalMerge: "continue",
                  },
                  content: [{ type: "paragraph", content: [] }],
                },
              ],
            },
            [
              schema.node("paragraph", { paraId: "merge-origin" }, [
                schema.text("Merged content"),
              ]),
            ],
          ),
        ]),
        schema.node("tableRow"),
        schema.node("tableRow"),
      ]),
    ]);

    expect(getTrackedChangesFromDoc(doc)).toEqual([
      {
        id: 90,
        type: "cellMerged",
        author: "Reviewer",
        date: "2026-07-16",
        text: "Merged content",
        blockId: "merge-origin",
        part: { type: "story", story: { type: "main" } },
      },
    ]);
  });

  test("rejects invalid text range boundaries", () => {
    expect(
      createFolioAITextRangeHandle({
        blockId: "",
        text: "text",
        startOffset: 0,
        endOffset: 4,
      }),
    ).toBeNull();
    expect(
      createFolioAITextRangeHandle({
        blockId: "block",
        text: "text",
        startOffset: 2,
        endOffset: 2,
      }),
    ).toBeNull();
  });

  test("replaces one exact occurrence through a stable text range", () => {
    const view = makeView(makeState(["repeat repeat"]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);
    const block = snapshot.blocks.at(0);
    if (!block) {
      throw new Error("expected a block");
    }
    const range = createFolioAITextRangeHandle({
      blockId: block.id,
      text: block.text,
      startOffset: 7,
      endOffset: 13,
    });
    if (!range) {
      throw new Error("expected a range");
    }

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        { id: "range-1", type: "replaceRange", range, replace: "done" },
      ],
      mode: "direct",
    });

    expect(result.applied.map(({ id }) => id)).toEqual(["range-1"]);
    expect(view.state.doc.textContent).toBe("repeat done");
  });

  test("keeps one-sided text edits outside an adjacent page-break carrier", () => {
    const view = makeView(makePageBreakState());
    const snapshot = createFolioAIEditSnapshot(view.state.doc);
    const range = createFolioAITextRangeHandle({
      blockId: "AAAA0001",
      text: "AB",
      startOffset: 0,
      endOffset: 1,
    });
    if (range === null) {
      throw new Error("expected a range");
    }

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [{ id: "left", type: "replaceRange", range, replace: "X" }],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.textContent).toBe("XB");
    expect(view.state.doc.child(0).childCount).toBe(3);
    expect(view.state.doc.child(0).child(1).type.name).toBe("pageBreakRun");
    expect(view.state.doc.child(0).child(1).attrs["clear"]).toBe("all");
  });

  test("fails closed before generic text operations can cross a page-break carrier", () => {
    const view = makeView(makePageBreakState());
    const before = view.state.doc;
    const snapshot = createFolioAIEditSnapshot(before);
    const range = createFolioAITextRangeHandle({
      blockId: "AAAA0001",
      text: "AB",
      startOffset: 0,
      endOffset: 2,
    });
    if (range === null) {
      throw new Error("expected a range");
    }

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        { id: "replace-range", type: "replaceRange", range, replace: "X" },
        {
          id: "comment-range",
          type: "commentOnRange",
          range,
          comment: { text: "Review" },
        },
        {
          id: "format-range",
          type: "formatRange",
          range,
          formatting: { bold: true },
        },
        {
          id: "replace-inline",
          type: "replaceInBlock",
          blockId: "AAAA0001",
          find: "AB",
          replace: "X",
        },
        {
          id: "replace-block",
          type: "replaceBlock",
          blockId: "AAAA0001",
          text: "X",
        },
      ],
      mode: "direct",
      createCommentId: () => 42,
    });

    expect(result.applied).toEqual([]);
    expect(result.skipped).toEqual([
      { id: "replace-range", reason: "unsupportedBlock" },
      { id: "comment-range", reason: "unsupportedBlock" },
      { id: "format-range", reason: "unsupportedBlock" },
      { id: "replace-inline", reason: "unsupportedBlock" },
      { id: "replace-block", reason: "unsupportedBlock" },
    ]);
    expect(view.state.doc.eq(before)).toBe(true);
  });

  test("comments and formats an exact text range", () => {
    const view = makeView(makeState(["before target after"]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);
    const block = snapshot.blocks.at(0);
    if (!block) {
      throw new Error("expected a block");
    }
    const range = createFolioAITextRangeHandle({
      blockId: block.id,
      text: block.text,
      startOffset: 7,
      endOffset: 13,
    });
    if (!range) {
      throw new Error("expected a range");
    }

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "comment",
          type: "commentOnRange",
          range,
          comment: { text: "Review" },
        },
        {
          id: "format",
          type: "formatRange",
          range,
          formatting: { bold: true },
        },
      ],
      mode: "direct",
      createCommentId: () => 42,
    });

    expect(result.applied.map(({ id }) => id).toSorted()).toEqual([
      "comment",
      "format",
    ]);
    const target = view.state.doc.nodeAt(8);
    expect(target?.marks.map((mark) => mark.type.name).toSorted()).toEqual([
      "bold",
      "comment",
      "runFormattingOverride",
    ]);
    expect(
      createFolioAIEditSnapshot(view.state.doc)
        .blocks.at(0)
        ?.previewRuns?.find(({ text }) => text === "target")?.directFormatting,
    ).toEqual({ bold: true });
  });

  test("tracks range formatting and supports accepting or rejecting it", () => {
    const applyFormatting = () => {
      const view = makeView(makeState(["target"]));
      const snapshot = createFolioAIEditSnapshot(view.state.doc);
      const block = snapshot.blocks.at(0);
      const range = block
        ? createFolioAITextRangeHandle({
            blockId: block.id,
            text: block.text,
            startOffset: 0,
            endOffset: 6,
          })
        : null;
      if (!range) {
        throw new Error("expected a range");
      }
      const result = applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view,
        snapshot,
        operations: [
          {
            id: "format",
            type: "formatRange",
            range,
            formatting: { italic: true },
          },
        ],
        author: "Reviewer",
      });
      const revisionId = result.applied.at(0)?.revisionId;
      if (revisionId === undefined) {
        throw new Error("expected a formatting revision");
      }
      return { view, revisionId };
    };

    const accepting = applyFormatting();
    expect(collectMarksByText(accepting.view.state)).toEqual({
      target: ["runPropertyChange", "italic", "runFormattingOverride"],
    });
    expect(getTrackedChangesFromDoc(accepting.view.state.doc)).toEqual([
      expect.objectContaining({
        id: accepting.revisionId,
        type: "formatting",
        author: "Reviewer",
        text: "target",
      }),
    ]);
    acceptAIEditRevision(accepting.revisionId)(
      accepting.view.state,
      accepting.view.dispatch,
    );
    expect(collectMarksByText(accepting.view.state)).toEqual({
      target: ["italic", "runFormattingOverride"],
    });
    expect(
      createFolioAIEditSnapshot(accepting.view.state.doc)
        .blocks.at(0)
        ?.previewRuns?.at(0)?.directFormatting,
    ).toEqual({ italic: true });

    const rejecting = applyFormatting();
    rejectAIEditRevision(rejecting.revisionId)(
      rejecting.view.state,
      rejecting.view.dispatch,
    );
    expect(collectMarksByText(rejecting.view.state)).toEqual({ target: [] });
  });

  test("does not invent a formatting revision for an unchanged range", () => {
    const view = makeView(makeState(["target"]));
    const italic = schema.marks["italic"]?.create();
    if (!italic) {
      throw new Error("missing italic mark");
    }
    view.dispatch(view.state.tr.addMark(1, 7, italic));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);
    const block = snapshot.blocks.at(0);
    const range = block
      ? createFolioAITextRangeHandle({
          blockId: block.id,
          text: block.text,
          startOffset: 0,
          endOffset: 6,
        })
      : null;
    if (!range) {
      throw new Error("expected a range");
    }
    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "format",
          type: "formatRange",
          range,
          formatting: { italic: true },
        },
      ],
    });
    expect(result.skipped).toEqual([{ id: "format", reason: "noopOperation" }]);
  });

  test("refuses a second formatting owner instead of stacking run-property revisions", () => {
    const applyFormatting = () => {
      const view = makeView(makeState(["target"]));
      const snapshot = createFolioAIEditSnapshot(view.state.doc);
      const block = snapshot.blocks.at(0);
      const range = block
        ? createFolioAITextRangeHandle({
            blockId: block.id,
            text: block.text,
            startOffset: 0,
            endOffset: 6,
          })
        : null;
      if (!range) {
        throw new Error("expected a range");
      }
      const result = applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view,
        snapshot,
        operations: [
          {
            id: "bold",
            type: "formatRange",
            range,
            formatting: { bold: true },
          },
          {
            id: "italic",
            type: "formatRange",
            range,
            formatting: { italic: true },
          },
        ],
      });
      // In input order: the italic would stack on the bold's pending change.
      expect(result.applied.map(({ id }) => id)).toEqual(["bold"]);
      expect(result.skipped).toEqual([
        { id: "italic", reason: "pendingRunPropertyChange" },
      ]);
      expect(getTrackedChangesFromDoc(view.state.doc)).toHaveLength(1);
      return view;
    };

    const accepting = applyFormatting();
    acceptAllChanges()(accepting.state, accepting.dispatch);
    expect(collectMarksByText(accepting.state)).toEqual({
      target: ["bold", "runFormattingOverride"],
    });

    const rejecting = applyFormatting();
    rejectAllChanges()(rejecting.state, rejecting.dispatch);
    expect(collectMarksByText(rejecting.state)).toEqual({ target: [] });
  });

  test("rejects a range whose selected text hash is stale", () => {
    const view = makeView(makeState(["repeat repeat"]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);
    const block = snapshot.blocks.at(0);
    if (!block) {
      throw new Error("expected a block");
    }
    const range = createFolioAITextRangeHandle({
      blockId: block.id,
      text: "repeat changed",
      startOffset: 7,
      endOffset: 14,
    });
    if (!range) {
      throw new Error("expected a range");
    }

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        { id: "range-1", type: "replaceRange", range, replace: "done" },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([{ id: "range-1", reason: "staleRange" }]);
    expect(view.state.doc.textContent).toBe("repeat repeat");
  });

  test("creates a simple AI-facing block snapshot", () => {
    const state = makeState([
      "Opening paragraph.",
      { listMarker: "7.5.1", text: "Payment one." },
    ]);

    const snapshot = createFolioAIEditSnapshot(state.doc);

    expect(snapshot.blocks).toEqual([
      {
        id: "seq-0001",
        kind: "paragraph",
        statedNumbering: { kind: "inherit" },
        text: "Opening paragraph.",
      },
      {
        id: "seq-0002",
        kind: "listItem",
        displayLabel: "7.5.1",
        statedNumbering: { kind: "inherit" },
        text: "Payment one.",
      },
    ]);
    expect(snapshot.anchors["seq-0001"]?.contentHash).toMatch(
      /^[0-9a-f]{32}$/u,
    );
  });

  test("snapshots explicit page-break topology separately from clean text", () => {
    const snapshot = createFolioAIEditSnapshot(makePageBreakState().doc);

    expect(snapshot.blocks.at(0)).toMatchObject({
      id: "AAAA0001",
      text: "AB",
      structuralBoundaries: [{ type: "pageBreak", offset: 1, clear: "all" }],
    });
    expect(snapshot.anchors["AAAA0001"]?.structuralBoundaryHash).toMatch(/^h/u);
  });

  test("omits a pending deletion from clean topology while retaining its mutation boundary", () => {
    const deletion = requireMarkType(schema, "deletion").create({
      revisionId: 44,
      author: "Reviewer",
      date: "2026-09-09T00:00:00.000Z",
    });
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { paraId: "AAAA0001" }, [
        schema.text("A"),
        schema.node("pageBreakRun").mark([deletion]),
        schema.text("B"),
      ]),
    ]);
    const snapshot = createFolioAIEditSnapshot(doc);
    const range = createFolioAITextRangeHandle({
      blockId: "AAAA0001",
      text: "AB",
      startOffset: 0,
      endOffset: 2,
    });
    if (range === null) {
      throw new Error("Expected text range handle");
    }

    expect(
      expectParagraphBlock(snapshot.blocks.at(0)).structuralBoundaries,
    ).toBeUndefined();
    expect(resolveFolioAITextRange({ range, doc, snapshot })).toBeNull();
  });

  test("treats changed page-break topology as a changed block before mutation", () => {
    const original = makePageBreakState();
    const snapshot = createFolioAIEditSnapshot(original.doc);
    const view = makeView(makeState([{ paraId: "AAAA0001", text: "AB" }]));

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "replace",
          type: "replaceInBlock",
          blockId: "AAAA0001",
          find: "A",
          replace: "X",
        },
      ],
      mode: "direct",
    });

    expect(result.applied).toEqual([]);
    expect(result.skipped).toEqual([{ id: "replace", reason: "changedBlock" }]);
    expect(view.state.doc.textContent).toBe("AB");
  });

  test("an entirely empty document is one blank block", () => {
    const state = makeState([""]);

    const snapshot = createFolioAIEditSnapshot(state.doc);

    // An empty document is one blank paragraph, not no blocks, and it is a
    // block like any other: an operation can address it and replace it. The
    // blank sequence numbers it, so `seq-NNNN` keeps counting only the
    // paragraphs that carry text.
    expect(snapshot.blocks).toEqual([
      {
        id: "blank-0001",
        kind: "paragraph",
        statedNumbering: { kind: "inherit" },
        text: "",
      },
    ]);
    expect(snapshot.anchors["blank-0001"]).toMatchObject({
      id: "blank-0001",
      text: "",
      normalizedText: "",
      hashOccurrenceCount: 1,
    });
  });

  test("an empty table cell is a blank block that names its cell", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [schema.node("paragraph")]),
        ]),
      ]),
    ]);
    const state = EditorState.create({ schema, doc });

    const snapshot = createFolioAIEditSnapshot(state.doc);

    // An empty cell is part of the table's shape, so it is addressable and
    // carries its location. The document is not empty: its one blank block
    // sits in a table rather than in the body.
    expect(snapshot.blocks).toEqual([
      {
        id: "blank-0001",
        kind: "paragraph",
        statedNumbering: { kind: "inherit" },
        text: "",
        table: {
          outerTableIndex: 0,
          tableIndex: 0,
          rowIndex: 0,
          cellIndex: 0,
          gridColumnIndex: 0,
          columnSpan: 1,
          rowSpan: 1,
          paragraphIndex: 0,
        },
      },
    ]);
    expect(snapshot.anchors["blank-0001"]).toMatchObject({
      id: "blank-0001",
      text: "",
    });
  });

  test("hides text inside a hidden table row from the AI-facing snapshot", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", { hidden: true }, [
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [schema.text("Hidden secret")]),
          ]),
        ]),
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [schema.text("Visible")]),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({ schema, doc });

    const snapshot = createFolioAIEditSnapshot(state.doc);

    expect(snapshot.blocks.map((block) => block.text)).toEqual(["Visible"]);
    expect(
      Object.values(snapshot.anchors).some((anchor) =>
        anchor.text.includes("Hidden secret"),
      ),
    ).toBe(false);
  });

  // The snapshot skips a hidden row's whole subtree, so resolution has to skip
  // it too. A paraId reused across a hidden and a visible paragraph otherwise
  // resolved the visible block onto content no reader can see, and edited it
  // there — content the operation was never addressed to.
  test("resolves past a hidden row that reuses a visible paragraph's paraId", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", { hidden: true }, [
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: "AAAA0001" }, [
              schema.text("Hidden secret"),
            ]),
          ]),
        ]),
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: "AAAA0001" }, [
              schema.text("Visible"),
            ]),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({ schema, doc });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "replace",
          type: "replaceBlock",
          blockId: "AAAA0001",
          text: "Rewritten",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    const texts: string[] = [];
    view.state.doc.descendants((node) => {
      if (node.type.name === "paragraph") {
        texts.push(node.textContent);
      }
    });
    expect(texts).toEqual(["Hidden secret", "Rewritten"]);
  });

  test("snapshot uses sequential fallback ids for duplicate paraIds", () => {
    const state = makeState([
      { text: "First paragraph.", paraId: "AAAA0001" },
      { text: "Second paragraph.", paraId: "AAAA0001" },
      { text: "Third paragraph.", paraId: "BBBB0002" },
    ]);

    const snapshot = createFolioAIEditSnapshot(state.doc);

    expect(snapshot.blocks.map((block) => block.id)).toEqual([
      "AAAA0001",
      "seq-0002",
      "BBBB0002",
    ]);
    expect(snapshot.anchors["AAAA0001"]?.text).toBe("First paragraph.");
    expect(snapshot.anchors["seq-0002"]?.text).toBe("Second paragraph.");
    expect(snapshot.anchors["BBBB0002"]?.text).toBe("Third paragraph.");
  });

  test("captures paragraph style ids in the AI-facing block snapshot", () => {
    const state = makeState([
      { styleId: "ClauseHeading1", text: "Payment terms" },
    ]);

    const snapshot = createFolioAIEditSnapshot(state.doc);

    expect(snapshot.blocks[0]).toMatchObject({
      id: "seq-0001",
      styleId: "ClauseHeading1",
      text: "Payment terms",
    });
  });

  test("captures heading styles as one-based outline levels, whatever the id", () => {
    // The style id is a localized, document-local token; the built-in `w:name`
    // and the outline level are what say "heading 2".
    const styles = createStyleResolver({
      styles: [
        {
          styleId: "Heading2",
          type: "paragraph",
          name: "heading 2",
          pPr: { outlineLevel: { kind: "heading", level: 1 } },
        },
        { styleId: "Cmsor2", type: "paragraph", name: "heading 2" },
      ],
    });
    for (const styleId of ["Heading2", "Cmsor2"]) {
      const state = makeState([{ styleId, text: "Payment terms" }]);
      expect(
        createFolioAIEditSnapshotWithStyleResolver(state.doc, styles).blocks.at(
          0,
        ),
      ).toMatchObject({
        kind: "heading",
        headingLevel: 2,
        displayLabel: styleId,
      });
    }
  });

  test("captures formatted preview runs in the AI-facing block snapshot", () => {
    const boldType = requireMarkType(schema, "bold");
    const italicType = requireMarkType(schema, "italic");
    const fontSizeType = requireMarkType(schema, "fontSize");
    const fontFamilyType = requireMarkType(schema, "fontFamily");
    const underlineType = requireMarkType(schema, "underline");
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [
        schema.node("paragraph", {}, [
          schema.text("Plain "),
          schema.text("Styled", [
            boldType.create(),
            italicType.create(),
            underlineType.create({ style: "single" }),
            fontSizeType.create({ size: 28 }),
            fontFamilyType.create({ ascii: "Aptos", hAnsi: "Aptos" }),
          ]),
          schema.text(" No underline", [
            underlineType.create({ style: "none" }),
          ]),
        ]),
      ]),
    });

    const snapshot = createFolioAIEditSnapshot(state.doc);

    expect(snapshot.blocks[0]?.text).toBe("Plain Styled No underline");
    expect(snapshot.blocks[0]?.previewRuns).toEqual([
      { text: "Plain " },
      {
        text: "Styled",
        bold: true,
        italic: true,
        underline: true,
        fontFamily: "Aptos",
        fontSizePt: 14,
        directFormatting: {
          bold: true,
          italic: true,
          underline: true,
          fontFamily: "Aptos",
          fontSizePt: 14,
        },
      },
      { text: " No underline" },
    ]);
  });

  test("distinguishes inherited formatting from direct run formatting", () => {
    const fontSizeType = requireMarkType(schema, "fontSize");
    const fontFamilyType = requireMarkType(schema, "fontFamily");
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [
        schema.node(
          "paragraph",
          {
            defaultTextFormatting: {
              fontFamily: { ascii: "Arial", hAnsi: "Arial" },
              fontSize: 22,
            },
          },
          [
            schema.text("Inherited ", [
              fontSizeType.create({ size: 22 }),
              fontFamilyType.create({ ascii: "Arial", hAnsi: "Arial" }),
            ]),
            schema.text("Direct", [
              fontSizeType.create({ size: 24 }),
              fontFamilyType.create({ ascii: "Georgia", hAnsi: "Georgia" }),
            ]),
          ],
        ),
      ]),
    });

    expect(
      createFolioAIEditSnapshot(state.doc).blocks.at(0)?.previewRuns,
    ).toEqual([
      { text: "Inherited ", fontFamily: "Arial", fontSizePt: 11 },
      {
        text: "Direct",
        fontFamily: "Georgia",
        fontSizePt: 12,
        directFormatting: { fontFamily: "Georgia", fontSizePt: 12 },
      },
    ]);
  });

  test("does not render explicit underline none as a formatted preview run", () => {
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [
        schema.node(
          "paragraph",
          { defaultTextFormatting: { underline: { style: "none" } } },
          [schema.text("Cleared underline")],
        ),
      ]),
    });

    const snapshot = createFolioAIEditSnapshot(state.doc);

    expect(snapshot.blocks[0]?.previewRuns).toBeUndefined();
  });

  test("applies safe replacements as tracked changes with an attached comment", () => {
    const view = makeView(makeState(["The buyer shall pay."]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "seq-0001",
          find: "shall",
          replace: "must",
          comment: { text: "Modernised obligation wording." },
        },
      ],
      author: "AI",
      createCommentId: () => 42,
    });

    expect(result.applied).toHaveLength(1);
    expect(result.applied[0]).toMatchObject({ id: "op-1", commentId: 42 });
    expect(typeof result.applied[0]?.revisionId).toBe("number");
    expect(result.skipped).toEqual([]);
    expect(view.state.doc.textContent).toBe("The buyer shallmust pay.");

    const marksByText: Record<string, string[]> = {};
    view.state.doc.descendants((node) => {
      if (!node.isText) {
        return;
      }
      marksByText[node.text ?? ""] = node.marks.map((mark) => mark.type.name);
    });
    expect(marksByText["shall"]).toContain("deletion");
    expect(marksByText["must"]).toContain("insertion");
    expect(marksByText["must"]).toContain("comment");
  });

  test("skips a replacement when the user changed the target block", () => {
    const originalState = makeState(["The buyer shall pay."]);
    const snapshot = createFolioAIEditSnapshot(originalState.doc);
    const view = makeView(makeState(["The buyer must pay."]));

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "seq-0001",
          find: "shall",
          replace: "must",
        },
      ],
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "op-1", reason: "changedBlock" }],
    });
    expect(view.state.doc.textContent).toBe("The buyer must pay.");
  });

  test("inserts a new block after a list item and inherits its marker attrs", () => {
    const view = makeView(
      makeState([{ listMarker: "7.5.1", text: "Payment one." }]),
    );
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "Payment two.",
          inheritFormatting: true,
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.childCount).toBe(2);
    expect(view.state.doc.child(1).attrs["listMarker"]).toBe("7.5.1");
    expect(view.state.doc.child(1).textContent).toBe("Payment two.");
  });

  test("does not over-reject when another block shares the same content hash", () => {
    // The freshness gate must check the target block, not the
    // global count of matching hashes — a sibling with the same
    // text getting edited shouldn't skip an op on an unchanged
    // target.
    const originalState = makeState(["Payment.", "Payment.", "Other text."]);
    const snapshot = createFolioAIEditSnapshot(originalState.doc);
    const view = makeView(makeState(["Payment.", "Tweaked.", "Other text."]));

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "seq-0001",
          find: "Payment",
          replace: "Charge",
        },
      ],
      mode: "direct",
    });

    expect(result.applied).toHaveLength(1);
    expect(result.skipped).toEqual([]);
    expect(view.state.doc.firstChild?.textContent).toBe("Charge.");
  });

  test("survives an unrelated insertion before the target block", () => {
    // The resolver must locate the target block by its content
    // signature, not by the snapshot's raw absolute offset — async
    // insertions before the target shift every later position.
    const originalState = makeState(["First paragraph.", "Target paragraph."]);
    const snapshot = createFolioAIEditSnapshot(originalState.doc);
    // Live doc gained a new block at the top after the snapshot.
    const view = makeView(
      makeState([
        "Inserted before the snapshot was taken.",
        "First paragraph.",
        "Target paragraph.",
      ]),
    );

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "seq-0002",
          find: "Target",
          replace: "Renamed",
        },
      ],
      mode: "direct",
    });

    expect(result.applied).toHaveLength(1);
    expect(result.skipped).toEqual([]);
    expect(view.state.doc.child(2).textContent).toBe("Renamed paragraph.");
  });

  test("paraId-anchored op resolves the right block when a same-text duplicate appears before it", () => {
    // Reproduces the chatgpt-codex review concern on #473: with
    // hash+ordinal-only lookup, a duplicate of the snapshot block's
    // text inserted BEFORE the target between snapshot and apply
    // would steal the ordinal and the op would mutate the wrong
    // block. The paraId-direct path keeps the lookup pinned to the
    // originally-referenced paragraph.
    const originalState = makeState([
      { text: "Other paragraph.", paraId: "10000000" },
      { text: "Payment.", paraId: "AAAA0001" },
    ]);
    const snapshot = createFolioAIEditSnapshot(originalState.doc);
    // Live doc has a NEW paragraph with the same text "Payment."
    // inserted BEFORE the original target. Hash+ordinal would now
    // bucket [insertedDup, originalTarget] under the same hash and
    // pick index 0 (the duplicate), mutating the wrong block.
    const view = makeView(
      makeState([
        { text: "Other paragraph.", paraId: "10000000" },
        { text: "Payment.", paraId: "BBBB0002" },
        { text: "Payment.", paraId: "AAAA0001" },
      ]),
    );

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "AAAA0001",
          find: "Payment",
          replace: "Charge",
        },
      ],
      mode: "direct",
    });

    expect(result.applied).toHaveLength(1);
    expect(result.skipped).toEqual([]);
    // The BBBB0002 block (live index 1) must stay untouched.
    expect(view.state.doc.child(1).textContent).toBe("Payment.");
    // The AAAA0001 block (live index 2) is the one that gets edited.
    expect(view.state.doc.child(2).textContent).toBe("Charge.");
  });

  test("paraId-anchored op still skips when the target block changed after snapshot", () => {
    const originalState = makeState([{ text: "Payment.", paraId: "AAAA0001" }]);
    const snapshot = createFolioAIEditSnapshot(originalState.doc);
    const view = makeView(
      makeState([{ text: "Payment changed.", paraId: "AAAA0001" }]),
    );

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "AAAA0001",
          find: "Payment",
          replace: "Charge",
        },
      ],
      mode: "direct",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "op-1", reason: "changedBlock" }],
    });
    expect(view.state.doc.child(0).textContent).toBe("Payment changed.");
  });

  test("serialized precondition detects a stale target with a fresh apply snapshot", () => {
    const originalState = makeState([{ text: "Payment.", paraId: "AAAA0001" }]);
    const originalSnapshot = createFolioAIEditSnapshot(originalState.doc);
    const view = makeView(
      makeState([{ text: "Payment changed.", paraId: "AAAA0001" }]),
    );
    const currentSnapshot = createFolioAIEditSnapshot(view.state.doc);
    const blockContentHash = originalSnapshot.anchors["AAAA0001"]?.contentHash;
    if (blockContentHash === undefined) {
      throw new Error("expected the original block anchor");
    }

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: currentSnapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "AAAA0001",
          find: "Payment changed",
          replace: "Charge",
          precondition: { blockContentHash },
        },
      ],
      mode: "direct",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "op-1", reason: "preconditionFailed" }],
    });
    expect(view.state.doc.child(0).textContent).toBe("Payment changed.");
  });

  test("paraId-anchored op skips when the live paraId is gone", () => {
    const originalState = makeState([{ text: "Payment.", paraId: "AAAA0001" }]);
    const snapshot = createFolioAIEditSnapshot(originalState.doc);
    const view = makeView(
      makeState([{ text: "Payment.", paraId: "BBBB0002" }]),
    );

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "AAAA0001",
          find: "Payment",
          replace: "Charge",
        },
      ],
      mode: "direct",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "op-1", reason: "missingBlock" }],
    });
    expect(view.state.doc.child(0).textContent).toBe("Payment.");
  });

  test("applies multiple insertAfterBlock ops at the same position in document order", () => {
    // Same-position ops must apply in a deterministic, logical
    // order. Sorting by `from` alone is non-deterministic for
    // ties, and `tr.insert` shifts positions so a later op at the
    // same numeric `from` lands relative to the mutated doc, not
    // the original anchor.
    const view = makeView(makeState(["Anchor block."]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "First inserted.",
        },
        {
          id: "op-2",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "Second inserted.",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.childCount).toBe(3);
    expect(view.state.doc.child(0).textContent).toBe("Anchor block.");
    // Blocks put at one place stand in the order listed.
    expect(view.state.doc.child(1).textContent).toBe("First inserted.");
    expect(view.state.doc.child(2).textContent).toBe("Second inserted.");
  });

  test("a same-position insertion run is one transaction with one replacement per operation", () => {
    const replacementsPerOperation = [64, 128, 256].map((operationCount) => {
      const state = makeState(["Anchor block."]);
      let replacementSteps = 0;
      let transactions = 0;
      const view = {
        state,
        dispatch(transaction: Transaction) {
          transactions += 1;
          replacementSteps = transaction.steps.filter(
            (step) => step instanceof ReplaceStep,
          ).length;
          view.state = view.state.apply(transaction);
        },
      };
      const snapshot = createFolioAIEditSnapshot(view.state.doc);
      const operations = Array.from({ length: operationCount }, (_, index) => ({
        id: `op-${String(index)}`,
        type: "insertAfterBlock" as const,
        blockId: "seq-0001",
        text: `Inserted ${String(index)}.`,
      }));

      const result = applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view,
        snapshot,
        operations,
        mode: "direct",
      });

      expect(result.skipped).toEqual([]);
      expect(result.applied).toHaveLength(operationCount);
      expect(view.state.doc.childCount).toBe(operationCount + 1);
      expect(view.state.doc.child(1).textContent).toBe("Inserted 0.");
      expect(view.state.doc.child(operationCount).textContent).toBe(
        `Inserted ${String(operationCount - 1)}.`,
      );
      expect(transactions).toBe(1);
      return replacementSteps / operationCount;
    });

    expect(replacementsPerOperation).toEqual([1, 1, 1]);
  });

  test("keeps a structural operation between paragraph insertions at one boundary", () => {
    const view = makeView(
      makeState([
        { text: "First anchor.", paraId: "anchor-1" },
        { text: "Second anchor.", paraId: "anchor-2" },
      ]),
    );
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "paragraph-after",
          type: "insertAfterBlock",
          blockId: "anchor-1",
          text: "Before the table.",
        },
        {
          id: "table",
          type: "insertSignatureTable",
          blockId: "anchor-1",
          parties: [{ name: "Signer", signatories: [] }],
        },
        {
          id: "paragraph-before",
          type: "insertBeforeBlock",
          blockId: "anchor-2",
          text: "After the table.",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(
      Array.from({ length: view.state.doc.childCount }, (_, index) => {
        const child = view.state.doc.child(index);
        return child.type.name === "table" ? "table" : child.textContent;
      }),
    ).toEqual([
      "First anchor.",
      "Before the table.",
      "table",
      "After the table.",
      "Second anchor.",
    ]);
  });

  test("preserves formatting and revision ownership across an insertion run", () => {
    const applyInsertions = () => {
      const view = makeView(
        makeState([{ text: "Anchor block.", styleId: "Anchor" }]),
      );
      const snapshot = createFolioAIEditSnapshot(view.state.doc);
      const result = applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view,
        snapshot,
        revisionStamp: { date: "2026-01-02T03:04:05.000Z", idSeed: 100 },
        operations: [
          {
            id: "first",
            type: "insertAfterBlock",
            blockId: "seq-0001",
            text: "First.",
            styleId: "Heading1",
          },
          {
            id: "second",
            type: "insertAfterBlock",
            blockId: "seq-0001",
            text: "Second line.\nSecond body.",
            inheritFormatting: false,
          },
        ],
        mode: "tracked-changes",
        author: "Reviewer",
      });
      expect(result.skipped).toEqual([]);
      expect(result.applied.map(({ id }) => id)).toEqual(["first", "second"]);
      expect(result.applied.map(({ revisionIds }) => revisionIds)).toEqual([
        [100, 101, 102],
        [103, 104, 105, 106, 107, 108],
      ]);
      expect(result.nextRevisionId).toBe(109);
      expect(view.state.doc.childCount).toBe(4);
      expect(view.state.doc.child(1).attrs["styleId"]).toBe("Heading1");
      expect(view.state.doc.child(2).attrs["styleId"]).toBe(null);
      expect(view.state.doc.child(3).attrs["styleId"]).toBe(null);
      return view;
    };

    const accepting = applyInsertions();
    acceptAllChanges()(accepting.state, accepting.dispatch);
    expect(
      Array.from(
        { length: accepting.state.doc.childCount },
        (_, index) => accepting.state.doc.child(index).textContent,
      ),
    ).toEqual(["Anchor block.", "First.", "Second line.", "Second body."]);

    const rejecting = applyInsertions();
    rejectAllChanges()(rejecting.state, rejecting.dispatch);
    expect(rejecting.state.doc.childCount).toBe(1);
    expect(rejecting.state.doc.child(0).textContent).toBe("Anchor block.");
  });

  test("refuses a comment on a blank insertion without allocating an orphan", () => {
    const view = makeView(makeState(["Anchor block."]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);
    let nextCommentId = 40;

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "text",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "Commented text.",
          suggestionId: "suggestion-text",
          comment: { text: "Text comment." },
        },
        {
          id: "blank",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "",
          suggestionId: "suggestion-blank",
          comment: { text: "Blank comment." },
        },
      ],
      mode: "suggested",
      createCommentId: () => nextCommentId++,
      revisionStamp: { date: "2026-01-02T03:04:05.000Z", idSeed: 200 },
    });

    expect(result.skipped).toEqual([
      { id: "blank", reason: "unsupportedBlock" },
    ]);
    expect(result.applied).toEqual([
      {
        id: "text",
        commentId: 40,
        revisionId: 200,
        revisionIds: [200],
        suggestionId: "suggestion-text",
      },
    ]);
    expect(result.nextRevisionId).toBe(201);
    expect(nextCommentId).toBe(41);
    expect(view.state.doc.childCount).toBe(2);
    expect(view.state.doc.child(1).textContent).toBe("Commented text.");
    expect(
      view.state.doc.child(1).firstChild?.marks.map(({ type }) => type.name),
    ).toEqual(["insertion", "comment"]);
  });

  test("commented edits without a surviving inline anchor refuse transactionally", () => {
    const cases = [
      {
        name: "blank insertion",
        operation: (blockId: string): FolioAIEditOperation => ({
          id: "blank-insert",
          type: "insertAfterBlock",
          blockId,
          text: "",
          comment: { text: "Blank insertion comment." },
        }),
      },
      {
        name: "empty direct replacement",
        operation: (blockId: string): FolioAIEditOperation => ({
          id: "empty-replace",
          type: "replaceInBlock",
          blockId,
          find: "Anchor",
          replace: "",
          comment: { text: "Deleted text comment." },
        }),
      },
      {
        name: "empty direct block replacement",
        operation: (blockId: string): FolioAIEditOperation => ({
          id: "empty-block-replace",
          type: "replaceBlock",
          blockId,
          text: "",
          comment: { text: "Deleted block text comment." },
        }),
      },
      {
        name: "direct block deletion",
        operation: (blockId: string): FolioAIEditOperation => ({
          id: "delete",
          type: "deleteBlock",
          blockId,
          comment: { text: "Deleted block comment." },
        }),
      },
      {
        name: "signature table without a table-comment anchor contract",
        operation: (blockId: string): FolioAIEditOperation => ({
          id: "signature",
          type: "insertSignatureTable",
          blockId,
          parties: [
            { name: "Buyer", signatories: [] },
            { name: "Seller", signatories: [] },
          ],
          comment: { text: "Signature table comment." },
        }),
      },
    ];

    for (const { name, operation } of cases) {
      const view = makeView(makeState(["Anchor"]));
      const before = view.state.doc;
      const snapshot = createFolioAIEditSnapshot(before);
      const block = snapshot.blocks.at(0);
      if (!block) {
        throw new Error(`expected a block for ${name}`);
      }
      let allocations = 0;
      const result = applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view,
        snapshot,
        operations: [operation(block.id)],
        mode: "direct",
        revisionStamp: { date: "2026-01-02T03:04:05.000Z", idSeed: 900 },
        createCommentId: () => {
          allocations += 1;
          return 42;
        },
      });

      expect(result.applied, name).toEqual([]);
      expect(result.skipped, name).toEqual([
        { id: operation(block.id).id, reason: "unsupportedBlock" },
      ]);
      expect(result.nextRevisionId, name).toBe(900);
      expect(allocations, name).toBe(0);
      expect(view.state.doc.eq(before), name).toBe(true);
    }
  });

  test("splits multi-line insertAfterBlock text into consecutive paragraphs and reports a normalization", () => {
    // A model routinely sends a whole clause — heading plus body — as one
    // `text` with embedded newlines. Word has no paragraph-with-a-line-break
    // primitive, so this must become several paragraphs, not literal
    // newline characters inside one.
    const view = makeView(makeState(["5. Confidentiality body."]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "6. Force Majeure\nNeither party shall be liable for delays beyond its control.",
          styleId: "Heading2",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.childCount).toBe(3);
    // Only the first resulting paragraph is the one the model styled.
    expect(view.state.doc.child(1).textContent).toBe("6. Force Majeure");
    expect(view.state.doc.child(1).attrs["styleId"]).toBe("Heading2");
    // The body line lands as its own, separately-styled paragraph.
    expect(view.state.doc.child(2).textContent).toBe(
      "Neither party shall be liable for delays beyond its control.",
    );
    expect(view.state.doc.child(2).attrs["styleId"]).toBeNull();
    expect(result.normalizations).toEqual([
      { id: "op-1", code: "splitMultilineText", paragraphCount: 2 },
    ]);
  });

  test("formats every split paragraph alike when formattingScope is allParagraphs", () => {
    const view = makeView(makeState(["Anchor block."]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "First item\nSecond item",
          formattingScope: "allParagraphs",
          styleId: "ListParagraph",
          pageBreakBefore: true,
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.childCount).toBe(3);
    for (const index of [1, 2]) {
      expect(view.state.doc.child(index).attrs["styleId"]).toBe(
        "ListParagraph",
      );
    }
    // Page control stays a property of the first inserted paragraph.
    expect(view.state.doc.child(1).attrs["pageBreakBefore"]).toBe(true);
    expect(view.state.doc.child(2).attrs["pageBreakBefore"]).toBeFalsy();
  });

  test("leaves a single-line insertAfterBlock unchanged and reports no normalization", () => {
    const view = makeView(makeState(["Anchor block."]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "Single paragraph, no line breaks.",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.childCount).toBe(2);
    expect(view.state.doc.child(1).textContent).toBe(
      "Single paragraph, no line breaks.",
    );
    expect(result.normalizations).toBeUndefined();
  });

  test("splits insertAfterBlock text on CRLF line endings", () => {
    const view = makeView(makeState(["Anchor block."]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "First line.\r\nSecond line.",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.childCount).toBe(3);
    expect(view.state.doc.child(1).textContent).toBe("First line.");
    expect(view.state.doc.child(2).textContent).toBe("Second line.");
    expect(result.normalizations).toEqual([
      { id: "op-1", code: "splitMultilineText", paragraphCount: 2 },
    ]);
  });

  test("collapses blank and trailing lines when splitting multi-line insert text", () => {
    const view = makeView(makeState(["Anchor block."]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "6. Force Majeure\n\nNeither party shall be liable.\n\n\n",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    // Blank lines are dropped rather than becoming empty paragraphs, and the
    // trailing newlines do not add a trailing empty block.
    expect(view.state.doc.childCount).toBe(3);
    expect(view.state.doc.child(1).textContent).toBe("6. Force Majeure");
    expect(view.state.doc.child(2).textContent).toBe(
      "Neither party shall be liable.",
    );
    expect(result.normalizations).toEqual([
      { id: "op-1", code: "splitMultilineText", paragraphCount: 2 },
    ]);
  });

  test("gives every paragraph from a split insert its own tracked-change revision id", () => {
    const view = makeView(makeState(["Anchor block."]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "Heading\nBody line.",
        },
      ],
      mode: "tracked-changes",
    });

    expect(result.skipped).toEqual([]);
    // Four: one run revision per inserted paragraph, plus the two paragraph
    // MARKS the pair introduces. Appended after the document's last block, the
    // new breaks are the first inserted paragraph's and the ANCHOR's; the last
    // inserted paragraph ends at the mark that used to end the document and
    // carries none. Rejecting closes both new breaks, so both are revisions.
    expect(result.applied[0]?.revisionIds).toHaveLength(4);
    expect(new Set(result.applied[0]?.revisionIds).size).toBe(4);
  });

  test("does not leak a list-item anchor's listMarker onto later paragraphs of a split insert", () => {
    // baseAttrs (inherited from the anchor) must only land on the first
    // paragraph. A body-text continuation line is not a list item just
    // because the anchor it followed was.
    const view = makeView(
      makeState([{ text: "Payment one.", listMarker: "7.5.1" }]),
    );
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "Payment two.\nSubject to the schedule in Annex A.",
          inheritFormatting: true,
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.childCount).toBe(3);
    expect(view.state.doc.child(1).textContent).toBe("Payment two.");
    expect(view.state.doc.child(1).attrs["listMarker"]).toBe("7.5.1");
    expect(view.state.doc.child(2).textContent).toBe(
      "Subject to the schedule in Annex A.",
    );
    expect(view.state.doc.child(2).attrs["listMarker"]).toBeNull();
  });

  test("does not leak a heading anchor's styleId onto later paragraphs of a split insert", () => {
    // Same contract from the other direction: when the ANCHOR (not the
    // operation's own styleId override) carries a styleId, only the first
    // synthesized paragraph may inherit it.
    const view = makeView(
      makeState([{ text: "1. Definitions", styleId: "Heading2" }]),
    );
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "In this agreement, the following terms apply.\nMore body text.",
          inheritFormatting: true,
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.childCount).toBe(3);
    expect(view.state.doc.child(1).textContent).toBe(
      "In this agreement, the following terms apply.",
    );
    expect(view.state.doc.child(1).attrs["styleId"]).toBe("Heading2");
    expect(view.state.doc.child(2).textContent).toBe("More body text.");
    expect(view.state.doc.child(2).attrs["styleId"]).toBeNull();
  });

  test("inheritFormatting does not copy identity attrs (paraId / textId)", () => {
    // The new block synthesized for an insertAfterBlock with
    // inheritFormatting must keep formatting attrs (listMarker,
    // styleId) from the source but NEVER reuse identity attrs —
    // duplicate paraId/textId values break tracked-change author
    // attribution and any consumer that keys off them.
    const view = makeView(
      makeState([
        {
          text: "Source paragraph.",
          listMarker: "1.",
          paraId: "para-source",
          textId: "text-source",
        },
      ]),
    );
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          // Source paragraph carries `paraId: "para-source"`, so the
          // snapshot keys it as `para-source` (paraId-anchored).
          blockId: "para-source",
          text: "Inherited follow-up.",
          inheritFormatting: true,
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    const inserted = view.state.doc.child(1);
    expect(inserted.attrs["listMarker"]).toBe("1.");
    expect(inserted.attrs["paraId"]).toBeNull();
    expect(inserted.attrs["textId"]).toBeNull();
  });

  test("replaceBlock with preserveFormatting=false strips block-level attrs", () => {
    // `preserveFormatting=false` lets the model request "drop the
    // list marker, this is just plain text now". The flag is
    // exposed in the operation schema; honour it.
    const view = makeView(
      makeState([{ listMarker: "1.", text: "List item content." }]),
    );
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceBlock",
          blockId: "seq-0001",
          text: "Now just plain text.",
          preserveFormatting: false,
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.firstChild?.textContent).toBe("Now just plain text.");
    expect(view.state.doc.firstChild?.attrs["listMarker"]).toBeNull();
  });

  test("replaceBlock applies requested styleId in tracked-changes mode", () => {
    const view = makeView(
      makeState([{ styleId: "BodyText", text: "Intro paragraph." }]),
    );
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceBlock",
          blockId: "seq-0001",
          text: "Clause heading.",
          styleId: "ClauseHeading1",
        },
      ],
      revisionStamp: { idSeed: 1, date: "2026-09-08T00:00:00.000Z" },
    });

    expect(result.skipped).toEqual([]);
    expect(result.applied[0]?.revisionIds).toEqual([1, 2, 3]);
    expect(result.nextRevisionId).toBe(4);
    expect(view.state.doc.firstChild?.attrs["styleId"]).toBe("ClauseHeading1");
  });

  test.each([
    { label: "omits styleId", styleId: undefined },
    { label: "keeps the existing styleId", styleId: "BodyText" },
  ] as const)(
    "replaceBlock $label without allocating a paragraph revision",
    ({ styleId }) => {
      const view = makeView(
        makeState([{ styleId: "BodyText", text: "Intro paragraph." }]),
      );
      const snapshot = createFolioAIEditSnapshot(view.state.doc);

      const result = applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view,
        snapshot,
        operations: [
          {
            id: "op-1",
            type: "replaceBlock",
            blockId: "seq-0001",
            text: "Rewritten introduction.",
            ...(styleId === undefined ? {} : { styleId }),
          },
        ],
        revisionStamp: { idSeed: 1, date: "2026-09-08T00:00:00.000Z" },
      });

      expect(result.skipped).toEqual([]);
      expect(result.applied[0]?.revisionIds).toEqual([1, 2]);
      expect(result.nextRevisionId).toBe(3);
    },
  );

  test.each(["direct", "tracked-changes"] as const)(
    "replaceBlock clears styleId in %s mode",
    (mode) => {
      const view = makeView(
        makeState([{ styleId: "BodyText", text: "Intro paragraph." }]),
      );
      const snapshot = createFolioAIEditSnapshot(view.state.doc);

      const result = applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view,
        snapshot,
        operations: [
          {
            id: "op-1",
            type: "replaceBlock",
            blockId: "seq-0001",
            text: "Unstyled replacement.",
            styleId: null,
          },
        ],
        mode,
      });

      expect(result.skipped).toEqual([]);
      expect(view.state.doc.firstChild?.attrs["styleId"]).toBeNull();
    },
  );

  test("replaceBlock marks only diverging tokens, leaves shared runs untouched", () => {
    // The engine should produce a minimal diff: when most words are
    // unchanged, only the changed runs get insertion/deletion marks.
    // A coarse "mark whole block deletion + insert whole block"
    // would tag every shared word and is what we're guarding against.
    const view = makeView(
      makeState(["The buyer shall pay the seller within thirty days."]),
    );
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceBlock",
          blockId: "seq-0001",
          text: "The buyer must pay the seller within sixty days.",
        },
      ],
    });

    expect(result.skipped).toEqual([]);
    const marksByText: Record<string, string[]> = {};
    view.state.doc.descendants((node) => {
      if (!node.isText) {
        return;
      }
      marksByText[node.text ?? ""] = node.marks.map((mark) => mark.type.name);
    });
    // Shared tokens carry no tracked-change marks.
    for (const shared of ["The buyer", " pay the seller within", " days."]) {
      expect(marksByText[shared] ?? []).not.toContain("insertion");
      expect(marksByText[shared] ?? []).not.toContain("deletion");
    }
    // Diverging tokens carry their leading whitespace and exactly the right marks.
    expect(marksByText[" shall"]).toContain("deletion");
    expect(marksByText[" must"]).toContain("insertion");
    expect(marksByText[" thirty"]).toContain("deletion");
    expect(marksByText[" sixty"]).toContain("insertion");
  });

  test.each(["replaceBlock", "replaceInBlock", "mixed"] as const)(
    "%s replacements share one bounded inline-diff allowance and remain reversible",
    (operationKind) => {
      const alternating = (first: string, second: string): string =>
        Array.from({ length: 2000 }, (_unused, index) =>
          index % 2 === 0 ? first : second,
        ).join(" ");
      const before = alternating("a", "b");
      const after = alternating("b", "a");

      const applyBatch = () => {
        const view = makeView(makeState([before, before, before]));
        const snapshot = createFolioAIEditSnapshot(view.state.doc);
        const operations = snapshot.blocks.map(({ id }, index) => {
          const replaceWholeBlock =
            operationKind === "replaceBlock" ||
            (operationKind === "mixed" && index % 2 === 0);
          return replaceWholeBlock
            ? {
                id: `replace-${String(index)}`,
                type: "replaceBlock" as const,
                blockId: id,
                text: after,
              }
            : {
                id: `replace-${String(index)}`,
                type: "replaceInBlock" as const,
                blockId: id,
                find: before,
                replace: after,
              };
        });
        const result = applyFolioAIEditOperations({
          undefinedReferences: "refuse",
          view,
          snapshot,
          operations,
          revisionStamp: { date: "2026-09-08T12:00:00.000Z", idSeed: 100 },
        });
        expect(result.skipped).toEqual([]);
        return view;
      };

      const first = applyBatch();
      const hasUnmarkedText = (blockIndex: number): boolean => {
        let found = false;
        first.state.doc.child(blockIndex).descendants((node) => {
          if (node.isText && node.marks.length === 0) {
            found = true;
          }
        });
        return found;
      };

      // Operations run in the order listed. The first replacement spends the
      // 4M-cell allowance; later replacements deterministically use one coarse
      // deletion/insertion pair.
      expect(hasUnmarkedText(0)).toBe(true);
      expect(hasUnmarkedText(1)).toBe(false);
      expect(hasUnmarkedText(2)).toBe(false);
      expect(applyBatch().state.doc.toJSON()).toEqual(first.state.doc.toJSON());

      const accepting = makeView(first.state);
      acceptAllChanges()(accepting.state, accepting.dispatch);
      expect(accepting.state.doc.toJSON()).toEqual(
        makeState([after, after, after]).doc.toJSON(),
      );

      const rejecting = makeView(first.state);
      rejectAllChanges()(rejecting.state, rejecting.dispatch);
      expect(rejecting.state.doc.toJSON()).toEqual(
        makeState([before, before, before]).doc.toJSON(),
      );
    },
  );

  test("atomic preflight cannot spend the committed batch's inline-diff allowance", () => {
    const alternating = (first: string, second: string): string =>
      Array.from({ length: 2000 }, (_unused, index) =>
        index % 2 === 0 ? first : second,
      ).join(" ");
    const before = alternating("a", "b");
    const after = alternating("b", "a");
    const applyBatch = ({
      batchMode,
      wordDiff,
    }: {
      batchMode: "atomic" | "best-effort";
      wordDiff: FolioWordDiffOptions;
    }) => {
      const view = makeView(makeState([before, before, before]));
      const snapshot = createFolioAIEditSnapshot(view.state.doc);
      const result = applyFolioDocumentOperations({
        undefinedReferences: "refuse",
        view,
        snapshot,
        batch: {
          version: 1,
          mode: "tracked-changes",
          ...(batchMode === "atomic" && { atomic: true }),
          operations: snapshot.blocks.map(({ id }, index) => ({
            id: `replace-${String(index)}`,
            type: "replaceBlock" as const,
            blockId: id,
            text: after,
          })),
        },
        wordDiff,
        revisionStamp: { date: "2026-09-08T12:00:00.000Z", idSeed: 100 },
      });
      expect(result.status).toBe("committed");
      expect(result.skipped).toEqual([]);
      return view.state.doc;
    };

    const bestEffort = applyBatch({
      batchMode: "best-effort",
      wordDiff: createScopedWordDiffOptions({}),
    });
    const atomic = applyBatch({
      batchMode: "atomic",
      wordDiff: createScopedWordDiffOptions({}),
    });
    expect(atomic.toJSON()).toEqual(bestEffort.toJSON());

    let granularityReads = 0;
    applyBatch({
      batchMode: "atomic",
      wordDiff: {
        get granularity() {
          granularityReads++;
          return "word" as const;
        },
      },
    });
    expect(granularityReads).toBe(1);
  });

  test("bounded preview honors character granularity with a fresh diff session", () => {
    const view = makeView(makeState(["Heading"]));
    const original = view.state.doc;
    const snapshot = createFolioAIEditSnapshot(original);
    const wordDiff = createScopedWordDiffOptions({
      granularity: "character" as const,
    });
    const commitDiff = spyOn(wordDiffSessionFromOptions(wordDiff), "diff");
    const preview = previewFolioAIEditOperationsWithResult(
      {
        view,
        snapshot,
        operations: [
          {
            id: "replace",
            type: "replaceInBlock",
            blockId: snapshot.blocks.at(0)?.id ?? "",
            find: "Heading",
            replace: "Hearing",
          },
        ],
        mode: "tracked-changes",
        wordDiff,
        numberingIdsElsewhere: NO_NUMBERING_IDS_IN_USE,
        undefinedReferences: "refuse",
      },
      "bounded",
    );

    expect(preview.outcome.applied).toHaveLength(1);
    expect(
      getTrackedChangesFromDoc(preview.doc)
        .map(({ text }) => text)
        .toSorted(),
    ).toEqual(["d", "r"]);
    expect(commitDiff).not.toHaveBeenCalled();
    expect(view.state.doc).toBe(original);
  });

  test("coarse atomic preflight keeps emphasis-stripped replacements as no-ops", () => {
    const view = makeView(makeState(["Date"]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);
    const before = view.state.doc.toJSON();

    const result = applyFolioDocumentOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      batch: {
        version: 1,
        atomic: true,
        mode: "tracked-changes",
        operations: [
          {
            id: "markers-only",
            type: "replaceBlock",
            blockId: snapshot.blocks[0]?.id ?? "missing",
            text: "**Date**",
          },
        ],
      },
    });

    expect(result.status).toBe("rejected");
    expect(result.skipped).toEqual([
      { id: "markers-only", reason: "noopOperation" },
    ]);
    expect(view.state.doc.toJSON()).toEqual(before);
  });

  test("snapshot and apply ignore existing tracked-change marks", () => {
    // The AI should see the post-tracked-changes view: existing
    // deletion-marked text is hidden, existing insertion-marked
    // text is included as plain text. Otherwise the model sees
    // "shallmust" smashed together and writes find/replace
    // operations against that confused string.
    //
    // Build a doc whose textContent is "The buyer shallmust pay."
    // (`shall` is a pending deletion, `must` is a pending insertion).
    const insertionMark = requireMarkType(schema, "insertion").create({
      revisionId: 1,
      author: "AI",
      date: "2026-01-01T00:00:00.000Z",
    });
    const deletionMark = requireMarkType(schema, "deletion").create({
      revisionId: 1,
      author: "AI",
      date: "2026-01-01T00:00:00.000Z",
    });
    const trackedDoc = schema.node("doc", null, [
      schema.node("paragraph", {}, [
        schema.text("The buyer "),
        schema.text("shall", [deletionMark]),
        schema.text("must", [insertionMark]),
        schema.text(" pay."),
      ]),
    ]);
    const view = makeView(EditorState.create({ schema, doc: trackedDoc }));

    const snapshot = createFolioAIEditSnapshot(view.state.doc);
    expect(snapshot.blocks[0]?.text).toBe("The buyer must pay.");

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "seq-0001",
          find: "must",
          replace: "should",
        },
      ],
    });

    expect(result.skipped).toEqual([]);
    // The pending "shall" stays untouched, the pending "must" is
    // now marked deletion in addition to its existing insertion,
    // and "should" sits as the new insertion next to it.
    const marksByText: Record<string, string[]> = {};
    view.state.doc.descendants((node) => {
      if (!node.isText) {
        return;
      }
      marksByText[node.text ?? ""] = node.marks.map((mark) => mark.type.name);
    });
    expect(marksByText["shall"]).toContain("deletion");
    expect(marksByText["must"]).toContain("insertion");
    expect(marksByText["must"]).toContain("deletion");
    expect(marksByText["should"]).toContain("insertion");
  });

  test("AI edit at the start of clean text when block opens with a deletion run", () => {
    // Block live text: "old shall pay." with "old " marked
    // deletion. Clean view: "shall pay." — AI replaces at offset 0.
    // The find lookup must skip the leading deletion run, and the
    // resulting marks must land on the live "shall" position, not
    // the literal first character of the block.
    const { state } = makeTrackedDoc([["del", "old "], "shall pay."]);
    const view = makeView(state);
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    expect(snapshot.blocks[0]?.text).toBe("shall pay.");

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "seq-0001",
          find: "shall",
          replace: "must",
        },
      ],
    });

    expect(result.skipped).toEqual([]);
    const marks = collectMarksByText(view.state);
    expect(marks["old "]).toContain("deletion");
    expect(marks["shall"]).toContain("deletion");
    expect(marks["must"]).toContain("insertion");
  });

  test("AI edit at the end of clean text when block ends with an insertion run", () => {
    // Block: "Pay " + ins "promptly." → clean view: "Pay promptly."
    // AI replaces "promptly" at the end. Marks must land on the
    // existing insertion run, stacking new del+ins on top.
    const { state } = makeTrackedDoc(["Pay ", ["ins", "promptly."]]);
    const view = makeView(state);
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    expect(snapshot.blocks[0]?.text).toBe("Pay promptly.");

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "seq-0001",
          find: "promptly",
          replace: "immediately",
        },
      ],
    });

    expect(result.skipped).toEqual([]);
    const marks = collectMarksByText(view.state);
    // "promptly" was already an insertion, now also gets a deletion
    // mark from the new revision; the leading "Pay " stays clean.
    expect(marks["Pay "] ?? []).not.toContain("insertion");
    expect(marks["Pay "] ?? []).not.toContain("deletion");
    expect(marks["promptly"]).toContain("insertion");
    expect(marks["promptly"]).toContain("deletion");
    expect(marks["immediately"]).toContain("insertion");
  });

  test("AI edit spanning across an existing deletion run still resolves", () => {
    // Live runs: "The buyer " + del "shall " + ins "must " + "pay."
    // Clean view: "The buyer must pay." — AI replaces "buyer must"
    // with "seller should". The find spans across the (skipped)
    // "shall" deletion in the live doc; mark boundaries must use
    // the right PM positions and leave "shall" untouched.
    const { state } = makeTrackedDoc([
      "The buyer ",
      ["del", "shall "],
      ["ins", "must "],
      "pay.",
    ]);
    const view = makeView(state);
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    expect(snapshot.blocks[0]?.text).toBe("The buyer must pay.");

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "seq-0001",
          find: "buyer must",
          replace: "seller should",
        },
      ],
    });

    expect(result.skipped).toEqual([]);
    // Find the node carrying the literal "shall " text (PM may
    // split or re-bucket text nodes after the new addMark calls,
    // so a direct lookup by full text isn't reliable).
    let shallNodeMarks: string[] | null = null;
    view.state.doc.descendants((node) => {
      if (
        node.isText &&
        node.text !== undefined &&
        node.text.includes("shall")
      ) {
        shallNodeMarks = node.marks.map((m) => m.type.name);
      }
    });
    expect(shallNodeMarks).not.toBeNull();
    // Pre-existing "shall" deletion is left intact (one deletion
    // mark, no insertion mark added on top by the new revision).
    const shallMarks: string[] = shallNodeMarks;
    expect(shallMarks.includes("deletion")).toBe(true);
    expect(shallMarks.includes("insertion")).toBe(false);
  });

  test("a single replace operation uses distinct revisionIds for ins vs del", () => {
    // fromProseDoc's DOCX writer treats any revisionId that appears
    // on BOTH an insertion mark AND a deletion mark in the doc as a
    // Word "move" (w:moveTo / w:moveFrom). For a plain replace
    // operation that's a misclassification — Word would render it
    // as a "moved from / moved to" pair instead of a strike-through
    // + new text. The engine must therefore allocate one revisionId
    // for the deletion side and a different one for the insertion
    // side of a single replace, so they serialise correctly.
    const view = makeView(makeState(["The buyer shall pay."]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "seq-0001",
          find: "shall",
          replace: "must",
        },
      ],
    });

    const insertionIds = new Set<number>();
    const deletionIds = new Set<number>();
    view.state.doc.descendants((node) => {
      if (!node.isText) {
        return;
      }
      for (const mark of node.marks) {
        const id = Number(mark.attrs["revisionId"]);
        if (!Number.isFinite(id)) {
          continue;
        }
        if (mark.type.name === "insertion") {
          insertionIds.add(id);
        } else if (mark.type.name === "deletion") {
          deletionIds.add(id);
        }
      }
    });
    const overlap = [...insertionIds].filter((id) => deletionIds.has(id));
    expect(overlap).toEqual([]);
  });

  test("replaceInBlock on a tracked-changes block actually mutates the doc", () => {
    // Regression: when the block carries pending deletion runs,
    // the engine used to slice blockNode.textContent (which
    // includes the deleted chars) using PM positions from the
    // post-tracked-changes view (which doesn't). The mismatch
    // produced a diff with no PM steps, yet `applied[]` still
    // listed the op — a silent accept-failure where the panel
    // said "accepted" but the document didn't change. Lock in
    // that the op is either applied AND the doc mutated, or
    // skipped — never phantom-applied.
    const { state } = makeTrackedDoc([
      "The buyer ",
      ["del", "shall "],
      ["ins", "must "],
      "pay.",
    ]);
    const view = makeView(state);
    const docBefore = view.state.doc.toString();
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "seq-0001",
          find: "must",
          replace: "should",
        },
      ],
    });

    expect(result.applied).toHaveLength(1);
    expect(result.skipped).toEqual([]);
    expect(view.state.doc.toString()).not.toBe(docBefore);
  });

  test("filters no-op operations (find equals replace, replaceBlock equals current)", () => {
    // The model occasionally emits replaceInBlock with find ===
    // replace (verified in dev-tools trace). Skip with reason
    // "noopOperation" so the panel never shows X→X cards.
    const view = makeView(makeState(["Prodávající 3."]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: "seq-0001",
          find: "Prodávající 3",
          replace: "Prodávající 3",
        },
        {
          id: "op-2",
          type: "replaceBlock",
          blockId: "seq-0001",
          text: "Prodávající 3.",
        },
      ],
    });

    expect(result.applied).toEqual([]);
    expect(result.skipped).toEqual([
      { id: "op-1", reason: "noopOperation" },
      { id: "op-2", reason: "noopOperation" },
    ]);
  });

  test("two queued ops from one batch survive an in-between accept that mutates structure", () => {
    // Real-world flow: AI generates a single batch with three ops.
    // The user accepts them sequentially. The first accept inserts
    // a paragraph (insertAfterBlock), shifting all subsequent
    // block PM positions; the panel must still be able to resolve
    // ops 2 and 3 against the ORIGINAL snapshot via contentHash
    // lookup. A fresh-snapshot-per-accept approach would break op
    // 3 because block ids would have re-numbered.
    const view = makeView(
      makeState([
        "Section 1 intro.",
        "Section 2 body.",
        "Section 3 conclusion.",
      ]),
    );
    const originalSnapshot = createFolioAIEditSnapshot(view.state.doc);

    // First op: insert a new paragraph after Section 1. This
    // structurally shifts Section 2 and Section 3 down.
    const r1 = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: originalSnapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "Inserted aside.",
        },
      ],
      mode: "direct",
    });
    expect(r1.skipped).toEqual([]);
    expect(view.state.doc.childCount).toBe(4);

    // Second op references "seq-0002" in the ORIGINAL snapshot
    // (which was Section 2). After the insertion above, a fresh
    // snapshot would call Section 2 "seq-0003" — but we use the
    // original. The contentHash lookup must find Section 2 at its
    // shifted position.
    const r2 = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: originalSnapshot,
      operations: [
        {
          id: "op-2",
          type: "replaceInBlock",
          blockId: "seq-0002",
          find: "Section 2",
          replace: "Section II",
        },
      ],
      mode: "direct",
    });
    expect(r2.skipped).toEqual([]);
    expect(r2.applied).toHaveLength(1);

    // Third op: also against original snapshot, targets Section 3.
    const r3 = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: originalSnapshot,
      operations: [
        {
          id: "op-3",
          type: "replaceInBlock",
          blockId: "seq-0003",
          find: "Section 3",
          replace: "Section III",
        },
      ],
      mode: "direct",
    });
    expect(r3.skipped).toEqual([]);
    expect(r3.applied).toHaveLength(1);

    expect(view.state.doc.child(0).textContent).toBe("Section 1 intro.");
    expect(view.state.doc.child(1).textContent).toBe("Inserted aside.");
    expect(view.state.doc.child(2).textContent).toBe("Section II body.");
    expect(view.state.doc.child(3).textContent).toBe("Section III conclusion.");
  });

  test("queued op resolves against the original snapshot after the doc shifts", () => {
    // Locks in why the panel must hand the apply engine the
    // ORIGINAL snapshot the AI saw, not a freshly recomputed one:
    //
    //   1. Fallback block ids are sequential (seq-0001, seq-0002, ...). After
    //      an insertAfterBlock accept, every block below shifts +1.
    //   2. The resolver looks up blocks by `contentHash` (content
    //      hash), not by id position. So as long as the target
    //      block's CONTENT hasn't changed since snapshot time,
    //      its hash bucket is unchanged and the lookup succeeds —
    //      even if its absolute PM position moved.
    //   3. A fresh snapshot would re-number the target as a
    //      different id (e.g. seq-0003 → seq-0004), and the queued
    //      op's blockId="seq-0003" would either miss or hit the
    //      wrong block.
    const view = makeView(
      makeState(["Alpha block.", "Bravo block.", "Charlie block."]),
    );
    const originalSnapshot = createFolioAIEditSnapshot(view.state.doc);

    // Mutate the doc by inserting a new block above Charlie. This
    // shifts Charlie's PM offset but leaves its text (and thus
    // hash) untouched.
    applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: originalSnapshot,
      operations: [
        {
          id: "ins-1",
          type: "insertAfterBlock",
          blockId: "seq-0001",
          text: "Inserted after Alpha.",
        },
      ],
      mode: "direct",
    });
    expect(view.state.doc.childCount).toBe(4);

    // A fresh snapshot would call Charlie "seq-0004" now; the
    // ORIGINAL snapshot still calls it "seq-0003". Apply an op
    // referencing the original id — must succeed against the
    // mutated doc.
    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: originalSnapshot,
      operations: [
        {
          id: "op-charlie",
          type: "replaceInBlock",
          blockId: "seq-0003",
          find: "Charlie",
          replace: "Delta",
        },
      ],
      mode: "direct",
    });

    expect(result.applied).toHaveLength(1);
    expect(result.skipped).toEqual([]);
    expect(view.state.doc.lastChild?.textContent).toBe("Delta block.");
  });

  test("snapshot keeps a block whose entire content is deletion-marked, with no text", () => {
    // The paragraph is still in the document until the deletion is accepted,
    // so it is still a block: a comparison that cannot address it cannot
    // describe what changed around it. Its deletion-marked runs stay out of
    // the text, which is the post-tracked-changes view every reader gets.
    const { state } = makeTrackedDoc([["del", "Entire block is gone."]]);
    const snapshot = createFolioAIEditSnapshot(state.doc);
    expect(snapshot.blocks).toHaveLength(1);
    expect(snapshot.blocks[0]?.text).toBe("");
  });

  test("word-level diff works for non-Latin scripts split on whitespace", () => {
    // Czech / German / French / Polish all split on whitespace, so
    // the same LCS path applies — only the diverging Czech token
    // should carry tracked-change marks. Locks in that the tokeniser
    // handles diacritics without pre/post-processing.
    const view = makeView(
      makeState(["Kupující musí zaplatit do třiceti dnů."]),
    );
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceBlock",
          blockId: "seq-0001",
          text: "Kupující musí zaplatit do šedesáti dnů.",
        },
      ],
    });

    expect(result.skipped).toEqual([]);
    const marksByText: Record<string, string[]> = {};
    view.state.doc.descendants((node) => {
      if (!node.isText) {
        return;
      }
      marksByText[node.text ?? ""] = node.marks.map((mark) => mark.type.name);
    });
    expect(marksByText[" třiceti"]).toContain("deletion");
    expect(marksByText[" šedesáti"]).toContain("insertion");
    expect(marksByText["Kupující musí zaplatit do"] ?? []).not.toContain(
      "deletion",
    );
  });

  test("insertAfterBlock anchored inside a table cell lands in that cell, after the anchor", () => {
    const cellParagraph = schema.node(
      "paragraph",
      { listMarker: null, paraId: "cell-1", textId: null },
      [schema.text("Cell text.")],
    );
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [cellParagraph]),
      ]),
    ]);
    const docNode = schema.node("doc", null, [
      schema.node(
        "paragraph",
        { listMarker: null, paraId: null, textId: null },
        [schema.text("Before.")],
      ),
      table,
      schema.node(
        "paragraph",
        { listMarker: null, paraId: null, textId: null },
        [schema.text("After.")],
      ),
    ]);
    const state = EditorState.create({ schema, doc: docNode });
    const snapshot = createFolioAIEditSnapshot(state.doc);
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: "cell-1",
          text: "Inserted sibling.",
          inheritFormatting: false,
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(result.applied).toHaveLength(1);

    // Doc top-level shape unchanged: Before. | table | After.
    expect(view.state.doc.childCount).toBe(3);
    expect(view.state.doc.child(0).textContent).toBe("Before.");
    expect(view.state.doc.child(1).type.name).toBe("table");
    expect(view.state.doc.child(2).textContent).toBe("After.");

    // The cell holds the new paragraph right after the anchor.
    const liveCell = view.state.doc.child(1).child(0).child(0);
    expect(liveCell.childCount).toBe(2);
    expect(liveCell.child(0).textContent).toBe("Cell text.");
    expect(liveCell.child(1).textContent).toBe("Inserted sibling.");
  });

  test("insertBeforeBlock anchored inside a table cell lands before the table with tablePlacement besideTable", () => {
    const cellParagraph = schema.node(
      "paragraph",
      { listMarker: null, paraId: "cell-2", textId: null },
      [schema.text("Cell text.")],
    );
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [cellParagraph]),
      ]),
    ]);
    const docNode = schema.node("doc", null, [
      schema.node(
        "paragraph",
        { listMarker: null, paraId: null, textId: null },
        [schema.text("Before.")],
      ),
      table,
    ]);
    const state = EditorState.create({ schema, doc: docNode });
    const snapshot = createFolioAIEditSnapshot(state.doc);
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertBeforeBlock",
          blockId: "cell-2",
          text: "Pre-table sibling.",
          tablePlacement: "besideTable",
          inheritFormatting: false,
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.childCount).toBe(3);
    expect(view.state.doc.child(0).textContent).toBe("Before.");
    expect(view.state.doc.child(1).textContent).toBe("Pre-table sibling.");
    expect(view.state.doc.child(2).type.name).toBe("table");
  });

  test("inserted **bold** markdown becomes a real bold run (direct mode)", () => {
    const state = makeState(["Anchor."]);
    const snapshot = createFolioAIEditSnapshot(state.doc);
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: snapshot.blocks[0]?.id ?? "",
          text: "**Date:** 2026",
          inheritFormatting: false,
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    const inserted = view.state.doc.child(1);
    expect(inserted.textContent).toBe("Date: 2026");
    const runs: { text: string; marks: string[] }[] = [];
    inserted.descendants((node) => {
      if (node.isText) {
        runs.push({
          text: node.text ?? "",
          marks: node.marks.map((m) => m.type.name),
        });
      }
    });
    expect(runs).toEqual([
      { text: "Date:", marks: ["bold", "runFormattingOverride"] },
      { text: " 2026", marks: [] },
    ]);
  });

  test("inserted **bold** markdown carries both insertion and bold marks (tracked changes)", () => {
    const state = makeState(["Anchor."]);
    const snapshot = createFolioAIEditSnapshot(state.doc);
    const view = makeView(state);

    applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertAfterBlock",
          blockId: snapshot.blocks[0]?.id ?? "",
          text: "**Date:** 2026",
          inheritFormatting: false,
        },
      ],
      mode: "tracked-changes",
    });

    const inserted = view.state.doc.child(1);
    expect(inserted.textContent).toBe("Date: 2026");
    const boldRun = collectMarksByText(view.state)["Date:"];
    expect(boldRun).toContain("insertion");
    expect(boldRun).toContain("bold");
  });

  test("replaceBlock **bold** becomes a real bold run and keeps block attrs (direct mode)", () => {
    const state = makeState([{ text: "Old line.", paraId: "AAAA0001" }]);
    const snapshot = createFolioAIEditSnapshot(state.doc);
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceBlock",
          blockId: snapshot.blocks[0]?.id ?? "",
          text: "**Date:** 2026",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    const block = view.state.doc.child(0);
    expect(block.textContent).toBe("Date: 2026");
    expect(block.attrs["paraId"]).toBe("AAAA0001");
    const runs: { text: string; marks: string[] }[] = [];
    block.descendants((node) => {
      if (node.isText) {
        runs.push({
          text: node.text ?? "",
          marks: node.marks.map((m) => m.type.name),
        });
      }
    });
    expect(runs).toEqual([
      { text: "Date:", marks: ["bold"] },
      { text: " 2026", marks: [] },
    ]);
  });

  test("replaceBlock strips markdown markers in tracked-changes mode (no literal asterisks)", () => {
    const state = makeState([{ text: "Old line.", paraId: "AAAA0001" }]);
    const snapshot = createFolioAIEditSnapshot(state.doc);
    const view = makeView(state);

    applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceBlock",
          blockId: snapshot.blocks[0]?.id ?? "",
          text: "**Date:** 2026",
        },
      ],
      mode: "tracked-changes",
    });

    // The word-diff redline interleaves the deleted old text with the new
    // run, so the new text is present but not contiguous. The point here is
    // that the markdown markers never reach the document as literal text.
    const text = view.state.doc.textContent;
    expect(text).toContain("Date:");
    expect(text).toContain("2026");
    expect(text).not.toContain("*");
  });

  test("replaceInBlock **bold** becomes a real bold run mid-block (direct mode)", () => {
    const state = makeState(["Effective Date: TBD."]);
    const snapshot = createFolioAIEditSnapshot(state.doc);
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "replaceInBlock",
          blockId: snapshot.blocks[0]?.id ?? "",
          find: "Date:",
          replace: "**Date:**",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    const block = view.state.doc.child(0);
    expect(block.textContent).toBe("Effective Date: TBD.");
    expect(block.textContent).not.toContain("*");
    const runs: { text: string; marks: string[] }[] = [];
    block.descendants((node) => {
      if (node.isText) {
        runs.push({
          text: node.text ?? "",
          marks: node.marks.map((m) => m.type.name),
        });
      }
    });
    expect(runs).toEqual([
      { text: "Effective ", marks: [] },
      { text: "Date:", marks: ["bold"] },
      { text: " TBD.", marks: [] },
    ]);
  });

  test("tracks a page-break-only insertion through acceptance and rejection", () => {
    const applyPageBreak = () => {
      const view = makeView(makeState(["Anchor block."]));
      const snapshot = createFolioAIEditSnapshot(view.state.doc);
      const result = applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view,
        snapshot,
        operations: [
          {
            id: "op-1",
            type: "insertAfterBlock",
            blockId: "seq-0001",
            text: "",
            pageBreakBefore: true,
          },
        ],
      });

      expect(result.skipped).toEqual([]);
      expect(result.applied.map(({ id }) => id)).toEqual(["op-1"]);
      expect(view.state.doc.childCount).toBe(2);
      expect(view.state.doc.child(1).attrs).toMatchObject({
        pageBreakBefore: true,
      });
      expect(view.state.doc.child(0).attrs["pPrMark"]).toMatchObject({
        kind: "ins",
      });
      expect(view.state.doc.child(1).attrs["pPrMark"]).toBeNull();
      return view;
    };

    const accepting = applyPageBreak();
    acceptAllChanges()(accepting.state, accepting.dispatch);
    expect(accepting.state.doc.childCount).toBe(2);
    expect(accepting.state.doc.child(1).attrs["pageBreakBefore"]).toBe(true);

    const rejecting = applyPageBreak();
    rejectAllChanges()(rejecting.state, rejecting.dispatch);
    expect(rejecting.state.doc.childCount).toBe(1);
  });

  test("tracks a standalone hard page-break carrier through acceptance and rejection", () => {
    const applyHardPageBreak = () => {
      const view = makeView(makeState(["Anchor block."]));
      const snapshot = createFolioAIEditSnapshot(view.state.doc);
      const result = applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view,
        snapshot,
        operations: [
          {
            id: "op-1",
            type: "insertAfterBlock",
            blockId: "seq-0001",
            text: "",
            hardPageBreak: {},
          },
        ],
      });

      expect(result.skipped).toEqual([]);
      expect(view.state.doc.childCount).toBe(2);
      expect(view.state.doc.child(1).firstChild?.type.name).toBe(
        "pageBreakRun",
      );
      expect(
        view.state.doc.child(1).firstChild?.marks.map((mark) => mark.type.name),
      ).toEqual(["insertion"]);
      return view;
    };

    const accepting = applyHardPageBreak();
    acceptAllChanges()(accepting.state, accepting.dispatch);
    expect(accepting.state.doc.childCount).toBe(2);
    expect(accepting.state.doc.child(1).firstChild?.type.name).toBe(
      "pageBreakRun",
    );

    const rejecting = applyHardPageBreak();
    rejectAllChanges()(rejecting.state, rejecting.dispatch);
    expect(rejecting.state.doc.childCount).toBe(1);
  });

  test("signature-table inserts are skipped in tracked-changes mode", () => {
    const view = makeView(makeState(["Anchor block."]));
    const snapshot = createFolioAIEditSnapshot(view.state.doc);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertSignatureTable",
          blockId: "seq-0001",
          parties: [
            { name: "Buyer", signatories: [] },
            { name: "Seller", signatories: [] },
          ],
        },
      ],
    });

    expect(result.applied).toEqual([]);
    expect(result.skipped).toEqual([{ id: "op-1", reason: "unsupportedMode" }]);
    expect(view.state.doc.childCount).toBe(1);
  });

  test("signature-table inserts anchored inside a table cell land after the table", () => {
    const cellParagraph = schema.node(
      "paragraph",
      { listMarker: null, paraId: "cell-3", textId: null },
      [schema.text("Cell text.")],
    );
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [cellParagraph]),
      ]),
    ]);
    const docNode = schema.node("doc", null, [
      schema.node(
        "paragraph",
        { listMarker: null, paraId: null, textId: null },
        [schema.text("Before.")],
      ),
      table,
      schema.node(
        "paragraph",
        { listMarker: null, paraId: null, textId: null },
        [schema.text("After.")],
      ),
    ]);
    const state = EditorState.create({ schema, doc: docNode });
    const snapshot = createFolioAIEditSnapshot(state.doc);
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "op-1",
          type: "insertSignatureTable",
          blockId: "cell-3",
          parties: [
            { name: "Buyer", signatories: [] },
            { name: "Seller", signatories: [] },
          ],
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(result.applied).toHaveLength(1);
    expect(view.state.doc.childCount).toBe(4);
    expect(view.state.doc.child(0).textContent).toBe("Before.");
    expect(view.state.doc.child(1).type.name).toBe("table");
    expect(view.state.doc.child(2).type.name).toBe("table");
    expect(view.state.doc.child(2).textContent).toContain("Buyer");
    expect(view.state.doc.child(3).textContent).toBe("After.");
  });

  test("inserts ordered rows while preserving cells that span the insertion boundary", () => {
    const spanningCell = schema.node("tableCell", { colspan: 2, rowspan: 2 }, [
      schema.node("paragraph", { paraId: "cell-a" }, [schema.text("A")]),
    ]);
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        spanningCell,
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "cell-b" }, [schema.text("B")]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "cell-c" }, [schema.text("C")]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const snapshot = createFolioAIEditSnapshot(state.doc);
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "insert-first-row",
          type: "insertTableRow",
          blockId: "cell-c",
          position: "before",
          cellTexts: ["First"],
        },
        {
          id: "insert-second-row",
          type: "insertTableRow",
          blockId: "cell-c",
          position: "before",
          cellTexts: ["Second"],
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(result.applied.map(({ id }) => id).toSorted()).toEqual([
      "insert-first-row",
      "insert-second-row",
    ]);
    const updatedTable = view.state.doc.child(0);
    expect(updatedTable.childCount).toBe(4);
    expect(updatedTable.child(0).child(0).attrs["rowspan"]).toBe(4);
    expect(updatedTable.child(1).childCount).toBe(1);
    expect(updatedTable.child(1).textContent).toBe("First");
    expect(updatedTable.child(2).textContent).toBe("Second");
    expect(updatedTable.child(3).textContent).toBe("C");
  });

  test("targets the nearest row when the anchor is inside a nested table", () => {
    const innerTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "inner-cell" }, [
            schema.text("Inner"),
          ]),
        ]),
      ]),
    ]);
    const outerTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Outer")]),
          innerTable,
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [outerTable]),
    });
    const snapshot = createFolioAIEditSnapshot(state.doc);
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        {
          id: "insert-inner-row",
          type: "insertTableRow",
          blockId: "inner-cell",
          cellTexts: ["New inner"],
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    const updatedOuterTable = view.state.doc.child(0);
    expect(updatedOuterTable.childCount).toBe(1);
    const updatedInnerTable = updatedOuterTable.child(0).child(0).child(1);
    expect(updatedInnerTable.childCount).toBe(2);
    expect(updatedInnerTable.child(1).textContent).toBe("New inner");
  });

  test("deletes rows while preserving cells that span the deletion boundary", () => {
    const makeMergedTableState = () => {
      const spanningCell = schema.node(
        "tableCell",
        { colspan: 2, rowspan: 2 },
        [schema.node("paragraph", { paraId: "delete-a" }, [schema.text("A")])],
      );
      const table = schema.node("table", null, [
        schema.node("tableRow", null, [
          spanningCell,
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: "delete-b" }, [
              schema.text("B"),
            ]),
          ]),
        ]),
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: "delete-c" }, [
              schema.text("C"),
            ]),
          ]),
        ]),
      ]);
      return EditorState.create({
        schema,
        doc: schema.node("doc", null, [table]),
      });
    };

    const originState = makeMergedTableState();
    const originView = makeView(originState);
    const originResult = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view: originView,
      snapshot: createFolioAIEditSnapshot(originState.doc),
      operations: [
        { id: "delete-origin", type: "deleteTableRow", blockId: "delete-a" },
      ],
      mode: "direct",
    });

    expect(originResult.skipped).toEqual([]);
    const originTable = originView.state.doc.child(0);
    expect(originTable.childCount).toBe(1);
    expect(originTable.child(0).childCount).toBe(2);
    expect(originTable.child(0).child(0).attrs["colspan"]).toBe(2);
    expect(originTable.child(0).child(0).attrs["rowspan"]).toBe(1);
    expect(originTable.textContent).toBe("AC");

    const continuationState = makeMergedTableState();
    const continuationView = makeView(continuationState);
    const continuationResult = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view: continuationView,
      snapshot: createFolioAIEditSnapshot(continuationState.doc),
      operations: [
        {
          id: "delete-continuation",
          type: "deleteTableRow",
          blockId: "delete-c",
        },
      ],
      mode: "direct",
    });

    expect(continuationResult.skipped).toEqual([]);
    const continuationTable = continuationView.state.doc.child(0);
    expect(continuationTable.childCount).toBe(1);
    expect(continuationTable.child(0).childCount).toBe(2);
    expect(continuationTable.child(0).child(0).attrs["rowspan"]).toBe(1);
    expect(continuationTable.textContent).toBe("AB");
  });

  test("deletes only the nearest table when the anchor is nested", () => {
    const innerTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "delete-inner" }, [
            schema.text("Inner"),
          ]),
        ]),
      ]),
    ]);
    const outerTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Before")]),
          innerTable,
          schema.node("paragraph", null, [schema.text("After")]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [outerTable]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "delete-inner-row",
          type: "deleteTableRow",
          blockId: "delete-inner",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.childCount).toBe(1);
    const updatedOuterCell = view.state.doc.child(0).child(0).child(0);
    expect(updatedOuterCell.childCount).toBe(2);
    expect(updatedOuterCell.textContent).toBe("BeforeAfter");
  });

  test("keeps a valid parent when deleting the only row from the only table", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "delete-only" }, [
            schema.text("Only"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "delete-only-row",
          type: "deleteTableRow",
          blockId: "delete-only",
        },
      ],
      mode: "direct",
    });

    expect(result.applied).toEqual([{ id: "delete-only-row" }]);
    expect(result.skipped).toEqual([]);
    expect(view.state.doc.childCount).toBe(1);
    expect(view.state.doc.child(0).type.name).toBe("paragraph");
    expect(view.state.doc.textContent).toBe("");
  });

  test("does not delete an extra row when a batch anchors the same row twice", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "same-row-a" }, [
            schema.text("A"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "same-row-b" }, [
            schema.text("B"),
          ]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "other-row" }, [schema.text("C")]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        { id: "delete-row-a", type: "deleteTableRow", blockId: "same-row-a" },
        { id: "delete-row-b", type: "deleteTableRow", blockId: "same-row-b" },
      ],
      mode: "direct",
    });

    expect(result.applied).toEqual([{ id: "delete-row-a" }]);
    expect(result.skipped).toEqual([
      { id: "delete-row-b", reason: "missingBlock" },
    ]);
    expect(view.state.doc.child(0).childCount).toBe(1);
    expect(view.state.doc.textContent).toBe("C");
  });

  test("recomputes table topology between row deletions in one batch", () => {
    const rows = ["A", "B", "C"].map((text) =>
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: `batch-${text}` }, [
            schema.text(text),
          ]),
        ]),
      ]),
    );
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [schema.node("table", null, rows)]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        { id: "delete-middle", type: "deleteTableRow", blockId: "batch-B" },
        { id: "delete-last", type: "deleteTableRow", blockId: "batch-C" },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(result.applied.map(({ id }) => id).toSorted()).toEqual([
      "delete-last",
      "delete-middle",
    ]);
    expect(view.state.doc.child(0).childCount).toBe(1);
    expect(view.state.doc.textContent).toBe("A");
  });

  test("inserts a column while preserving cells that span its boundary", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2 }, [
          schema.node("paragraph", { paraId: "column-span" }, [
            schema.text("A"),
          ]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "column-left" }, [
            schema.text("B"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "column-right" }, [
            schema.text("C"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "insert-column",
          type: "insertTableColumn",
          blockId: "column-left",
          cellTexts: ["New"],
        },
      ],
      mode: "direct",
    });

    expect(result.applied).toEqual([{ id: "insert-column" }]);
    expect(result.skipped).toEqual([]);
    const updatedTable = view.state.doc.child(0);
    expect(TableMap.get(updatedTable).width).toBe(3);
    expect(updatedTable.child(0).childCount).toBe(1);
    expect(updatedTable.child(0).child(0).attrs["colspan"]).toBe(3);
    expect(updatedTable.child(1).childCount).toBe(3);
    expect(updatedTable.child(1).textContent).toBe("BNewC");
  });

  test("rejects excess column cell text without mutating the table", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2 }, [
          schema.node("paragraph", { paraId: "column-span-top" }, [
            schema.text("A"),
          ]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "column-anchor" }, [
            schema.text("B"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("C")]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "insert-column",
          type: "insertTableColumn",
          blockId: "column-anchor",
          cellTexts: ["One", "Two"],
        },
      ],
      mode: "direct",
    });

    expect(result.applied).toEqual([]);
    expect(result.skipped).toEqual([
      {
        id: "insert-column",
        reason: "payloadDoesNotFit",
        message: expect.stringContaining('cellTexts[1] "Two"'),
      },
    ]);
    expect(view.state.doc).toEqual(state.doc);
  });

  test("targets the nearest column when the anchor is inside a nested table", () => {
    const innerTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "inner-column" }, [
            schema.text("Inner"),
          ]),
        ]),
      ]),
    ]);
    const outerTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Outer")]),
          innerTable,
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [outerTable]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "insert-inner-column",
          type: "insertTableColumn",
          blockId: "inner-column",
          cellTexts: ["New inner"],
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    const updatedOuterTable = view.state.doc.child(0);
    expect(updatedOuterTable.child(0).childCount).toBe(1);
    const updatedInnerTable = updatedOuterTable.child(0).child(0).child(1);
    expect(updatedInnerTable.child(0).childCount).toBe(2);
    expect(updatedInnerTable.textContent).toBe("InnerNew inner");
  });

  test("skips column insertion when a cell has no table ancestors", () => {
    const shallowCell = schema.nodes.tableCell.create(null, [
      schema.node("paragraph", { paraId: "shallow-column" }, [
        schema.text("Cell"),
      ]),
    ]);
    const malformedDoc = schema.nodes.doc.create(null, [shallowCell]);
    const state = EditorState.create({ schema, doc: malformedDoc });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "insert-column",
          type: "insertTableColumn",
          blockId: "shallow-column",
        },
      ],
      mode: "direct",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "insert-column", reason: "unsupportedBlock" }],
    });
    expect(view.state.doc).toEqual(malformedDoc);
  });

  test("orders same-boundary and distinct column inserts against the original table", () => {
    const makeTableState = () => {
      const rows = [
        ["A", "B"],
        ["C", "D"],
      ].map((texts) =>
        schema.node(
          "tableRow",
          null,
          texts.map((text) =>
            schema.node("tableCell", null, [
              schema.node("paragraph", { paraId: `column-${text}` }, [
                schema.text(text),
              ]),
            ]),
          ),
        ),
      );
      return EditorState.create({
        schema,
        doc: schema.node("doc", null, [schema.node("table", null, rows)]),
      });
    };

    const sameBoundaryState = makeTableState();
    const sameBoundaryView = makeView(sameBoundaryState);
    const sameBoundaryResult = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view: sameBoundaryView,
      snapshot: createFolioAIEditSnapshot(sameBoundaryState.doc),
      operations: [
        {
          id: "first-column",
          type: "insertTableColumn",
          blockId: "column-A",
          cellTexts: ["First top", "First bottom"],
        },
        {
          id: "second-column",
          type: "insertTableColumn",
          blockId: "column-C",
          cellTexts: ["Second top", "Second bottom"],
        },
      ],
      mode: "direct",
    });

    expect(sameBoundaryResult.skipped).toEqual([]);
    expect(sameBoundaryView.state.doc.child(0).child(0).textContent).toBe(
      "AFirst topSecond topB",
    );
    expect(sameBoundaryView.state.doc.child(0).child(1).textContent).toBe(
      "CFirst bottomSecond bottomD",
    );

    const distinctState = makeTableState();
    const distinctView = makeView(distinctState);
    const distinctResult = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view: distinctView,
      snapshot: createFolioAIEditSnapshot(distinctState.doc),
      operations: [
        {
          id: "left-column",
          type: "insertTableColumn",
          blockId: "column-C",
          cellTexts: ["Left top", "Left bottom"],
        },
        {
          id: "right-column",
          type: "insertTableColumn",
          blockId: "column-B",
          cellTexts: ["Right top", "Right bottom"],
        },
      ],
      mode: "direct",
    });

    expect(distinctResult.skipped).toEqual([]);
    expect(distinctView.state.doc.child(0).child(0).textContent).toBe(
      "ALeft topBRight top",
    );
    expect(distinctView.state.doc.child(0).child(1).textContent).toBe(
      "CLeft bottomDRight bottom",
    );
  });

  test("maps column insertion through earlier operations in a mixed batch", () => {
    const rows = [
      ["A", "B"],
      ["C", "D"],
    ].map((texts) =>
      schema.node(
        "tableRow",
        null,
        texts.map((text) =>
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: `mixed-${text}` }, [
              schema.text(text),
            ]),
          ]),
        ),
      ),
    );
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [schema.node("table", null, rows)]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "insert-column",
          type: "insertTableColumn",
          blockId: "mixed-C",
          cellTexts: ["New top", "New bottom"],
        },
        {
          id: "insert-row",
          type: "insertTableRow",
          blockId: "mixed-C",
          cellTexts: ["E", "F"],
        },
        {
          id: "insert-before-table",
          type: "insertBeforeBlock",
          blockId: "mixed-A",
          text: "Before table",
          tablePlacement: "besideTable",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.child(0).textContent).toBe("Before table");
    const updatedTable = view.state.doc.child(1);
    expect(updatedTable.childCount).toBe(3);
    expect(updatedTable.child(0).textContent).toBe("ANew topB");
    expect(updatedTable.child(1).textContent).toBe("CNew bottomD");
    expect(updatedTable.child(2).childCount).toBe(3);
    expect(updatedTable.child(2).textContent).toBe("EF");
  });

  test("deletes a column while preserving cells that span it", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2, colwidth: [100, 200] }, [
          schema.node("paragraph", { paraId: "delete-column-span" }, [
            schema.text("A"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("B")]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "delete-column-left" }, [
            schema.text("C"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "delete-column-middle" }, [
            schema.text("D"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("E")]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "delete-column",
          type: "deleteTableColumn",
          blockId: "delete-column-middle",
        },
      ],
      mode: "direct",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [{ id: "delete-column" }],
      skipped: [],
    });
    const updatedTable = view.state.doc.child(0);
    expect(TableMap.get(updatedTable).width).toBe(2);
    expect(updatedTable.child(0).child(0).attrs["colspan"]).toBe(1);
    expect(updatedTable.child(0).child(0).attrs["colwidth"]).toEqual([100]);
    expect(updatedTable.child(0).textContent).toBe("AB");
    expect(updatedTable.child(1).textContent).toBe("CE");
  });

  test("targets the nearest column for deletion inside a nested table", () => {
    const innerTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "delete-inner-column" }, [
            schema.text("Inner A"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Inner B")]),
        ]),
      ]),
    ]);
    const outerTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Outer")]),
          innerTable,
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [outerTable]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "delete-inner-column",
          type: "deleteTableColumn",
          blockId: "delete-inner-column",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    const updatedOuterTable = view.state.doc.child(0);
    expect(updatedOuterTable.child(0).childCount).toBe(1);
    const updatedInnerTable = updatedOuterTable.child(0).child(0).child(1);
    expect(TableMap.get(updatedInnerTable).width).toBe(1);
    expect(updatedInnerTable.textContent).toBe("Inner B");
  });

  test("keeps a valid parent when deleting the only table column", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "delete-only-column" }, [
            schema.text("Cell"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "delete-column",
          type: "deleteTableColumn",
          blockId: "delete-only-column",
        },
      ],
      mode: "direct",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [{ id: "delete-column" }],
      skipped: [],
    });
    expect(view.state.doc.childCount).toBe(1);
    expect(view.state.doc.child(0).type.name).toBe("paragraph");
    expect(view.state.doc.textContent).toBe("");
  });

  test("does not delete an extra column when a batch targets the same column twice", () => {
    const rows = [
      ["A", "B"],
      ["C", "D"],
    ].map((texts) =>
      schema.node(
        "tableRow",
        null,
        texts.map((text) =>
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: `duplicate-column-${text}` }, [
              schema.text(text),
            ]),
          ]),
        ),
      ),
    );
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [schema.node("table", null, rows)]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "delete-top",
          type: "deleteTableColumn",
          blockId: "duplicate-column-A",
        },
        {
          id: "delete-bottom",
          type: "deleteTableColumn",
          blockId: "duplicate-column-C",
        },
      ],
      mode: "direct",
    });

    expect(result.applied).toEqual([{ id: "delete-top" }]);
    expect(result.skipped).toEqual([
      { id: "delete-bottom", reason: "missingBlock" },
    ]);
    expect(TableMap.get(view.state.doc.child(0)).width).toBe(1);
    expect(view.state.doc.child(0).textContent).toBe("BD");
  });

  test("recomputes table topology between column deletions in one batch", () => {
    const rows = [
      ["A", "B", "C"],
      ["D", "E", "F"],
    ].map((texts) =>
      schema.node(
        "tableRow",
        null,
        texts.map((text) =>
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: `batch-column-${text}` }, [
              schema.text(text),
            ]),
          ]),
        ),
      ),
    );
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [
        schema.node(
          "table",
          {
            columnWidths: [1200, 1800, 2400],
            _originalFormatting: {
              sourceXml: "<w:tblPr/>",
              gridSourceXml: "<w:tblGrid/>",
            },
          },
          rows,
        ),
      ]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "delete-middle",
          type: "deleteTableColumn",
          blockId: "batch-column-B",
        },
        {
          id: "delete-right",
          type: "deleteTableColumn",
          blockId: "batch-column-C",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(result.applied.map(({ id }) => id).toSorted()).toEqual([
      "delete-middle",
      "delete-right",
    ]);
    expect(TableMap.get(view.state.doc.child(0)).width).toBe(1);
    expect(view.state.doc.child(0).textContent).toBe("AD");
    expect(view.state.doc.child(0).attrs["columnWidths"]).toEqual([1200]);
    expect(view.state.doc.child(0).attrs["_originalFormatting"]).toEqual({
      sourceXml: "<w:tblPr/>",
    });
  });

  test("direct deletion splices the first, middle, or last authored grid width", () => {
    for (const { removedIndex, expectedWidths } of [
      { removedIndex: 0, expectedWidths: [1800, 2400] },
      { removedIndex: 1, expectedWidths: [1200, 2400] },
      { removedIndex: 2, expectedWidths: [1200, 1800] },
    ]) {
      const rows = [
        ["A", "B", "C"],
        ["D", "E", "F"],
      ].map((texts, rowIndex) =>
        schema.node(
          "tableRow",
          null,
          texts.map((text, columnIndex) =>
            schema.node("tableCell", null, [
              schema.node(
                "paragraph",
                { paraId: `grid-${rowIndex}-${columnIndex}` },
                [schema.text(text)],
              ),
            ]),
          ),
        ),
      );
      const state = EditorState.create({
        schema,
        doc: schema.node("doc", null, [
          schema.node(
            "table",
            {
              columnWidths: [1200, 1800, 2400],
              _originalFormatting: {
                sourceXml: "<w:tblPr/>",
                gridSourceXml: "<w:tblGrid/>",
              },
            },
            rows,
          ),
        ]),
      });
      const view = makeView(state);

      const result = applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view,
        snapshot: createFolioAIEditSnapshot(state.doc),
        operations: [
          {
            id: "delete-column",
            type: "deleteTableColumn",
            blockId: `grid-0-${removedIndex}`,
          },
        ],
        mode: "direct",
      });

      expect(result.skipped).toEqual([]);
      expect(view.state.doc.child(0).attrs["columnWidths"]).toEqual(
        expectedWidths,
      );
      expect(view.state.doc.child(0).attrs["_originalFormatting"]).toEqual({
        sourceXml: "<w:tblPr/>",
      });
    }
  });

  test("keeps insertion and deletion targets stable at the same column boundary", () => {
    const rows = [
      ["A", "B"],
      ["C", "D"],
    ].map((texts) =>
      schema.node(
        "tableRow",
        null,
        texts.map((text) =>
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: `mixed-column-${text}` }, [
              schema.text(text),
            ]),
          ]),
        ),
      ),
    );
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [schema.node("table", null, rows)]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "delete-column",
          type: "deleteTableColumn",
          blockId: "mixed-column-B",
        },
        {
          id: "insert-column",
          type: "insertTableColumn",
          blockId: "mixed-column-B",
          position: "before",
          cellTexts: ["New top", "New bottom"],
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.child(0).child(0).textContent).toBe("ANew top");
    expect(view.state.doc.child(0).child(1).textContent).toBe("CNew bottom");
  });

  test("refuses a row insertion after column deletion and applies the independent insertion", () => {
    const rows = [
      ["A", "B"],
      ["C", "D"],
    ].map((texts) =>
      schema.node(
        "tableRow",
        null,
        texts.map((text) =>
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: `mapped-column-${text}` }, [
              schema.text(text),
            ]),
          ]),
        ),
      ),
    );
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [schema.node("table", null, rows)]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "delete-column",
          type: "deleteTableColumn",
          blockId: "mapped-column-C",
        },
        {
          id: "insert-row",
          type: "insertTableRow",
          blockId: "mapped-column-D",
          cellTexts: ["E", "F"],
        },
        {
          id: "insert-before-table",
          type: "insertBeforeBlock",
          blockId: "mapped-column-A",
          text: "Before table",
          tablePlacement: "besideTable",
        },
      ],
      mode: "direct",
    });

    // The new row's two texts are checked against the one column left.
    expect(result.skipped.map(({ id, reason }) => ({ id, reason }))).toEqual([
      { id: "insert-row", reason: "payloadDoesNotFit" },
    ]);
    expect(view.state.doc.child(0).textContent).toBe("Before table");
    const updatedTable = view.state.doc.child(1);
    expect(TableMap.get(updatedTable).width).toBe(1);
    expect(updatedTable.childCount).toBe(2);
    expect(updatedTable.textContent).toBe("BD");
  });

  test("table-column deletes create one revision per removed cell", () => {
    const makeTrackedColumnDeletionState = () => {
      const rows = [
        ["A", "B"],
        ["C", "D"],
      ].map((texts) =>
        schema.node(
          "tableRow",
          null,
          texts.map((text) =>
            schema.node("tableCell", null, [
              schema.node(
                "paragraph",
                { paraId: `tracked-delete-column-${text}` },
                [schema.text(text)],
              ),
            ]),
          ),
        ),
      );
      return EditorState.create({
        schema,
        doc: schema.node("doc", null, [schema.node("table", null, rows)]),
      });
    };

    const accepting = makeView(makeTrackedColumnDeletionState());
    const acceptedResult = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view: accepting,
      snapshot: createFolioAIEditSnapshot(accepting.state.doc),
      operations: [
        {
          id: "delete-column",
          type: "deleteTableColumn",
          blockId: "tracked-delete-column-B",
        },
      ],
      mode: "tracked-changes",
    });
    const revisionId = acceptedResult.applied.at(0)?.revisionId;
    if (revisionId === undefined) {
      throw new Error("expected a column deletion revision");
    }
    // The save writes each cell's marker as a revision of its own.
    expect(acceptedResult).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [
        {
          id: "delete-column",
          revisionId,
          revisionIds: [revisionId, revisionId + 1],
        },
      ],
      skipped: [],
    });
    const pendingTable = accepting.state.doc.child(0);
    expect(TableMap.get(pendingTable).width).toBe(2);
    expect(pendingTable.child(0).child(1).attrs["cellMarker"]).toEqual({
      kind: "del",
      info: { revisionId, author: "AI", date: expect.any(String) },
    });
    expect(pendingTable.child(1).child(1).attrs["cellMarker"]).toEqual({
      kind: "del",
      info: {
        revisionId: revisionId + 1,
        author: "AI",
        date: expect.any(String),
      },
    });
    const deletedCells = () =>
      getTrackedChangesFromDoc(accepting.state.doc).filter(
        ({ type }) => type === "cellDeleted",
      );
    expect(deletedCells()).toEqual(
      ["B", "D"].map((text, index) => ({
        id: revisionId + index,
        type: "cellDeleted",
        author: "AI",
        date: expect.any(String),
        text,
        blockId: expect.any(String),
        part: { type: "story", story: { type: "main" } },
      })),
    );

    // Accepting one cell's revision leaves the other pending.
    expect(
      acceptAIEditRevision(revisionId)(accepting.state, accepting.dispatch),
    ).toBe(true);
    expect(deletedCells()).toHaveLength(1);
    expect(
      acceptAIEditRevision(revisionId + 1)(accepting.state, accepting.dispatch),
    ).toBe(true);
    const acceptedTable = accepting.state.doc.child(0);
    expect(TableMap.get(acceptedTable).width).toBe(1);
    expect(acceptedTable.textContent).toBe("AC");

    const rejecting = makeView(makeTrackedColumnDeletionState());
    const rejectedResult = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view: rejecting,
      snapshot: createFolioAIEditSnapshot(rejecting.state.doc),
      operations: [
        {
          id: "delete-column",
          type: "deleteTableColumn",
          blockId: "tracked-delete-column-B",
        },
      ],
      mode: "tracked-changes",
    });
    const rejectedRevisionId = rejectedResult.applied.at(0)?.revisionId;
    if (rejectedRevisionId === undefined) {
      throw new Error("expected a column deletion revision");
    }
    for (const id of [rejectedRevisionId, rejectedRevisionId + 1]) {
      expect(
        rejectAIEditRevision(id)(rejecting.state, rejecting.dispatch),
      ).toBe(true);
    }
    const rejectedTable = rejecting.state.doc.child(0);
    expect(TableMap.get(rejectedTable).width).toBe(2);
    expect(rejectedTable.textContent).toBe("ABCD");
    expect(rejectedTable.child(0).child(1).attrs["cellMarker"]).toBeNull();
    expect(rejectedTable.child(1).child(1).attrs["cellMarker"]).toBeNull();
  });

  test("tracked column deletion rejects a column crossed by a colspan", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2 }, [
          schema.node("paragraph", { paraId: "tracked-delete-column-span" }, [
            schema.text("A"),
          ]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "tracked-delete-column-left" }, [
            schema.text("B"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "tracked-delete-column-right" }, [
            schema.text("C"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "delete-column",
          type: "deleteTableColumn",
          blockId: "tracked-delete-column-right",
        },
      ],
      mode: "tracked-changes",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "delete-column", reason: "unsupportedBlock" }],
    });
    expect(view.state.doc).toEqual(state.doc);
  });

  test("table-column inserts create one revision per new cell", () => {
    const makeTrackedColumnState = () => {
      const rows = [
        ["A", "B"],
        ["C", "D"],
      ].map((texts) =>
        schema.node(
          "tableRow",
          null,
          texts.map((text) =>
            schema.node("tableCell", null, [
              schema.node("paragraph", { paraId: `tracked-column-${text}` }, [
                schema.text(text),
              ]),
            ]),
          ),
        ),
      );
      return EditorState.create({
        schema,
        doc: schema.node("doc", null, [schema.node("table", null, rows)]),
      });
    };

    const accepting = makeView(makeTrackedColumnState());
    const acceptedResult = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view: accepting,
      snapshot: createFolioAIEditSnapshot(accepting.state.doc),
      operations: [
        {
          id: "insert-column",
          type: "insertTableColumn",
          blockId: "tracked-column-A",
          cellTexts: ["New top", "New bottom"],
        },
      ],
      mode: "tracked-changes",
    });
    const revisionId = acceptedResult.applied.at(0)?.revisionId;
    if (revisionId === undefined) {
      throw new Error("expected a column insertion revision");
    }
    // The save writes each cell's marker as a revision of its own.
    expect(acceptedResult).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [
        {
          id: "insert-column",
          revisionId,
          revisionIds: [revisionId, revisionId + 1],
        },
      ],
      skipped: [],
    });
    const pendingTable = accepting.state.doc.child(0);
    expect(pendingTable.child(0).child(1).attrs["cellMarker"]).toEqual({
      kind: "ins",
      info: { revisionId, author: "AI", date: expect.any(String) },
    });
    expect(pendingTable.child(1).child(1).attrs["cellMarker"]).toEqual({
      kind: "ins",
      info: {
        revisionId: revisionId + 1,
        author: "AI",
        date: expect.any(String),
      },
    });
    const insertedCells = () =>
      getTrackedChangesFromDoc(accepting.state.doc).filter(
        ({ type }) => type === "cellInserted",
      );
    expect(insertedCells()).toEqual(
      ["New top", "New bottom"].map((text, index) => ({
        id: revisionId + index,
        type: "cellInserted",
        author: "AI",
        date: expect.any(String),
        text,
        blockId: expect.any(String),
        part: { type: "story", story: { type: "main" } },
      })),
    );

    // Accepting one cell's revision leaves the other pending.
    expect(
      acceptAIEditRevision(revisionId)(accepting.state, accepting.dispatch),
    ).toBe(true);
    expect(insertedCells()).toHaveLength(1);
    expect(
      acceptAIEditRevision(revisionId + 1)(accepting.state, accepting.dispatch),
    ).toBe(true);
    const acceptedTable = accepting.state.doc.child(0);
    expect(TableMap.get(acceptedTable).width).toBe(3);
    expect(acceptedTable.child(0).child(1).attrs["cellMarker"]).toBeNull();
    expect(acceptedTable.child(1).child(1).attrs["cellMarker"]).toBeNull();

    const rejecting = makeView(makeTrackedColumnState());
    const rejectedResult = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view: rejecting,
      snapshot: createFolioAIEditSnapshot(rejecting.state.doc),
      operations: [
        {
          id: "insert-column",
          type: "insertTableColumn",
          blockId: "tracked-column-A",
          cellTexts: ["New top", "New bottom"],
        },
      ],
      mode: "tracked-changes",
    });
    const rejectedRevisionId = rejectedResult.applied.at(0)?.revisionId;
    if (rejectedRevisionId === undefined) {
      throw new Error("expected a column insertion revision");
    }
    expect(accepting.state.doc.textContent).toBe("ANew topBCNew bottomD");
    expect(rejecting.state.doc.textContent).toBe("ANew topBCNew bottomD");
    for (const id of [rejectedRevisionId, rejectedRevisionId + 1]) {
      expect(
        rejectAIEditRevision(id)(rejecting.state, rejecting.dispatch),
      ).toBe(true);
    }
    const rejectedTable = rejecting.state.doc.child(0);
    expect(TableMap.get(rejectedTable).width).toBe(2);
    expect(rejectedTable.textContent).toBe("ABCD");
  });

  test("tracked column insertion rejects a boundary crossed by a colspan", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2 }, [
          schema.node("paragraph", { paraId: "tracked-column-span" }, [
            schema.text("A"),
          ]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "tracked-column-left" }, [
            schema.text("B"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "tracked-column-right" }, [
            schema.text("C"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "insert-column",
          type: "insertTableColumn",
          blockId: "tracked-column-left",
        },
      ],
      mode: "tracked-changes",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "insert-column", reason: "unsupportedBlock" }],
    });
    expect(view.state.doc).toEqual(state.doc);
  });

  test("merges a rectangular table region and preserves cell content order", () => {
    const rows = [
      ["A", "B"],
      ["C", "D"],
    ].map((texts) =>
      schema.node(
        "tableRow",
        null,
        texts.map((text) =>
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: `merge-${text}` }, [
              schema.text(text),
            ]),
          ]),
        ),
      ),
    );
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [schema.node("table", null, rows)]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "merge-cells",
          type: "mergeTableCells",
          blockId: "merge-A",
          endBlockId: "merge-D",
        },
      ],
      mode: "direct",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [{ id: "merge-cells" }],
      skipped: [],
    });
    // Merging whole rows leaves the lower row no cell of its own, so it goes
    // and the merged cell spans the one row left: a row of nothing but
    // continuations reopens as a different table.
    const table = view.state.doc.child(0);
    expect(TableMap.get(table)).toMatchObject({ width: 2, height: 1 });
    expect(table.childCount).toBe(1);
    expect(table.child(0).childCount).toBe(1);
    expect(table.child(0).child(0).attrs).toMatchObject({
      colspan: 2,
      rowspan: 1,
    });
    expect(table.child(0).child(0).textContent).toBe("ABCD");
    expect(table.child(0).child(0).childCount).toBe(4);
  });

  test("merges a region that fully encloses an existing span", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2 }, [
          schema.node("paragraph", { paraId: "merge-span-A" }, [
            schema.text("A"),
          ]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "merge-span-B" }, [
            schema.text("B"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "merge-span-C" }, [
            schema.text("C"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "merge-span",
          type: "mergeTableCells",
          blockId: "merge-span-A",
          endBlockId: "merge-span-C",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    // Both rows are wholly merged, so one row is left for the merged cell.
    expect(view.state.doc.child(0).childCount).toBe(1);
    const merged = view.state.doc.child(0).child(0).child(0);
    expect(merged.attrs).toMatchObject({ colspan: 2, rowspan: 1 });
    expect(merged.textContent).toBe("ABC");
  });

  test("rejects a merge that cuts through an existing span without mutation", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2 }, [
          schema.node("paragraph", { paraId: "partial-A" }, [schema.text("A")]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "partial-D" }, [schema.text("D")]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "partial-B" }, [schema.text("B")]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "partial-C" }, [schema.text("C")]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "partial-E" }, [schema.text("E")]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "partial-merge",
          type: "mergeTableCells",
          blockId: "partial-D",
          endBlockId: "partial-C",
        },
      ],
      mode: "direct",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "partial-merge", reason: "unsupportedBlock" }],
    });
    expect(view.state.doc).toEqual(state.doc);
  });

  test("applies cell text edits before merging and maps the table through earlier insertions", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "mapped-merge-A" }, [
            schema.text("A"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "mapped-merge-B" }, [
            schema.text("B"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "merge",
          type: "mergeTableCells",
          blockId: "mapped-merge-A",
          endBlockId: "mapped-merge-B",
        },
        {
          id: "replace",
          type: "replaceInBlock",
          blockId: "mapped-merge-B",
          find: "B",
          replace: "Changed",
        },
        {
          id: "insert-before",
          type: "insertBeforeBlock",
          blockId: "mapped-merge-A",
          text: "Before",
          tablePlacement: "besideTable",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.child(0).textContent).toBe("Before");
    const merged = view.state.doc.child(1).child(0).child(0);
    expect(merged.attrs["colspan"]).toBe(2);
    expect(merged.textContent).toBe("AChanged");
  });

  test("rejects conflicting or duplicate merge claims deterministically", () => {
    const rows = [
      ["A", "B", "C"],
      ["D", "E", "F"],
    ].map((texts) =>
      schema.node(
        "tableRow",
        null,
        texts.map((text) =>
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: `claim-${text}` }, [
              schema.text(text),
            ]),
          ]),
        ),
      ),
    );
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [schema.node("table", null, rows)]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "first",
          type: "mergeTableCells",
          blockId: "claim-A",
          endBlockId: "claim-B",
        },
        {
          id: "duplicate",
          type: "mergeTableCells",
          blockId: "claim-B",
          endBlockId: "claim-A",
        },
        {
          id: "overlap",
          type: "mergeTableCells",
          blockId: "claim-B",
          endBlockId: "claim-C",
        },
      ],
      mode: "direct",
    });

    expect(result.applied).toEqual([{ id: "first" }]);
    expect(result.skipped).toEqual([
      // The first merge joined the cell of B, which both others name.
      { id: "duplicate", reason: "missingBlock" },
      { id: "overlap", reason: "missingBlock" },
    ]);
    expect(view.state.doc.child(0).child(0).child(0).textContent).toBe("AB");
  });

  test("inserts a column beside cells the same batch merged", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "structural-A" }, [
            schema.text("A"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "structural-B" }, [
            schema.text("B"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "merge",
          type: "mergeTableCells",
          blockId: "structural-A",
          endBlockId: "structural-B",
        },
        {
          id: "insert-column",
          type: "insertTableColumn",
          blockId: "structural-B",
        },
      ],
      mode: "direct",
    });

    expect(result.applied).toEqual([{ id: "merge" }, { id: "insert-column" }]);
    expect(result.skipped).toEqual([]);
    const written = view.state.doc.child(0);
    expect(TableMap.get(written).width).toBe(3);
    const row = written.child(0);
    expect(row.childCount).toBe(2);
    expect(row.child(0).attrs["colspan"]).toBe(2);
    expect(row.child(0).textContent).toBe("AB");
    expect(row.child(1).textContent).toBe("");
  });

  test("tracks an empty vertical merge as one reversible cell revision", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "tracked-merge-start" }, [
            schema.text("A"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "tracked-merge-side-a" }, [
            schema.text("X"),
          ]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node(
          "tableCell",
          {
            verticalAlign: "bottom",
            _originalFormatting: { verticalAlign: "bottom" },
          },
          [schema.node("paragraph", { paraId: "tracked-merge-empty-b" })],
        ),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "tracked-merge-side-b" }, [
            schema.text("Y"),
          ]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node(
          "tableCell",
          {
            verticalAlign: "center",
            _originalFormatting: { verticalAlign: "center" },
          },
          [schema.node("paragraph", { paraId: "tracked-merge-empty-c" })],
        ),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "tracked-merge-side-c" }, [
            schema.text("Z"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "tracked-merge",
          type: "mergeTableCells",
          blockId: "tracked-merge-start",
          rowCount: 3,
        },
      ],
      mode: "tracked-changes",
    });

    expect(result.skipped).toEqual([]);
    const revisionId = result.applied.at(0)?.revisionId;
    expect(typeof revisionId).toBe("number");
    expect(result.applied.at(0)?.revisionIds).toEqual([revisionId]);
    const mergedCell = view.state.doc.child(0).child(0).child(0);
    expect(mergedCell.attrs["rowspan"]).toBe(3);
    expect(view.state.doc.child(0).child(1).childCount).toBe(1);
    expect(view.state.doc.child(0).child(2).childCount).toBe(1);
    expect(mergedCell.attrs["_docxVMergeContinuationCells"]).toEqual([
      expect.objectContaining({
        formatting: expect.objectContaining({
          vMerge: "continue",
          verticalAlign: "bottom",
        }),
        structuralChange: {
          type: "tableCellMerge",
          info: { id: revisionId, author: "AI", date: expect.any(String) },
          verticalMerge: "continue",
          verticalMergeOriginal: "rest",
        },
      }),
      expect.objectContaining({
        formatting: expect.objectContaining({
          vMerge: "continue",
          verticalAlign: "center",
        }),
        structuralChange: expect.objectContaining({
          type: "tableCellMerge",
          info: expect.objectContaining({ id: revisionId }),
        }),
      }),
    ]);

    if (revisionId === undefined) {
      throw new Error("expected a vertical merge revision");
    }
    expect(acceptAIEditRevision(revisionId)(view.state, view.dispatch)).toBe(
      true,
    );
    const acceptedContinuations = view.state.doc.child(0).child(0).child(0)
      .attrs["_docxVMergeContinuationCells"];
    expect(acceptedContinuations).toEqual([
      expect.not.objectContaining({ structuralChange: expect.anything() }),
      expect.not.objectContaining({ structuralChange: expect.anything() }),
    ]);

    const rejectingView = makeView(state);
    const rejectingResult = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view: rejectingView,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "tracked-merge",
          type: "mergeTableCells",
          blockId: "tracked-merge-start",
          rowCount: 3,
        },
      ],
      mode: "tracked-changes",
    });
    const rejectingRevisionId = rejectingResult.applied.at(0)?.revisionId;
    if (rejectingRevisionId === undefined) {
      throw new Error("expected a vertical merge revision");
    }
    expect(
      rejectAIEditRevision(rejectingRevisionId)(
        rejectingView.state,
        rejectingView.dispatch,
      ),
    ).toBe(true);
    const rejectedTable = rejectingView.state.doc.child(0);
    expect(rejectedTable.child(0).child(0).attrs["rowspan"]).toBe(1);
    expect(rejectedTable.child(1).child(0).attrs).toMatchObject({
      cellMarker: null,
      _originalFormatting: { verticalAlign: "bottom" },
    });
    expect(rejectedTable.child(2).child(0).attrs).toMatchObject({
      cellMarker: null,
      _originalFormatting: { verticalAlign: "center" },
    });
  });

  test("tracked merging rejects ambiguous topology without mutation", () => {
    const cases = [
      {
        name: "horizontal",
        table: schema.node("table", null, [
          schema.node("tableRow", null, [
            schema.node("tableCell", null, [
              schema.node(
                "paragraph",
                { paraId: "tracked-merge-horizontal-a" },
                [schema.text("A")],
              ),
            ]),
            schema.node("tableCell", null, [
              schema.node(
                "paragraph",
                { paraId: "tracked-merge-horizontal-b" },
                [schema.text("B")],
              ),
            ]),
          ]),
        ]),
        operation: {
          id: "tracked-merge-horizontal",
          type: "mergeTableCells" as const,
          blockId: "tracked-merge-horizontal-a",
          endBlockId: "tracked-merge-horizontal-b",
        },
      },
      {
        name: "content-bearing continuation",
        table: schema.node("table", null, [
          schema.node("tableRow", null, [
            schema.node("tableCell", null, [
              schema.node("paragraph", { paraId: "tracked-merge-content-a" }, [
                schema.text("A"),
              ]),
            ]),
          ]),
          schema.node("tableRow", null, [
            schema.node("tableCell", null, [
              schema.node("paragraph", { paraId: "tracked-merge-content-b" }, [
                schema.text("B"),
              ]),
            ]),
          ]),
        ]),
        operation: {
          id: "tracked-merge-content",
          type: "mergeTableCells" as const,
          blockId: "tracked-merge-content-a",
          endBlockId: "tracked-merge-content-b",
        },
      },
      {
        name: "marked continuation",
        table: schema.node("table", null, [
          schema.node("tableRow", null, [
            schema.node("tableCell", null, [
              schema.node("paragraph", { paraId: "tracked-merge-marked-a" }, [
                schema.text("A"),
              ]),
            ]),
          ]),
          schema.node("tableRow", null, [
            schema.node(
              "tableCell",
              {
                cellMarker: {
                  kind: "ins",
                  info: {
                    revisionId: 7,
                    author: "Existing",
                    date: "2026-07-17T00:00:00.000Z",
                  },
                },
              },
              [schema.node("paragraph", { paraId: "tracked-merge-marked-b" })],
            ),
          ]),
        ]),
        operation: {
          id: "tracked-merge-marked",
          type: "mergeTableCells" as const,
          blockId: "tracked-merge-marked-a",
          rowCount: 2,
        },
      },
    ];

    for (const { name, table, operation } of cases) {
      const state = EditorState.create({
        schema,
        doc: schema.node("doc", null, [table]),
      });
      const view = makeView(state);
      expect(
        applyFolioAIEditOperations({
          undefinedReferences: "refuse",
          view,
          snapshot: createFolioAIEditSnapshot(state.doc),
          operations: [operation],
          mode: "tracked-changes",
        }),
        name,
      ).toEqual({
        nextRevisionId: expect.any(Number),
        applied: [],
        skipped: [{ id: operation.id, reason: "unsupportedBlock" }],
      });
      expect(view.state.doc.eq(state.doc), name).toBe(true);
    }
  });

  test("treats a same-cell merge as a no-op in either mode", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "single-merge" }, [
            schema.text("A"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });

    const directView = makeView(state);
    expect(
      applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view: directView,
        snapshot: createFolioAIEditSnapshot(state.doc),
        operations: [
          {
            id: "same-cell",
            type: "mergeTableCells",
            blockId: "single-merge",
            endBlockId: "single-merge",
          },
        ],
        mode: "direct",
      }),
    ).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "same-cell", reason: "noopOperation" }],
    });

    const trackedView = makeView(state);
    expect(
      applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view: trackedView,
        snapshot: createFolioAIEditSnapshot(state.doc),
        operations: [
          {
            id: "tracked-merge",
            type: "mergeTableCells",
            blockId: "single-merge",
            endBlockId: "single-merge",
          },
        ],
        mode: "tracked-changes",
      }),
    ).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "tracked-merge", reason: "noopOperation" }],
    });
  });

  test("splits a rectangular cell while preserving content and column widths", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node(
          "tableCell",
          { colspan: 2, rowspan: 2, colwidth: [100, 200] },
          [
            schema.node("paragraph", { paraId: "split-all" }, [
              schema.text("Content"),
            ]),
          ],
        ),
      ]),
      schema.node("tableRow"),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        { id: "split-cell", type: "splitTableCell", blockId: "split-all" },
      ],
      mode: "direct",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [{ id: "split-cell" }],
      skipped: [],
    });
    const updatedTable = view.state.doc.child(0);
    expect(TableMap.get(updatedTable)).toMatchObject({ width: 2, height: 2 });
    expect(updatedTable.child(0).childCount).toBe(2);
    expect(updatedTable.child(1).childCount).toBe(2);
    expect(updatedTable.child(0).child(0).textContent).toBe("Content");
    expect(updatedTable.child(0).child(1).textContent).toBe("");
    expect(updatedTable.child(1).textContent).toBe("");
    expect(updatedTable.child(0).child(0).attrs).toMatchObject({
      colspan: 1,
      rowspan: 1,
      colwidth: [100],
    });
    expect(updatedTable.child(0).child(1).attrs["colwidth"]).toEqual([200]);
    expect(updatedTable.child(1).child(0).attrs["colwidth"]).toEqual([100]);
    expect(updatedTable.child(1).child(1).attrs["colwidth"]).toEqual([200]);
  });

  test("tracks a vertical split as one reversible cell merge revision", () => {
    const continuationCells = [
      {
        type: "tableCell" as const,
        formatting: {
          vMerge: "continue" as const,
          verticalAlign: "bottom" as const,
        },
        content: [
          {
            _docxParagraphSourceBinding: { type: "authored" as const },
            type: "paragraph" as const,
            content: [
              {
                type: "run" as const,
                content: [{ type: "text" as const, text: "Second" }],
              },
            ],
          },
        ],
      },
      {
        type: "tableCell" as const,
        formatting: {
          vMerge: "continue" as const,
          verticalAlign: "center" as const,
        },
        content: [
          {
            _docxParagraphSourceBinding: { type: "authored" as const },
            type: "paragraph" as const,
            content: [
              {
                type: "run" as const,
                content: [{ type: "text" as const, text: "Third" }],
              },
            ],
          },
        ],
      },
    ];
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node(
          "tableCell",
          {
            rowspan: 3,
            _originalFormatting: { vMerge: "restart" },
            _docxVMergeContinuationCells: continuationCells,
          },
          [
            schema.node("paragraph", { paraId: "tracked-split" }, [
              schema.text("Content"),
            ]),
          ],
        ),
      ]),
      schema.node("tableRow"),
      schema.node("tableRow"),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        { id: "split-cell", type: "splitTableCell", blockId: "tracked-split" },
      ],
      mode: "tracked-changes",
    });

    expect(result.skipped).toEqual([]);
    const revisionId = result.applied.at(0)?.revisionId;
    expect(typeof revisionId).toBe("number");
    expect(result.applied.at(0)?.revisionIds).toEqual([revisionId]);
    const splitTable = view.state.doc.child(0);
    expect(splitTable.child(0).child(0).attrs["rowspan"]).toBe(1);
    expect(splitTable.child(1).childCount).toBe(1);
    expect(splitTable.child(2).childCount).toBe(1);
    expect(splitTable.child(1).child(0).textContent).toBe("Second");
    expect(splitTable.child(2).child(0).textContent).toBe("Third");
    // Bun's toMatchObject mutates nested attrs, so assert a copy of the live node.
    expect(structuredClone(splitTable.child(1).child(0).attrs)).toMatchObject({
      cellMarker: {
        kind: "merge",
        info: {
          revisionId,
          author: "AI",
          date: expect.any(String),
        },
        verticalMergeOriginal: "continue",
      },
      _originalFormatting: { verticalAlign: "bottom" },
    });
    expect(structuredClone(splitTable.child(2).child(0).attrs)).toMatchObject({
      cellMarker: {
        kind: "merge",
        info: { revisionId },
        verticalMergeOriginal: "continue",
      },
      _originalFormatting: { verticalAlign: "center" },
    });

    if (revisionId === undefined) {
      throw new Error("expected a vertical split revision");
    }
    expect(acceptAIEditRevision(revisionId)(view.state, view.dispatch)).toBe(
      true,
    );
    expect(
      view.state.doc.child(0).child(1).child(0).attrs["cellMarker"],
    ).toBeNull();
    expect(
      view.state.doc.child(0).child(2).child(0).attrs["cellMarker"],
    ).toBeNull();
    expect(view.state.doc.child(0).child(1).child(0).textContent).toBe(
      "Second",
    );
    expect(view.state.doc.child(0).child(2).child(0).textContent).toBe("Third");

    const rejectingView = makeView(state);
    const rejectingResult = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view: rejectingView,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        { id: "split-cell", type: "splitTableCell", blockId: "tracked-split" },
      ],
      mode: "tracked-changes",
    });
    const rejectingRevisionId = rejectingResult.applied.at(0)?.revisionId;
    if (rejectingRevisionId === undefined) {
      throw new Error("expected a vertical split revision");
    }
    expect(
      rejectAIEditRevision(rejectingRevisionId)(
        rejectingView.state,
        rejectingView.dispatch,
      ),
    ).toBe(true);
    const restoredTable = rejectingView.state.doc.child(0);
    expect(restoredTable.child(0).child(0).attrs["rowspan"]).toBe(3);
    expect(restoredTable.child(1).childCount).toBe(0);
    expect(restoredTable.child(2).childCount).toBe(0);
    expect(
      restoredTable.child(0).child(0).attrs["_docxVMergeContinuationCells"],
    ).toEqual(continuationCells);
  });

  test("tracked splitting refuses to restore a stored continuation cell with gridSpan > 1", () => {
    // Regression guard: splitTrackedVerticalTableCell only ever restores a
    // single-column rectangle (the caller enforces
    // `rectangle.right - rectangle.left === 1`), so a restored continuation
    // cell must be colspan 1. `_docxVMergeContinuationCells` entries are
    // captured from a prior (possibly attacker-crafted) parse; a stored
    // gridSpan > 1 must be refused instead of silently widening the
    // restored cell across multiple columns.
    const continuationCells = [
      {
        type: "tableCell" as const,
        formatting: {
          vMerge: "continue" as const,
          gridSpan: 5,
        },
        content: [
          {
            _docxParagraphSourceBinding: { type: "authored" as const },
            type: "paragraph" as const,
            content: [
              {
                type: "run" as const,
                content: [{ type: "text" as const, text: "Wide" }],
              },
            ],
          },
        ],
      },
    ];
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node(
          "tableCell",
          {
            rowspan: 2,
            _originalFormatting: { vMerge: "restart" },
            _docxVMergeContinuationCells: continuationCells,
          },
          [
            schema.node("paragraph", { paraId: "wide-continuation-split" }, [
              schema.text("Content"),
            ]),
          ],
        ),
      ]),
      schema.node("tableRow"),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "split-cell",
          type: "splitTableCell",
          blockId: "wide-continuation-split",
        },
      ],
      mode: "tracked-changes",
    });

    expect(result.applied).toEqual([]);
    expect(result.skipped).toEqual([
      { id: "split-cell", reason: "unsupportedBlock" },
    ]);
    const untouchedTable = view.state.doc.child(0);
    expect(untouchedTable.child(0).child(0).attrs["rowspan"]).toBe(2);
    expect(untouchedTable.child(1).childCount).toBe(0);
  });

  test("tracked splitting rejects a horizontal span without mutation", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2 }, [
          schema.node("paragraph", { paraId: "tracked-horizontal-split" }, [
            schema.text("Content"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "split-cell",
          type: "splitTableCell",
          blockId: "tracked-horizontal-split",
        },
      ],
      mode: "tracked-changes",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "split-cell", reason: "unsupportedBlock" }],
    });
    expect(view.state.doc.eq(state.doc)).toBe(true);
  });

  test("applies cell text edits before splitting and maps through an earlier insertion", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2 }, [
          schema.node("paragraph", { paraId: "mapped-split" }, [
            schema.text("Before"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        { id: "split", type: "splitTableCell", blockId: "mapped-split" },
        {
          id: "replace",
          type: "replaceInBlock",
          blockId: "mapped-split",
          find: "Before",
          replace: "Changed",
        },
        {
          id: "insert-before",
          type: "insertBeforeBlock",
          blockId: "mapped-split",
          text: "Outside",
          tablePlacement: "besideTable",
        },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.child(0).textContent).toBe("Outside");
    const updatedRow = view.state.doc.child(1).child(0);
    expect(updatedRow.childCount).toBe(2);
    expect(updatedRow.child(0).textContent).toBe("Changed");
    expect(updatedRow.child(1).textContent).toBe("");
  });

  test("splits distinct cells once and rejects duplicate targets", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2 }, [
          schema.node("paragraph", { paraId: "split-left" }, [
            schema.text("A"),
          ]),
        ]),
        schema.node("tableCell", { colspan: 2 }, [
          schema.node("paragraph", { paraId: "split-right" }, [
            schema.text("B"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        { id: "left", type: "splitTableCell", blockId: "split-left" },
        { id: "left-again", type: "splitTableCell", blockId: "split-left" },
        { id: "right", type: "splitTableCell", blockId: "split-right" },
      ],
      mode: "direct",
    });

    expect(result.applied.map(({ id }) => id).toSorted()).toEqual([
      "left",
      "right",
    ]);
    expect(result.skipped).toEqual([
      { id: "left-again", reason: "noopOperation" },
    ]);
    expect(view.state.doc.child(0).child(0).childCount).toBe(4);
    expect(view.state.doc.child(0).child(0).textContent).toBe("AB");
  });

  test("splits the nearest cell when the anchor is inside a nested table", () => {
    const innerTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2 }, [
          schema.node("paragraph", { paraId: "inner-split" }, [
            schema.text("Inner"),
          ]),
        ]),
      ]),
    ]);
    const outerTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Outer")]),
          innerTable,
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [outerTable]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        { id: "split-inner", type: "splitTableCell", blockId: "inner-split" },
      ],
      mode: "direct",
    });

    expect(result.skipped).toEqual([]);
    const updatedOuterTable = view.state.doc.child(0);
    expect(updatedOuterTable.child(0).childCount).toBe(1);
    const updatedInnerTable = updatedOuterTable.child(0).child(0).child(1);
    expect(updatedInnerTable.child(0).childCount).toBe(2);
    expect(updatedInnerTable.textContent).toBe("Inner");
  });

  test("splits a cell, then merges what the split left, in listed order", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2 }, [
          schema.node("paragraph", { paraId: "shape-A" }, [schema.text("A")]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "shape-B" }, [schema.text("B")]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        { id: "split", type: "splitTableCell", blockId: "shape-A" },
        {
          id: "merge",
          type: "mergeTableCells",
          blockId: "shape-A",
          endBlockId: "shape-B",
        },
      ],
      mode: "direct",
    });

    expect(result.applied).toEqual([{ id: "split" }, { id: "merge" }]);
    expect(result.skipped).toEqual([]);
    const row = view.state.doc.child(0).child(0);
    expect(row.childCount).toBe(1);
    expect(row.child(0).attrs["colspan"]).toBe(3);
    expect(row.child(0).textContent).toBe("AB");
  });

  test("treats an unspanned split as a no-op in both modes", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "plain-cell" }, [
            schema.text("A"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });

    const directView = makeView(state);
    expect(
      applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view: directView,
        snapshot: createFolioAIEditSnapshot(state.doc),
        operations: [
          { id: "plain", type: "splitTableCell", blockId: "plain-cell" },
        ],
        mode: "direct",
      }),
    ).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "plain", reason: "noopOperation" }],
    });

    const trackedView = makeView(state);
    expect(
      applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view: trackedView,
        snapshot: createFolioAIEditSnapshot(state.doc),
        operations: [
          { id: "tracked", type: "splitTableCell", blockId: "plain-cell" },
        ],
        mode: "tracked-changes",
      }),
    ).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "tracked", reason: "noopOperation" }],
    });
  });

  test("table-row deletes create one structural revision in tracked-changes mode", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "tracked-delete" }, [
            schema.text("Cell"),
          ]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "untouched-row" }, [
            schema.text("Untouched"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        { id: "delete-row", type: "deleteTableRow", blockId: "tracked-delete" },
      ],
      mode: "tracked-changes",
    });

    expect(result.skipped).toEqual([]);
    expect(result.applied).toHaveLength(1);
    const revisionId = result.applied.at(0)?.revisionId;
    expect(typeof revisionId).toBe("number");
    expect(result.applied.at(0)?.revisionIds).toEqual([revisionId]);
    const liveTable = view.state.doc.child(0);
    expect(liveTable.childCount).toBe(2);
    expect(liveTable.child(0).attrs["trDel"]).toEqual({
      revisionId,
      author: "AI",
      date: expect.any(String),
    });
    expect(liveTable.child(1).attrs["trDel"]).toBeNull();
  });

  test("tracked row deletion refuses a row with a pending structural revision as pendingTableChange", () => {
    const table = schema.node("table", null, [
      schema.node(
        "tableRow",
        {
          trIns: {
            revisionId: 10,
            author: "Reviewer",
            date: "2026-07-16",
          },
        },
        [
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: "pending-row" }, [
              schema.text("Cell"),
            ]),
          ]),
        ],
      ),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        { id: "delete-row", type: "deleteTableRow", blockId: "pending-row" },
      ],
      mode: "tracked-changes",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [
        {
          id: "delete-row",
          reason: "pendingTableChange",
          message: "A row already carries a structural revision.",
        },
      ],
    });
    expect(view.state.doc).toEqual(state.doc);
  });

  test("accepting a tracked row deletion repairs a vertical span", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { colspan: 2, rowspan: 2 }, [
          schema.node("paragraph", { paraId: "tracked-span-origin" }, [
            schema.text("A"),
          ]),
        ]),
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "tracked-span-peer" }, [
            schema.text("B"),
          ]),
        ]),
      ]),
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "tracked-span-continuation" }, [
            schema.text("C"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "delete-row",
          type: "deleteTableRow",
          blockId: "tracked-span-origin",
        },
      ],
      mode: "tracked-changes",
    });
    const revisionId = result.applied.at(0)?.revisionId;
    if (revisionId === undefined) {
      throw new Error("expected a row deletion revision");
    }

    expect(acceptAIEditRevision(revisionId)(view.state, view.dispatch)).toBe(
      true,
    );
    const acceptedTable = view.state.doc.child(0);
    expect(acceptedTable.childCount).toBe(1);
    expect(acceptedTable.child(0).childCount).toBe(2);
    expect(acceptedTable.child(0).child(0).attrs["colspan"]).toBe(2);
    expect(acceptedTable.child(0).child(0).attrs["rowspan"]).toBe(1);
    expect(acceptedTable.textContent).toBe("AC");
  });

  test("table-row inserts create one structural revision in tracked-changes mode", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", { paraId: "tracked-cell" }, [
            schema.text("Cell"),
          ]),
        ]),
      ]),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const snapshot = createFolioAIEditSnapshot(state.doc);
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot,
      operations: [
        { id: "insert-row", type: "insertTableRow", blockId: "tracked-cell" },
      ],
      mode: "tracked-changes",
    });

    expect(result.skipped).toEqual([]);
    expect(result.applied).toHaveLength(1);
    const revisionId = result.applied.at(0)?.revisionId;
    expect(typeof revisionId).toBe("number");
    expect(result.applied.at(0)?.revisionIds).toEqual([revisionId]);
    const liveTable = view.state.doc.child(0);
    expect(liveTable.childCount).toBe(2);
    expect(liveTable.child(1).attrs["trIns"]).toEqual({
      revisionId,
      author: "AI",
      date: expect.any(String),
    });
  });

  // The row a span narrows has fewer cells than the table has columns: the
  // spanning cell above grows through it and keeps the first column. The nth
  // text fills the nth cell the row HAS, so a text past the last one has
  // nowhere to go — and is refused by name, never dropped from an operation
  // reported as applied.
  describe("a row inserted under a vertical span", () => {
    const spannedTable = () => {
      const cell = (text: string, attrs: Record<string, unknown> = {}) =>
        schema.node("tableCell", attrs, [
          schema.node("paragraph", null, [schema.text(text)]),
        ]);
      return schema.node("table", null, [
        schema.node("tableRow", null, [
          cell("spans down", { rowspan: 2 }),
          cell("b1"),
          schema.node("tableCell", null, [
            schema.node("paragraph", { paraId: "anchor-cell" }, [
              schema.text("c1"),
            ]),
          ]),
        ]),
        schema.node("tableRow", null, [cell("b2"), cell("c2")]),
      ]);
    };
    const insertRow = (cellTexts: string[], mode: FolioAIEditApplyMode) => {
      const state = EditorState.create({
        schema,
        doc: schema.node("doc", null, [spannedTable()]),
      });
      const view = makeView(state);
      const result = applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view,
        snapshot: createFolioAIEditSnapshot(state.doc),
        operations: [
          {
            id: "insert-row",
            type: "insertTableRow",
            blockId: "anchor-cell",
            cellTexts,
          },
        ],
        mode,
      });
      return { state, view, result };
    };

    test.each(["direct", "tracked-changes"] as const)(
      "takes as many texts as it has cells (%s)",
      (mode) => {
        const { view, result } = insertRow(["first", "second"], mode);

        expect(result.skipped).toEqual([]);
        const liveTable = view.state.doc.child(0);
        expect(liveTable.child(0).child(0).attrs["rowspan"]).toBe(3);
        const inserted = liveTable.child(1);
        expect(inserted.childCount).toBe(2);
        expect(inserted.child(0).textContent).toBe("first");
        expect(inserted.child(1).textContent).toBe("second");
      },
    );

    test.each(["direct", "tracked-changes"] as const)(
      "refuses a text it has no cell for, naming it (%s)",
      (mode) => {
        const { state, view, result } = insertRow(
          ["first", "second", "third"],
          mode,
        );

        expect(result.applied).toEqual([]);
        expect(result.skipped).toEqual([
          {
            id: "insert-row",
            reason: "payloadDoesNotFit",
            message: expect.stringContaining('cellTexts[2] "third"'),
          },
        ]);
        expect(view.state.doc).toEqual(state.doc);
      },
    );

    test("rejecting the tracked row shortens the span it grew", () => {
      const { state, view, result } = insertRow(
        ["first", "second"],
        "tracked-changes",
      );
      const revisionId = result.applied.at(0)?.revisionId;
      if (revisionId === undefined) {
        throw new Error("expected a row insertion revision");
      }

      expect(rejectAIEditRevision(revisionId)(view.state, view.dispatch)).toBe(
        true,
      );
      expect(view.state.doc.eq(state.doc)).toBe(true);
    });
  });

  test("tracked row insertion rejects a boundary crossed by a vertical span", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { rowspan: 2 }, [
          schema.node("paragraph", { paraId: "spanned-cell" }, [
            schema.text("Cell"),
          ]),
        ]),
      ]),
      schema.node("tableRow"),
    ]);
    const state = EditorState.create({
      schema,
      doc: schema.node("doc", null, [table]),
    });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        { id: "insert-row", type: "insertTableRow", blockId: "spanned-cell" },
      ],
      mode: "tracked-changes",
    });

    expect(result).toEqual({
      nextRevisionId: expect.any(Number),
      applied: [],
      skipped: [{ id: "insert-row", reason: "unsupportedBlock" }],
    });
    expect(view.state.doc).toEqual(state.doc);
  });
});

describe("deleteBlock over inline content that is not text", () => {
  // The deleted paragraph is followed by another: the paragraph that ENDS a
  // container keeps its mark, so a deletion there resolves to a blank line
  // rather than to the paragraph going, which is a different case.
  const deleteFirstBlock = (children: ReturnType<typeof schema.node>[]) => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { paraId: "gone" }, children),
      schema.node("paragraph", { paraId: "keep" }, [schema.text("kept")]),
    ]);
    const state = EditorState.create({ schema, doc });
    const view = makeView(state);
    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [{ id: "delete", type: "deleteBlock", blockId: "gone" }],
      mode: "tracked-changes",
    });
    expect(result.skipped).toEqual([]);
    return view;
  };

  // The deletion range is built from the block's clean TEXT, so an image
  // outside the words was left unmarked and accepting the deletion kept a
  // paragraph standing around it.
  test("takes an inline image with it", () => {
    const view = deleteFirstBlock([
      schema.text("words"),
      schema.node("image", { src: "data:," }),
    ]);

    acceptAllChanges()(view.state, view.dispatch);

    expect(view.state.doc.childCount).toBe(1);
    expect(view.state.doc.child(0).textContent).toBe("kept");
  });

  // A bookmark boundary is zero-width. Deleting the surrounding words did not
  // delete the bookmark itself, and leaving it must not keep the paragraph alive.
  test("resolves a tracked deletion of an OMML-only paragraph", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { paraId: "gone" }, [
        schema.node("math", {
          display: "block",
          ommlXml:
            "<m:oMathPara><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>",
          plainText: "x",
        }),
      ]),
      schema.node("paragraph", { paraId: "keep" }, [schema.text("kept")]),
    ]);
    const state = EditorState.create({ schema, doc });
    const view = makeView(state);

    const applyDeletion = (targetView: ReturnType<typeof makeView>) =>
      applyFolioAIEditOperations({
        undefinedReferences: "refuse",
        view: targetView,
        snapshot: createFolioAIEditSnapshot(state.doc),
        operations: [{ id: "delete", type: "deleteBlock", blockId: "gone" }],
        mode: "tracked-changes",
      });

    const result = applyDeletion(view);
    expect(result.applied).toHaveLength(1);
    const pendingMath = view.state.doc.firstChild?.firstChild;
    expect(pendingMath?.type.name).toBe("math");
    expect(
      pendingMath?.marks.some(({ type }) => type.name === "deletion"),
    ).toBe(true);

    const accepting = makeView(view.state);
    acceptAllChanges()(accepting.state, accepting.dispatch);
    expect(accepting.state.doc.textContent).toBe("kept");

    const rejecting = makeView(view.state);
    rejectAllChanges()(rejecting.state, rejecting.dispatch);
    expect(rejecting.state.doc).toEqual(doc);
  });

  test("leaves a bookmark boundary unmarked and still removes the paragraph", () => {
    const view = deleteFirstBlock([
      schema.node("bookmarkBoundary", { type: "start", id: 0, name: "_Ref0" }),
      schema.text("words"),
    ]);

    let markedAnchors = 0;
    view.state.doc.descendants((node) => {
      if (node.type.name === "bookmarkBoundary" && node.marks.length > 0) {
        markedAnchors += 1;
      }
    });
    expect(markedAnchors).toBe(0);

    acceptAllChanges()(view.state, view.dispatch);

    expect(view.state.doc.childCount).toBe(1);
    expect(view.state.doc.child(0).textContent).toBe("kept");
  });

  test("preserves a pre-existing revision on an anchor outside the operation", () => {
    const insertion = schema.marks["insertion"]!;
    const existingRevision = insertion.create({
      revisionId: 1,
      author: "Alice",
      date: "2026-05-01",
    });
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { paraId: "anchor" }, [
        schema.node(
          "bookmarkBoundary",
          { type: "start", id: 0, name: "_Ref0" },
          null,
          [existingRevision],
        ),
        schema.text("kept"),
      ]),
      schema.node("paragraph", { paraId: "target" }, schema.text("target")),
    ]);
    const state = EditorState.create({ schema, doc });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [
        {
          id: "insert",
          type: "insertAfterBlock",
          blockId: "target",
          text: "new",
        },
      ],
      mode: "tracked-changes",
    });

    expect(result.skipped).toEqual([]);
    expect(view.state.doc.child(0).child(0)?.marks).toEqual([existingRevision]);
  });

  test("reports only the paragraph-mark revision for an empty block", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { paraId: "gone" }),
      schema.node("paragraph", { paraId: "keep" }, schema.text("kept")),
    ]);
    const state = EditorState.create({ schema, doc });
    const view = makeView(state);

    const result = applyFolioAIEditOperations({
      undefinedReferences: "refuse",
      view,
      snapshot: createFolioAIEditSnapshot(state.doc),
      operations: [{ id: "delete", type: "deleteBlock", blockId: "gone" }],
      mode: "tracked-changes",
    });

    const paragraphRevisionId =
      view.state.doc.child(0).attrs["pPrMark"]?.info.id;
    expect(result.applied.at(0)?.revisionIds).toEqual([paragraphRevisionId]);
  });
});
