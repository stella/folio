import { describe, expect, test } from "bun:test";

import {
  applyDocumentOp,
  applyDocumentOps,
  compileEditorIntent,
  createSequencer,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentBatch,
  OP_STORIES,
} from "@stll/docx-core/ops";

import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import type { Document, ParagraphContent, TableRow } from "../types/document";
import { FolioDocxReviewer } from "./headless";

const textRun = (text: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text }],
});

const cell = (paraId: string, content: ParagraphContent[]) => ({
  type: "tableCell" as const,
  content: [{ type: "paragraph" as const, paraId, content }],
});

const tableDoc = (
  rows: TableRow[],
  comments: NonNullable<Document["package"]["document"]["comments"]>,
): Document => ({
  package: {
    readerCaptures: {},
    document: {
      content: [
        { type: "table", rows },
        {
          type: "paragraph",
          paraId: "00000099",
          content: [textRun("After")],
        },
      ],
      finalSectionProperties: { pageWidth: 12240, pageHeight: 15840 },
      comments,
    },
  },
  warnings: [],
});

const commentEntry = (
  id: number,
  paraId: string,
  text: string,
  extra?: { parentId?: number; done?: boolean },
) => ({
  id,
  author: extra?.parentId === undefined ? "Alice" : "Bob",
  done: extra?.done ?? false,
  ...(extra?.parentId === undefined
    ? { anchorKind: "range" as const }
    : { parentId: extra.parentId }),
  content: [{ type: "paragraph" as const, paraId, content: [textRun(text)] }],
});

const open = (buf: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(buf.slice(0), {
    author: "Alice",
    session: "canonical",
  });

const applyOp = (
  reviewer: FolioDocxReviewer,
  operations: Parameters<
    FolioDocxReviewer["applyDocumentOperations"]
  >[0]["operations"],
  mode: "direct" | "tracked-changes",
) =>
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      operations,
      mode,
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );

describe("table row and column deletion comment retirement", () => {
  test("direct row deletion retires a thread with replies and resolved state, while keeping a spanning comment, and Undo/Redo/Undo restores everything", async () => {
    const doc = tableDoc(
      [
        {
          type: "tableRow",
          cells: [
            cell("00000001", [
              { type: "commentRangeStart", id: 20 },
              textRun("Header"),
            ]),
            cell("00000002", [textRun("Value")]),
          ],
        },
        {
          type: "tableRow",
          cells: [
            cell("00000003", [
              { type: "commentRangeStart", id: 10 },
              textRun("Row text"),
              { type: "commentRangeEnd", id: 10 },
              { type: "commentReference", id: 10 },
            ]),
            cell("00000004", [
              textRun("Still spanning"),
              { type: "commentRangeEnd", id: 20 },
              { type: "commentReference", id: 20 },
            ]),
          ],
        },
      ],
      [
        commentEntry(10, "00000010", "Row-only root", { done: true }),
        commentEntry(11, "00000011", "Row-only reply", { parentId: 10 }),
        commentEntry(20, "00000020", "Spans header and row"),
      ],
    );

    const beforeComments = structuredClone(doc.package.document.comments);
    const compiled = compileEditorIntent(doc, {
      intent: {
        type: "tableRow",
        operation: {
          type: DOCUMENT_OP_TYPES.DELETE_ROW,
          story: OP_STORIES.MAIN,
          blockId: "00000003",
        },
      },
      mode: { type: "editing" },
    }).unwrap();

    // Planning emits an explicit DELETE_COMMENT for the exhausted thread only.
    expect(compiled.ops.map(({ type }) => type)).toEqual([
      DOCUMENT_OP_TYPES.DELETE_ROW,
      DOCUMENT_OP_TYPES.DELETE_COMMENT,
    ]);

    const afterDelete = applyDocumentOps(doc, compiled.ops).unwrap();
    expect(
      afterDelete.document.package.document.comments?.map(({ id }) => id),
    ).toEqual([20]);

    // Undo -> Redo -> Undo restores row, root comment, reply, and done state.
    const afterUndo1 = applyDocumentOps(
      afterDelete.document,
      afterDelete.inverse,
    ).unwrap();
    expect(afterUndo1.document.package.document.comments).toEqual(
      beforeComments,
    );
    const afterRedo = applyDocumentOps(
      afterUndo1.document,
      compiled.ops,
    ).unwrap();
    expect(
      afterRedo.document.package.document.comments?.map(({ id }) => id),
    ).toEqual([20]);
    const afterUndo2 = applyDocumentOps(
      afterRedo.document,
      afterRedo.inverse,
    ).unwrap();
    expect(afterUndo2.document.package.document.comments).toEqual(
      beforeComments,
    );

    // Headless getComments() and saved file agree before and after save+reopen.
    const buf = await createDocx(doc);
    const rev = await open(buf);
    const res = applyOp(
      rev,
      [{ id: "dr", type: "deleteTableRow", blockId: "00000003" }],
      "direct",
    );
    expect(res.skipped).toEqual([]);
    expect(rev.getComments().map(({ id }) => id)).toEqual([20]);
    const saved = await rev.toBuffer();
    const reopened = await open(saved);
    expect(reopened.getComments().map(({ id }) => id)).toEqual([20]);
    const parsed = await parseDocx(saved.slice(0));
    expect(parsed.package.document.comments?.map(({ id }) => id)).toEqual([20]);
  });

  test("taking back an own pending inserted row or column retires its comment cleanly across save and reopen", async () => {
    const base = await createDocx({
      package: {
        readerCaptures: {},
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [textRun("Intro")],
            },
          ],
          finalSectionProperties: { pageWidth: 12240, pageHeight: 15840 },
        },
      },
      warnings: [],
    });

    // 1. Retracting an own pending row (insertTable in tracked-changes -> comment -> deleteTableRow).
    const revRow = await open(base);
    applyOp(
      revRow,
      [
        {
          id: "t1",
          type: "insertTable",
          blockId: "00000001",
          rows: [
            ["Term", "Value"],
            ["Period", "12 months"],
          ],
        },
      ],
      "tracked-changes",
    );
    const periodBlock = revRow
      .snapshot()
      .blocks.find((b) => b.text.includes("Period"));
    expect(periodBlock).toBeDefined();
    if (periodBlock === undefined) return;
    applyOp(
      revRow,
      [
        {
          id: "c1",
          type: "commentOnBlock",
          blockId: periodBlock.id,
          comment: { text: "Row note" },
        },
      ],
      "tracked-changes",
    );
    const delRow = applyOp(
      revRow,
      [{ id: "dr1", type: "deleteTableRow", blockId: periodBlock.id }],
      "tracked-changes",
    );
    expect(delRow.skipped).toEqual([]);
    expect(revRow.getComments()).toEqual([]);
    revRow.acceptAll();
    const savedRow = await revRow.toBuffer();
    expect((await open(savedRow)).getComments()).toEqual([]);

    // 2. Column deletion already refuses removing a column holding a comment (no orphan gap).
    const colDoc = tableDoc(
      [
        {
          type: "tableRow",
          cells: [
            cell("00000001", [textRun("Keep")]),
            cell("00000002", [
              { type: "commentRangeStart", id: 30 },
              textRun("Drop"),
              { type: "commentRangeEnd", id: 30 },
              { type: "commentReference", id: 30 },
            ]),
          ],
        },
      ],
      [commentEntry(30, "00000030", "Column note")],
    );
    const colResult = compileEditorIntent(colDoc, {
      intent: {
        type: "table",
        operation: {
          type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
          story: OP_STORIES.MAIN,
          blockId: "00000001",
          column: 1,
        },
      },
      mode: { type: "editing" },
    });
    expect(colResult.isErr()).toBe(true);
    if (colResult.isErr()) {
      expect(colResult.error.reason).toBe("dependentRecords");
    }
  });

  test("retires comments anchored inside a nested table in a deleted row", () => {
    const doc = tableDoc(
      [
        {
          type: "tableRow",
          cells: [cell("00000001", [textRun("Keep")])],
        },
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              content: [
                {
                  type: "table",
                  rows: [
                    {
                      type: "tableRow",
                      cells: [
                        cell("00000002", [
                          { type: "commentRangeStart", id: 40 },
                          textRun("Nested"),
                          { type: "commentRangeEnd", id: 40 },
                          { type: "commentReference", id: 40 },
                        ]),
                      ],
                    },
                  ],
                },
                {
                  type: "paragraph",
                  paraId: "00000003",
                  content: [textRun("Outer")],
                },
              ],
            },
          ],
        },
      ],
      [commentEntry(40, "00000040", "Nested table note")],
    );
    const compiled = compileEditorIntent(doc, {
      intent: {
        type: "tableRow",
        operation: {
          type: DOCUMENT_OP_TYPES.DELETE_ROW,
          story: OP_STORIES.MAIN,
          blockId: "00000003",
        },
      },
      mode: { type: "editing" },
    }).unwrap();
    expect(compiled.ops.map(({ type }) => type)).toEqual([
      DOCUMENT_OP_TYPES.DELETE_ROW,
      DOCUMENT_OP_TYPES.DELETE_COMMENT,
    ]);
    const applied = applyDocumentOps(doc, compiled.ops).unwrap();
    expect(applied.document.package.document.comments ?? []).toEqual([]);
  });

  test("shared room: concurrent reply and row deletion match table deletion in both orders", () => {
    const runRoom = (
      kind: "row" | "table",
      order: "replyFirst" | "deleteFirst",
    ) => {
      const base = tableDoc(
        [
          {
            type: "tableRow",
            cells: [cell("00000001", [textRun("H")])],
          },
          {
            type: "tableRow",
            cells: [
              cell("00000002", [
                { type: "commentRangeStart", id: 10 },
                textRun("Period"),
                { type: "commentRangeEnd", id: 10 },
                { type: "commentReference", id: 10 },
              ]),
            ],
          },
        ],
        [commentEntry(10, "00000010", "Root")],
      );
      const seq = createSequencer(base);
      seq.grantIdLease("c1").unwrap();
      const leaseC2 = seq.grantIdLease("c2").unwrap();
      const cid = leaseC2.blocks.find((b) => b.kind === "comment")?.start;
      const pidNum = leaseC2.blocks.find((b) => b.kind === "paragraph")?.start;
      if (cid === undefined || pidNum === undefined)
        throw new Error("Expected comment and paragraph lease blocks.");
      const pid = pidNum.toString(16).padStart(8, "0").toUpperCase();
      const delIntent =
        kind === "row"
          ? ({
              type: "tableRow",
              operation: {
                type: DOCUMENT_OP_TYPES.DELETE_ROW,
                story: OP_STORIES.MAIN,
                blockId: "00000002",
              },
            } as const)
          : ({
              type: "tableBlock",
              operation: {
                type: DOCUMENT_OP_TYPES.DELETE_TABLE,
                story: OP_STORIES.MAIN,
                blockId: "00000002",
              },
            } as const);
      const delOps = compileEditorIntent(base, {
        intent: delIntent,
        mode: { type: "editing" },
      }).unwrap().ops;
      const replyOps = [
        {
          type: DOCUMENT_OP_TYPES.CREATE_COMMENT,
          comment: {
            id: cid,
            author: "Bob",
            content: [
              {
                type: "paragraph" as const,
                paraId: pid,
                content: [textRun("Reply")],
              },
            ],
          },
          anchor: { kind: "reply" as const, parentId: 10 },
        },
      ];
      const bDel: DocumentBatch = {
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId: "b1",
        actor: "c1",
        baseRev: 0,
        ops: [...delOps],
      };
      const bReply: DocumentBatch = {
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId: "b2",
        actor: "c2",
        baseRev: 0,
        ops: replyOps,
      };
      const [first, second] =
        order === "replyFirst" ? [bReply, bDel] : [bDel, bReply];
      const r1 = seq.submit(first);
      const r2 = seq.submit(second);
      return {
        r1: r1.type,
        r2: r2.type === "reject" ? r2.reason.reason : r2.type,
        comments:
          seq.document.package.document.comments?.map(({ id }) => id) ?? [],
      };
    };

    expect(runRoom("row", "replyFirst")).toEqual(
      runRoom("table", "replyFirst"),
    );
    expect(runRoom("row", "deleteFirst")).toEqual(
      runRoom("table", "deleteFirst"),
    );
  });

  test("old and new journals replay, undo, and redo cleanly without losing comments", () => {
    const base = tableDoc(
      [
        {
          type: "tableRow",
          cells: [cell("00000001", [textRun("H")])],
        },
        {
          type: "tableRow",
          cells: [
            cell("00000002", [
              { type: "commentRangeStart", id: 10 },
              textRun("Period"),
              { type: "commentRangeEnd", id: 10 },
              { type: "commentReference", id: 10 },
            ]),
          ],
        },
      ],
      [commentEntry(10, "00000010", "Root")],
    );

    // Old journal: recorded only [DELETE_ROW] forward and [SET_TABLE_ROWS] inverse.
    const oldForward = {
      type: DOCUMENT_OP_TYPES.DELETE_ROW,
      story: OP_STORIES.MAIN,
      blockId: "00000002",
    } as const;
    const oldApplied = applyDocumentOp(base, oldForward).unwrap();
    // apply.ts is untouched, so old journal forward leaves comment 10 untouched
    // and old journal Undo restores the row with comment 10 intact.
    expect(
      oldApplied.document.package.document.comments?.map(({ id }) => id),
    ).toEqual([10]);
    const oldUndone = applyDocumentOps(
      oldApplied.document,
      oldApplied.inverse,
    ).unwrap();
    expect(
      oldUndone.document.package.document.comments?.map(({ id }) => id),
    ).toEqual([10]);
    const oldRedone = applyDocumentOp(oldUndone.document, oldForward).unwrap();
    expect(
      oldRedone.document.package.document.comments?.map(({ id }) => id),
    ).toEqual([10]);

    // New journal: records [DELETE_ROW, DELETE_COMMENT] and full inverse.
    const newCompiled = compileEditorIntent(base, {
      intent: { type: "tableRow", operation: oldForward },
      mode: { type: "editing" },
    }).unwrap();
    const newApplied = applyDocumentOps(base, newCompiled.ops).unwrap();
    expect(newApplied.document.package.document.comments ?? []).toEqual([]);
    const newUndone = applyDocumentOps(
      newApplied.document,
      newApplied.inverse,
    ).unwrap();
    expect(
      newUndone.document.package.document.comments?.map(({ id }) => id),
    ).toEqual([10]);
    const newRedone = applyDocumentOps(
      newUndone.document,
      newCompiled.ops,
    ).unwrap();
    expect(newRedone.document.package.document.comments ?? []).toEqual([]);
  });
});
