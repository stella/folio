/**
 * Verifies that listed-order batches never resolve against a stale projection
 * when an earlier operation mutates a paragraph separated from a later
 * operation by a run of pending deletions or tables.
 */
import { describe, expect, spyOn, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { createDocx } from "../docx/rezip";
import * as pmValidation from "../prosemirror/validation";
import type { Document, Paragraph, Table } from "../types/document";

const para = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const table = (paraId: string): Table => ({
  type: "table",
  rows: [
    {
      type: "tableRow",
      cells: [{ type: "tableCell", content: [para(paraId, "Cell")] }],
    },
  ],
});

describe("listed-order projection freshness across long pending-deletion runs", () => {
  test("operation after a run of pending deletions sees an earlier deletion in the same batch", async () => {
    // [Table, B, C1, C2, D, Table2, E]
    const doc: Document = {
      package: {
        document: {
          content: [
            table("000000E1"),
            para("0000000B", "Bravo"),
            para("000000C1", "Charlie one"),
            para("000000C2", "Charlie two"),
            para("0000000D", "Delta"),
            table("000000E2"),
            para("0000000E", "Echo"),
          ],
        },
      },
    };
    const bytes = await createDocx(doc);

    // Pre-mark C1 and C2 as pending deletions in the snapshot.
    const setup = async () => {
      const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        author: "Reviewer",
        session: "canonical",
      });
      const r1 = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "tracked-changes",
          operations: [
            { id: "pre1", type: "deleteBlock", blockId: "000000C1" },
            { id: "pre2", type: "deleteBlock", blockId: "000000C2" },
          ],
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );
      expect(r1.skipped).toEqual([]);
      return reviewer;
    };

    const batchReviewer = await setup();
    const batchResult = batchReviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [
          { id: "op0", type: "deleteBlock", blockId: "0000000B" },
          { id: "op1", type: "deleteBlock", blockId: "0000000D" },
        ],
      },
      { snapshot: batchReviewer.snapshot(), undefinedReferences: "refuse" },
    );

    const singleReviewer = await setup();
    const s0 = singleReviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [{ id: "op0", type: "deleteBlock", blockId: "0000000B" }],
      },
      { snapshot: singleReviewer.snapshot(), undefinedReferences: "refuse" },
    );
    const s1 = singleReviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [{ id: "op1", type: "deleteBlock", blockId: "0000000D" }],
      },
      { snapshot: singleReviewer.snapshot(), undefinedReferences: "refuse" },
    );

    expect(
      batchResult.skipped.map(({ id, reason }) => ({ id, reason })),
    ).toEqual(
      [...s0.skipped, ...s1.skipped].map(({ id, reason }) => ({ id, reason })),
    );
    expect(
      batchReviewer
        .getChanges({ type: "paragraphMarkDeleted" })
        .map((c) => c.blockId),
    ).toEqual(
      singleReviewer
        .getChanges({ type: "paragraphMarkDeleted" })
        .map((c) => c.blockId),
    );
  });

  test("delete Q after a table then insertTable after Q places the new table right after the existing table", async () => {
    const doc: Document = {
      package: {
        document: {
          content: [
            para("0000000A", "Alpha"),
            table("000000E1"),
            para("0000000B", "Bravo"),
            para("0000000C", "Charlie"),
          ],
        },
      },
    };
    const bytes = await createDocx(doc);
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
      author: "Reviewer",
      session: "canonical",
    });
    const res = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          { id: "op0", type: "deleteBlock", blockId: "0000000B" },
          {
            id: "op1",
            type: "insertTable",
            blockId: "0000000B",
            position: "after",
            rows: [["NewCell"]],
          },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(res.skipped).toEqual([]);
    expect(res.applied.map((a) => a.id)).toEqual(["op0", "op1"]);
    const texts = reviewer.getContent().map((b) => b.text);
    // Alpha, original table ("Cell"), inserted table ("NewCell"), Charlie.
    expect(texts).toEqual(["Alpha", "Cell", "NewCell", "Charlie"]);
  });

  test("a projection no operation leaves valid refuses each of them, and drafts skip validation", async () => {
    const doc: Document = {
      package: {
        document: {
          content: [
            para("0000000A", "Alpha"),
            para("0000000B", "Bravo"),
            para("0000000C", "Charlie"),
          ],
        },
      },
    };
    const bytes = await createDocx(doc);
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
      author: "Reviewer",
      session: "canonical",
    });
    const beforeBlocks = reviewer.snapshot().blocks.map((b) => b.text);
    let validationCalls = 0;
    const validationSpy = spyOn(
      pmValidation,
      "assertValidProseMirrorDocumentKeeping",
    ).mockImplementation(() => {
      validationCalls += 1;
      throw new Error("Simulated invalid final ProseMirror document");
    });
    try {
      const result = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "direct",
          operations: [
            {
              id: "op1",
              type: "replaceBlock",
              blockId: "0000000A",
              text: "A2",
            },
            {
              id: "op2",
              type: "replaceBlock",
              blockId: "0000000B",
              text: "B2",
            },
            {
              id: "op3",
              type: "replaceBlock",
              blockId: "0000000C",
              text: "C2",
            },
          ],
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );
      // Drafts did not call validation: the batch did once, and then each
      // operation did, as a call of its own does.
      expect(validationCalls).toBe(4);
      expect(result.applied).toEqual([]);
      expect(result.skipped).toHaveLength(3);
      // Nothing was committed.
      expect(reviewer.snapshot().blocks.map((b) => b.text)).toEqual(
        beforeBlocks,
      );
    } finally {
      validationSpy.mockRestore();
    }
  });

  test("listed-order deleteNote renumbers later note references across one batch", async () => {
    const doc: Document = {
      package: {
        footnotes: [
          {
            type: "footnote",
            id: 1,
            content: [para("0000F001", "First footnote")],
          },
          {
            type: "footnote",
            id: 2,
            content: [para("0000F002", "Second footnote")],
          },
        ],
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "0000000A",
              content: [
                { type: "run", content: [{ type: "text", text: "Alpha" }] },
                { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
              ],
            },
            {
              type: "paragraph",
              paraId: "0000000B",
              content: [
                { type: "run", content: [{ type: "text", text: "Bravo" }] },
                { type: "run", content: [{ type: "footnoteRef", id: 2 }] },
              ],
            },
          ],
        },
      },
    };
    const bytes = await createDocx(doc);
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
      author: "Reviewer",
      session: "canonical",
    });
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          { id: "n1", type: "deleteNote", blockId: "0000000A", marker: "[^1]" },
          { id: "n2", type: "deleteNote", blockId: "0000000B", marker: "[^2]" },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(result.skipped).toEqual([]);
    expect(result.applied.map((a) => a.id)).toEqual(["n1", "n2"]);
    expect(reviewer.snapshot().blocks.map((b) => b.text)).toEqual([
      "Alpha",
      "Bravo",
    ]);
  });

  test("listed-order replaceInBlock and quoted commentOnBlock follow moved offsets without re-searching", async () => {
    const doc: Document = {
      package: {
        document: {
          content: [para("0000000A", "Alpha beta gamma delta")],
        },
      },
    };
    const bytes = await createDocx(doc);
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
      author: "Reviewer",
      session: "canonical",
    });
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          {
            id: "r1",
            type: "replaceInBlock",
            blockId: "0000000A",
            find: "Alpha",
            replace: "delta Alpha",
          },
          {
            id: "r2",
            type: "replaceInBlock",
            blockId: "0000000A",
            find: "delta",
            replace: "omega",
          },
          {
            id: "c1",
            type: "commentOnBlock",
            blockId: "0000000A",
            quote: "gamma",
            comment: { text: "Check gamma" },
          },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(result.skipped).toEqual([]);
    expect(result.applied.map((a) => a.id)).toEqual(["r1", "r2", "c1"]);
    // r2 bound to the original trailing "delta" even though r1 inserted a new "delta" earlier.
    expect(reviewer.snapshot().blocks.map((b) => b.text)).toEqual([
      "delta Alpha beta gamma omega",
    ]);
  });

  test("literal [^1] prose still refuses a later range op when an earlier tracked edit changes inside it", async () => {
    const doc: Document = {
      package: {
        document: {
          content: [para("0000000A", "See literal [^1] clause here")],
        },
      },
    };
    const bytes = await createDocx(doc);
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
      author: "Reviewer",
      session: "canonical",
    });
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [
          {
            id: "r1",
            type: "replaceInBlock",
            blockId: "0000000A",
            find: "1",
            replace: "2",
          },
          {
            id: "r2",
            type: "replaceInBlock",
            blockId: "0000000A",
            find: "[^1]",
            replace: "[^9]",
          },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(result.applied.map((a) => a.id)).toEqual(["r1"]);
    expect(result.skipped.map(({ id, reason }) => ({ id, reason }))).toEqual([
      { id: "r2", reason: "removedContent" },
    ]);
  });
});
