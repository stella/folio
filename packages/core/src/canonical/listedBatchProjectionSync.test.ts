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
  rows: [{ cells: [{ content: [para(paraId, "Cell")] }] }],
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

  test("invalid final projection refuses the whole batch with nothing committed even when intermediate drafts skip validation", async () => {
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
      // Intermediate drafts did not call validation; only the final staging did.
      expect(validationCalls).toBe(1);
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
});
