import { describe, expect, spyOn, test } from "bun:test";

import { expectBatchEqualsReplay } from "../../../../test/consumer-scenarios/support/batch-equals-replay";
import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import * as canonicalListRendering from "./canonicalListRendering";

const buildTableDoc = async () =>
  createDocx(
    fromMarkdown(
      [
        "Intro.",
        "",
        "| A1 | B1 | C1 |",
        "| --- | --- | --- |",
        "| A2 | B2 | C2 |",
        "| A3 | B3 | C3 |",
        "",
        "Outro.",
      ].join("\n"),
    ),
  );

describe("listed-order table operations (batch contract 3.4)", () => {
  test("deleting the row that held the naming paragraph leaves the table addressable for deleteTable", async () => {
    const bytes = await buildTableDoc();
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    const a1 = reviewer.snapshot().blocks.find((b) => b.text === "A1")!;
    const operations: FolioDocumentOperation[] = [
      { id: "del-row", type: "deleteTableRow", blockId: a1.id },
      { id: "del-tbl", type: "deleteTable", blockId: a1.id },
    ];
    for (const mode of ["direct", "tracked-changes"] as const) {
      await expectBatchEqualsReplay({ bytes, mode, operations });
    }
  });

  test("row insertion gaps stay in listed order and land in deletion holes", async () => {
    const bytes = await buildTableDoc();
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    const a1 = reviewer.snapshot().blocks.find((b) => b.text === "A1")!;
    const a2 = reviewer.snapshot().blocks.find((b) => b.text === "A2")!;
    const operations: FolioDocumentOperation[] = [
      {
        id: "ins-r1",
        type: "insertTableRow",
        blockId: a1.id,
        position: "after",
        cellTexts: ["X1", "X2", "X3"],
      },
      {
        id: "ins-r2",
        type: "insertTableRow",
        blockId: a1.id,
        position: "after",
        cellTexts: ["Y1", "Y2", "Y3"],
      },
      { id: "del-r2", type: "deleteTableRow", blockId: a2.id },
      {
        id: "ins-in-hole",
        type: "insertTableRow",
        blockId: a2.id,
        position: "before",
        cellTexts: ["Z1", "Z2", "Z3"],
      },
    ];
    for (const mode of ["direct", "tracked-changes"] as const) {
      await expectBatchEqualsReplay({ bytes, mode, operations });
    }
  });

  test("column insertions and deletions shift snapshot grid indices in listed order", async () => {
    const bytes = await buildTableDoc();
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    const a1 = reviewer.snapshot().blocks.find((b) => b.text === "A1")!;
    const b1 = reviewer.snapshot().blocks.find((b) => b.text === "B1")!;
    const c1 = reviewer.snapshot().blocks.find((b) => b.text === "C1")!;
    const operations: FolioDocumentOperation[] = [
      {
        id: "ins-col-1",
        type: "insertTableColumn",
        blockId: a1.id,
        position: "after",
        cellTexts: ["N1", "N2", "N3"],
      },
      {
        id: "ins-col-2",
        type: "insertTableColumn",
        blockId: a1.id,
        position: "after",
        cellTexts: ["M1", "M2", "M3"],
      },
      { id: "del-col-b", type: "deleteTableColumn", blockId: b1.id },
      { id: "del-col-c", type: "deleteTableColumn", blockId: c1.id },
    ];
    for (const mode of ["direct", "tracked-changes"] as const) {
      await expectBatchEqualsReplay({ bytes, mode, operations });
    }
  });

  test("mergeTableCells, splitTableCell, and live payloadDoesNotFit match single-call replay", async () => {
    const bytes = await buildTableDoc();
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    const a1 = reviewer.snapshot().blocks.find((b) => b.text === "A1")!;
    const b1 = reviewer.snapshot().blocks.find((b) => b.text === "B1")!;
    const a2 = reviewer.snapshot().blocks.find((b) => b.text === "A2")!;
    const operations: FolioDocumentOperation[] = [
      {
        id: "merge",
        type: "mergeTableCells",
        blockId: a1.id,
        endBlockId: b1.id,
      },
      {
        id: "row-overflow",
        type: "insertTableRow",
        blockId: a1.id,
        position: "after",
        // Row 0 now has only 2 physical cells (merged A1+B1, and C1), so 3
        // texts must fail with payloadDoesNotFit against the live grid.
        cellTexts: ["Too", "Many", "Cells"],
      },
      { id: "split", type: "splitTableCell", blockId: a1.id },
      {
        id: "row-fits",
        type: "insertTableRow",
        blockId: a2.id,
        position: "after",
        cellTexts: ["Fits", "All", "Three"],
      },
    ];
    for (const mode of ["direct", "tracked-changes"] as const) {
      await expectBatchEqualsReplay({ bytes, mode, operations });
    }
  });
});

describe("listed-order list normalization work and empty-batch alignment", () => {
  test("non-list edits on a numbered document do not call normalizeListDraft per operation", async () => {
    const lines = [
      "1. First item.",
      "2. Second item.",
      "3. Third item.",
      "",
      ...Array.from({ length: 40 }, (_, i) => `Plain clause ${String(i)}.`),
    ];
    const bytes = await createDocx(fromMarkdown(lines.join("\n\n")));
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    const snap = reviewer.snapshot();
    const plain = snap.blocks.filter((b) => b.text.startsWith("Plain clause"));
    const operations: FolioDocumentOperation[] = plain
      .slice(0, 20)
      .map((block, index) => ({
        id: `edit-${String(index)}`,
        type: "replaceBlock",
        blockId: block.id,
        text: `Updated clause ${String(index)}.`,
      }));

    const spy = spyOn(
      canonicalListRendering,
      "normalizeCanonicalListRendering",
    );
    try {
      const result = reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "direct",
          operations,
        },
        { snapshot: snap, undefinedReferences: "refuse" },
      );
      expect(result.applied).toHaveLength(20);
      // Only the final commit-time normalization in `stage()` runs (1 call
      // total, 0 intermediate per-operation calls).
      expect(spy).toHaveBeenCalledTimes(1);
    } finally {
      spy.mockRestore();
    }
  });

  test("a no-op operation between two list operations preserves normalization alignment", async () => {
    const bytes = await createDocx(fromMarkdown("First.\n\nSecond.\n\nThird."));
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    const [b0, b1, b2] = reviewer.snapshot().blocks;
    const operations: FolioDocumentOperation[] = [
      {
        id: "list-1",
        type: "insertAfterBlock",
        blockId: b0!.id,
        text: "Item one",
        numbering: { kind: "newList", format: "numbered", level: 0 },
      },
      // No-op: sets the exact text the paragraph already has.
      {
        id: "noop-mid",
        type: "replaceBlock",
        blockId: b1!.id,
        text: b1!.text,
      },
      {
        id: "list-2",
        type: "insertAfterBlock",
        blockId: b2!.id,
        text: "Item two",
        numbering: { kind: "newList", format: "bullet", level: 0 },
      },
    ];
    for (const mode of ["direct", "tracked-changes"] as const) {
      await expectBatchEqualsReplay({ bytes, mode, operations });
    }
  });
});
