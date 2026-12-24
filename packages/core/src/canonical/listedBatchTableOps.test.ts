import { describe, expect, spyOn, test } from "bun:test";

import { expectBatchEqualsReplay } from "../../../../test/consumer-scenarios/support/batch-equals-replay";
import {
  buildTableDocx,
  type TableSpec,
} from "../__tests__/tableOperationDocument";
import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { Table } from "../types/document";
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

describe("listed-order table operations (the batch rule for tables)", () => {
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

  test("a block beside a table stays beside it when the paragraph naming it goes", async () => {
    const bytes = await buildTableDoc();
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    const blockId = reviewer.snapshot().blocks.find((b) => b.text === "A1")!.id;
    const removals: FolioDocumentOperation[] = [
      { id: "remove", type: "deleteTableColumn", blockId },
      { id: "remove", type: "deleteTableRow", blockId },
      { id: "remove", type: "deleteTable", blockId },
    ];
    const insertions: FolioDocumentOperation[] = [
      {
        id: "put",
        type: "insertBeforeBlock",
        blockId,
        text: "Put",
        tablePlacement: "besideTable",
      },
      {
        id: "put",
        type: "insertAfterBlock",
        blockId,
        text: "Put",
        tablePlacement: "besideTable",
      },
      { id: "put", type: "insertTable", blockId, rows: [["Put"]] },
    ];
    for (const mode of ["direct", "tracked-changes"] as const)
      for (const removal of removals)
        for (const insertion of insertions) {
          const applied = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
            author: "Reviewer",
            session: "canonical",
          });
          const { skipped } = applied.applyDocumentOperations(
            {
              version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
              mode,
              operations: [removal, insertion],
            },
            { snapshot: applied.snapshot(), undefinedReferences: "refuse" },
          );
          if (mode === "direct") {
            expect(skipped).toEqual([]);
            const texts = applied.snapshot().blocks.map(({ text }) => text);
            const at = insertion.type === "insertBeforeBlock" ? 1 : -2;
            if (insertion.type !== "insertTable")
              expect(texts.at(at)).toBe("Put");
          }
          await expectBatchEqualsReplay({
            bytes,
            mode,
            operations: [removal, insertion],
          });
        }
  });

  test("words a vertical merge's continuation cells hold are edited in listed order", async () => {
    const document = fromMarkdown(
      ["| A1 | B1 |", "| --- | --- |", "| A2 | B2 |", "| A3 | B3 |"].join("\n"),
    );
    const table = document.package.document.content.find(
      (block): block is Table => block.type === "table",
    );
    if (table === undefined) throw new Error("Missing the table");
    for (const [index, { cells }] of table.rows.entries()) {
      const cell = cells.at(0);
      if (cell === undefined) throw new Error("Missing the merged cell");
      cell.formatting = {
        ...cell.formatting,
        vMerge: index === 0 ? "restart" : "continue",
      };
    }
    const bytes = await createDocx(document);
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    const { blocks } = reviewer.snapshot();
    expect(blocks.map(({ text }) => text)).toContain("A2");
    const operations = blocks
      .filter(({ text }) => text.length > 0)
      .map(({ id, text }): FolioDocumentOperation => ({
        id: `edit-${text}`,
        type: "replaceBlock",
        blockId: id,
        text: `${text} edited`,
      }));
    for (const mode of ["direct", "tracked-changes"] as const) {
      await expectBatchEqualsReplay({ bytes, mode, operations });
    }
  });

  test("rows and columns of the author's own added table are removed in listed order", async () => {
    const added = await FolioDocxReviewer.fromBuffer(
      await createDocx(fromMarkdown("Opening.\n\nClosing.")),
      { author: "Reviewer", session: "canonical" },
    );
    const opening = added.snapshot().blocks.at(0);
    if (opening === undefined) throw new Error("Missing the opening paragraph");
    expect(
      added.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "tracked-changes",
          operations: [
            {
              id: "table",
              type: "insertTable",
              blockId: opening.id,
              rows: ["1", "2", "3"].map((row) =>
                ["A", "B", "C"].map((column) => `${column}${row}`),
              ),
            },
          ],
        },
        { snapshot: added.snapshot(), undefinedReferences: "refuse" },
      ).skipped,
    ).toEqual([]);
    const bytes = await added.toBuffer();
    const cells = added
      .snapshot()
      .blocks.filter(({ text }) => ["A1", "C3"].includes(text));
    expect(cells).toHaveLength(2);
    const removals = cells.flatMap(({ id, text }): FolioDocumentOperation[] => [
      { id: `row-${text}`, type: "deleteTableRow", blockId: id },
      { id: `column-${text}`, type: "deleteTableColumn", blockId: id },
    ]);
    for (const mode of ["direct", "tracked-changes"] as const)
      for (const first of removals)
        for (const second of removals)
          if (first !== second)
            // oxlint-disable-next-line no-await-in-loop -- one case at a time
            await expectBatchEqualsReplay({
              bytes,
              mode,
              author: "Reviewer",
              operations: [first, second],
            });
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

describe("table structure a cell's own blocks do not show", () => {
  const cell = (row: number, column: number, text: string) => ({
    row,
    column,
    rowSpan: 1,
    columnSpan: 1,
    text,
  });
  const nested: TableSpec = {
    rows: 1,
    columns: 2,
    cells: [
      {
        ...cell(0, 0, "Outer"),
        nested: {
          rows: 2,
          columns: 1,
          cells: [cell(0, 0, "Upper"), cell(1, 0, "Lower")],
        },
      },
      cell(0, 1, "Beside"),
    ],
  };
  const flat: TableSpec = {
    rows: 2,
    columns: 2,
    cells: [
      cell(0, 0, "A1"),
      cell(0, 1, "B1"),
      cell(1, 0, "A2"),
      cell(1, 1, "B2"),
    ],
  };
  const mapCells = (
    table: Table,
    content: (
      blocks: Table["rows"][number]["cells"][number]["content"],
    ) => Table["rows"][number]["cells"][number]["content"],
  ): Table => ({
    ...table,
    rows: table.rows.map((row) => ({
      ...row,
      cells: row.cells.map((entry) => ({
        ...entry,
        content: content(entry.content),
      })),
    })),
  });
  const nestedFirst = (table: Table) =>
    mapCells(table, (blocks) => [
      ...blocks.filter(({ type }) => type === "table"),
      ...blocks.filter(({ type }) => type !== "table"),
    ]);
  const controlled = (table: Table) =>
    mapCells(table, (blocks) => [
      {
        type: "blockSdt",
        properties: { sdtType: "richText" },
        content: blocks,
      },
    ]);

  const expectReplay = async (
    bytes: ArrayBuffer,
    operationsOf: (id: (text: string) => string) => FolioDocumentOperation[],
    directlyApplied: readonly string[],
  ) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    const operations = operationsOf(
      (text) => reviewer.snapshot().blocks.find((b) => b.text === text)!.id,
    );
    for (const mode of ["direct", "tracked-changes"] as const) {
      await expectBatchEqualsReplay({ bytes, mode, operations });
    }
    const { applied } = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations,
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    expect(applied.map(({ id }) => id)).toEqual([...directlyApplied]);
    return reviewer.snapshot().blocks;
  };

  test("a nested table keeps its rows when a column joins the outer table", async () => {
    await expectReplay(
      await buildTableDocx(nested),
      (id) => [
        { id: "column", type: "insertTableColumn", blockId: id("Outer") },
        {
          id: "merge",
          type: "mergeTableCells",
          blockId: id("Upper"),
          endBlockId: id("Lower"),
        },
        { id: "row", type: "deleteTableRow", blockId: id("Lower") },
      ],
      ["column", "merge"],
    );
  });

  test("a nested table a merge moves is still addressed by its own rows", async () => {
    await expectReplay(
      await buildTableDocx(nested),
      (id) => [
        {
          id: "merge",
          type: "mergeTableCells",
          blockId: id("Beside"),
          endBlockId: id("Outer"),
        },
        { id: "row", type: "deleteTableRow", blockId: id("Lower") },
      ],
      ["merge", "row"],
    );
  });

  test("a cell that opens with a nested table still names its own table", async () => {
    const blocks = await expectReplay(
      await buildTableDocx(nested, nestedFirst),
      (id) => [
        {
          id: "text",
          type: "replaceBlock",
          blockId: id("Beside"),
          text: "Changed",
        },
        { id: "table", type: "deleteTable", blockId: id("Beside") },
      ],
      ["text", "table"],
    );
    expect(blocks.some(({ table }) => table !== undefined)).toBe(false);
  });

  test("a paragraph in a content control names the cell around it", async () => {
    await expectReplay(
      await buildTableDocx(flat, controlled),
      (id) => [
        { id: "column", type: "insertTableColumn", blockId: id("A1") },
        { id: "row", type: "deleteTableRow", blockId: id("A1") },
        { id: "after", type: "insertTableRow", blockId: id("A1") },
      ],
      ["column", "row", "after"],
    );
  });
});

describe("a column every row merges across (the batch rule for tables)", () => {
  const cell = (row: number, column: number, text: string, columnSpan = 1) => ({
    row,
    column,
    rowSpan: 1,
    columnSpan,
    text,
  });
  const oneRow: TableSpec = {
    rows: 1,
    columns: 3,
    cells: [cell(0, 0, "A"), cell(0, 1, "B"), cell(0, 2, "C")],
  };
  const spanBelow: TableSpec = {
    rows: 2,
    columns: 2,
    cells: [cell(0, 0, "A"), cell(0, 1, "B"), cell(1, 0, "C", 2)],
  };
  const boundaryElsewhere: TableSpec = {
    rows: 2,
    columns: 3,
    cells: [...oneRow.cells, cell(1, 0, "D"), cell(1, 1, "E"), cell(1, 2, "F")],
  };
  type Skip = { id: string; reason: string };

  const directOutcome = async (
    spec: TableSpec,
    operationsOf: (id: (text: string) => string) => FolioDocumentOperation[],
  ): Promise<{ skipped: Skip[]; widths: number[] | undefined }> => {
    const bytes = await buildTableDocx(spec, (table) => ({
      ...table,
      columnWidths: [1000, 2000, 3000].slice(0, spec.columns),
    }));
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    const operations = operationsOf(
      (text) => reviewer.snapshot().blocks.find((b) => b.text === text)!.id,
    );
    for (const mode of ["direct", "tracked-changes"] as const) {
      await expectBatchEqualsReplay({ bytes, mode, operations });
    }
    const { skipped } = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations,
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    const table = reviewer
      .toDocument()
      .package.document.content.find((block) => block.type === "table");
    return {
      skipped: skipped.map(({ id, reason }) => ({ id, reason })),
      widths: table?.type === "table" ? table.columnWidths : undefined,
    };
  };

  const merge = (id: (text: string) => string): FolioDocumentOperation => ({
    id: "first",
    type: "mergeTableCells",
    blockId: id("A"),
    endBlockId: id("C"),
  });
  const removeRow = (id: (text: string) => string): FolioDocumentOperation => ({
    id: "first",
    type: "deleteTableRow",
    blockId: id("A"),
  });

  test.each([
    ["a merge", oneRow, merge, [1000, 2000, 3000]],
    ["a row deletion", spanBelow, removeRow, [1000, 2000]],
  ] as const)(
    "after %s is not addressed at its merged cell's edge",
    async (_, spec, first, widths) => {
      for (const second of [
        { type: "insertTableColumn", position: "before" },
        { type: "deleteTableColumn" },
      ] as const) {
        expect(
          await directOutcome(spec, (id) => [
            first(id),
            { id: "second", blockId: id("B"), ...second },
          ]),
        ).toEqual({
          skipped: [{ id: "second", reason: "missingBlock" }],
          widths: [...widths],
        });
      }
    },
  );

  test("a cell a tracked merge leaves pending still names its column", async () => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await buildTableDocx(oneRow),
      { author: "Reviewer", session: "canonical" },
    );
    const id = (text: string) =>
      reviewer.snapshot().blocks.find((b) => b.text === text)!.id;
    const pending = id("B");
    const apply = (operation: FolioDocumentOperation) =>
      reviewer.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode: "tracked-changes",
          operations: [operation],
        },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );
    expect(apply(merge(id)).skipped).toEqual([]);
    for (const type of ["insertTableColumn", "deleteTableColumn"] as const) {
      expect(
        apply({ id: "second", type, blockId: pending }).skipped.map(
          ({ reason }) => reason,
        ),
      ).toEqual(["pendingTableChange"]);
    }
  });

  test("is still addressed where a cell of another row borders it", async () => {
    expect(
      await directOutcome(boundaryElsewhere, (id) => [
        merge(id),
        { id: "second", type: "deleteTableColumn", blockId: id("B") },
      ]),
    ).toEqual({ skipped: [], widths: [1000, 3000] });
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
