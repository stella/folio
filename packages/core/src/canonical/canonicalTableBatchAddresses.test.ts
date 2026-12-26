/**
 * Table edits batched on the canonical session, where one removes the
 * paragraph another is addressed by: each still finds its table, and every
 * batch gives what its operations give one at a time in the order listed.
 */
import { describe, expect, test } from "bun:test";

import { expectBatchEqualsReplay } from "../__tests__/batchEqualsReplay";
import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import type { BlockContent, Paragraph, Table } from "../types/document";

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content:
    text === "" ? [] : [{ type: "run", content: [{ type: "text", text }] }],
});

const cellId = (row: number, column: number): string => `100000${row}${column}`;

const tableOf = (
  rows: number,
  columns: number,
  textOf = (row: number, column: number) => `r${row}c${column}`,
): Table => ({
  type: "table",
  columnWidths: Array.from({ length: columns }, () => 2000),
  rows: Array.from({ length: rows }, (_row, row) => ({
    type: "tableRow",
    cells: Array.from({ length: columns }, (_cell, column) => ({
      type: "tableCell",
      content: [paragraph(cellId(row, column), textOf(row, column))],
    })),
  })),
});

const bytesOf = (table: Table): Promise<ArrayBuffer> => {
  const content: BlockContent[] = [
    paragraph("00000091", "Before"),
    table,
    paragraph("00000092", "After"),
  ];
  return createDocx({ package: { document: { content } } });
};

type BatchOptions = {
  bytes: ArrayBuffer;
  mode: "direct" | "tracked-changes";
  operations: FolioDocumentOperation[];
};

/**
 * What a batch applied, and the words once everything is accepted, the batch
 * being checked against its operations one at a time.
 */
const accepted = async ({ bytes, mode, operations }: BatchOptions) => {
  await expectBatchEqualsReplay({ bytes, mode, operations, author: "Editor" });
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
    author: "Editor",
    session: "canonical",
  });
  const { applied, skipped } = reviewer.applyDocumentOperations(
    { version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION, mode, operations },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  const ids = new Set(applied.map(({ id }) => id));
  reviewer.acceptAll();
  return {
    applied: operations.flatMap(({ id }): string[] =>
      ids.has(id) ? [id] : [],
    ),
    skipped: skipped.map(({ id, reason }) => ({ id: String(id), reason })),
    texts: reviewer.getContent().map(({ text }) => text),
  };
};

const MODES = ["direct", "tracked-changes"] as const;

describe("column deletions of one table", () => {
  const COLUMNS = 3;
  const subsets = Array.from({ length: 1 << COLUMNS }, (_subset, mask) =>
    Array.from({ length: COLUMNS }, (_column, column) => column).filter(
      (column) => (mask & (1 << column)) !== 0,
    ),
  ).filter(({ length }) => length > 1);
  test.each(
    subsets.flatMap((columns) =>
      [columns, columns.toReversed()].flatMap((order) =>
        MODES.map((mode) => ({ order, mode })),
      ),
    ),
  )("all apply, in any order: $order ($mode)", async ({ order, mode }) => {
    const { applied, skipped, texts } = await accepted({
      bytes: await bytesOf(tableOf(2, COLUMNS)),
      mode,
      operations: order.map((column, index) => ({
        id: `op${index}`,
        type: "deleteTableColumn",
        blockId: cellId(0, column),
      })),
    });
    expect(skipped).toEqual([]);
    expect(applied).toEqual(order.map((_column, index) => `op${index}`));
    const kept = [0, 1].flatMap((row) =>
      Array.from({ length: COLUMNS }, (_column, column) => column)
        .filter((column) => !order.includes(column))
        .map((column) => `r${row}c${column}`),
    );
    expect(texts).toEqual(["Before", ...kept, "After"]);
  });
});

test.each(
  [0, 1, 2].flatMap((named) =>
    (["before", "after"] as const).flatMap((position) =>
      MODES.map((mode) => ({ named, position, mode })),
    ),
  ),
)(
  "a row inserted $position one the batch deletes, named by cell $named of it, applies ($mode)",
  async ({ named, position, mode }) => {
    for (const deletedBy of [0, 1, 2]) {
      const insertion: FolioDocumentOperation = {
        id: "insert",
        type: "insertTableRow",
        blockId: cellId(0, named),
        position,
        cellTexts: ["new"],
      };
      const deletion: FolioDocumentOperation = {
        id: "delete",
        type: "deleteTableRow",
        blockId: cellId(0, deletedBy),
      };
      for (const operations of [
        [insertion, deletion],
        [deletion, insertion],
      ]) {
        const { skipped, texts } = await accepted({
          bytes: await bytesOf(tableOf(2, 3)),
          mode,
          operations,
        });
        expect(skipped).toEqual([]);
        expect(texts).toEqual([
          "Before",
          "new",
          "",
          "",
          "r1c0",
          "r1c1",
          "r1c2",
          "After",
        ]);
      }
    }
  },
);

test("a column deletion after a merge that took its paragraph applies directly", async () => {
  const { applied, skipped } = await accepted({
    bytes: await bytesOf(tableOf(1, 2, () => "")),
    mode: "direct",
    operations: [
      {
        id: "merge",
        type: "mergeTableCells",
        blockId: cellId(0, 0),
        endBlockId: cellId(0, 1),
      },
      { id: "delete", type: "deleteTableColumn", blockId: cellId(0, 0) },
    ],
  });
  expect(skipped).toEqual([]);
  expect(applied).toEqual(["merge", "delete"]);
});

test("a split and a merge of the same cells each meet the table the other leaves", async () => {
  const split: FolioDocumentOperation = {
    id: "split",
    type: "splitTableCell",
    blockId: cellId(0, 0),
  };
  const merge: FolioDocumentOperation = {
    id: "merge",
    type: "mergeTableCells",
    blockId: cellId(0, 0),
    endBlockId: cellId(1, 1),
  };
  const table = tableOf(2, 2);
  const [first, second] = table.rows;
  const [start] = first?.cells ?? [];
  const [continued] = second?.cells ?? [];
  if (start === undefined || continued === undefined)
    throw new Error("The table has two rows.");
  start.formatting = { vMerge: "restart" };
  continued.formatting = { vMerge: "continue" };
  continued.content = [paragraph(cellId(1, 0), "")];
  const bytes = await bytesOf(table);
  for (const [one, other] of [
    [split, merge],
    [merge, split],
  ] as const) {
    const operations = [one, other];
    const earlier: string = one.id;
    const later: string = other.id;
    const direct = await accepted({ bytes, mode: "direct", operations });
    expect(direct.applied).toEqual([earlier, later]);
    // A pending change of the grid refuses the next one.
    const tracked = await accepted({
      bytes,
      mode: "tracked-changes",
      operations,
    });
    expect(tracked.applied).toEqual([earlier]);
    expect(tracked.skipped).toEqual([
      { id: later, reason: "pendingTableChange" },
    ]);
  }
});

test.each(MODES)(
  "of two merges whose cells overlap, the later one is refused (%s)",
  async (mode) => {
    const pair: FolioDocumentOperation = {
      id: "pair",
      type: "mergeTableCells",
      blockId: cellId(0, 2),
      endBlockId: cellId(0, 3),
    };
    const row: FolioDocumentOperation = {
      id: "row",
      type: "mergeTableCells",
      blockId: cellId(0, 0),
      endBlockId: cellId(0, 3),
    };
    const bytes = await bytesOf(tableOf(1, 4, () => ""));
    for (const [first, second] of [
      [pair, row],
      [row, pair],
    ] as const) {
      const { applied, skipped } = await accepted({
        bytes,
        mode,
        operations: [first, second],
      });
      expect(applied).toEqual([first.id]);
      expect(skipped).toEqual([
        {
          id: second.id,
          // Applied directly, the first merge took a cell the second names.
          reason: mode === "direct" ? "missingBlock" : "pendingTableChange",
        },
      ]);
    }
  },
);

test.each(MODES)(
  "an edit of a wide cell the batch deletes every column of goes with the cell (%s)",
  async (mode) => {
    const table = tableOf(2, 3);
    const [first] = table.rows;
    const [wide, , last] = first?.cells ?? [];
    if (first === undefined || wide === undefined || last === undefined)
      throw new Error("The table has three columns.");
    wide.formatting = { gridSpan: 2 };
    first.cells = [wide, last];
    const bytes = await bytesOf(table);
    const edit: FolioDocumentOperation = {
      id: "edit",
      type: "replaceBlock",
      blockId: cellId(0, 0),
      text: "kept",
    };
    const deletions: FolioDocumentOperation[] = [0, 1].map((column) => ({
      id: `delete${column}`,
      type: "deleteTableColumn",
      blockId: cellId(1, column),
    }));
    // Either deletion alone narrows the cell; together they remove it.
    // Tracked, the second is refused while the first is pending, so the
    // cell stays and the edit applies wherever it is listed.
    const editLast = await accepted({
      bytes,
      mode,
      operations: [...deletions, edit],
    });
    const editFirst = await accepted({
      bytes,
      mode,
      operations: [edit, ...deletions],
    });
    if (mode === "direct") {
      expect(editLast.applied).toEqual(["delete0", "delete1"]);
      expect(editFirst.applied).toEqual(["edit", "delete0", "delete1"]);
    } else {
      expect(editLast.applied).toEqual(["delete0", "edit"]);
      expect(editFirst.applied).toEqual(["edit", "delete0"]);
    }
    for (const { texts } of [editLast, editFirst])
      expect(texts.includes("kept")).toBe(mode !== "direct");
  },
);

test.each(MODES)(
  "a split of a wide cell and a deletion of a column under it apply as listed (%s)",
  async (mode) => {
    const table = tableOf(2, 2);
    const [first] = table.rows;
    const [wide] = first?.cells ?? [];
    if (first === undefined || wide === undefined)
      throw new Error("The table has two columns.");
    wide.formatting = { gridSpan: 2 };
    first.cells = [wide];
    const bytes = await bytesOf(table);
    const split: FolioDocumentOperation = {
      id: "split",
      type: "splitTableCell",
      blockId: cellId(0, 0),
    };
    const edit: FolioDocumentOperation = {
      id: "edit",
      type: "replaceBlock",
      blockId: cellId(0, 0),
      text: "kept",
    };
    const deletion: FolioDocumentOperation = {
      id: "delete",
      type: "deleteTableColumn",
      blockId: cellId(1, 0),
    };
    // Split first, the deleted column holds the half with the edit. Deleted
    // first, the cell is one column wide and has nothing to split. Tracked,
    // the first change of the grid is pending and refuses the second.
    const direct = mode === "direct";
    const splitFirst = await accepted({
      bytes,
      mode,
      operations: [split, edit, deletion],
    });
    expect(splitFirst.applied).toEqual(
      direct ? ["split", "edit", "delete"] : ["split", "edit"],
    );
    expect(splitFirst.texts.includes("kept")).toBe(!direct);
    const deletedFirst = await accepted({
      bytes,
      mode,
      operations: [edit, deletion, split],
    });
    expect(deletedFirst.applied).toEqual(["edit", "delete"]);
    expect(deletedFirst.skipped).toEqual([
      { id: "split", reason: direct ? "noopOperation" : "pendingTableChange" },
    ]);
    expect(deletedFirst.texts).toContain("kept");
  },
);

test.each(MODES)(
  "a merge below a row that starts a vertical merge applies before that row goes (%s)",
  async (mode) => {
    const table = tableOf(3, 2, (row, column) =>
      column === 1 && row < 2 ? `r${row}c${column}` : "",
    );
    for (const [index, row] of table.rows.entries()) {
      const [first] = row.cells;
      if (first === undefined) throw new Error("Every row has a cell.");
      first.formatting = { vMerge: index === 0 ? "restart" : "continue" };
    }
    const { applied, skipped } = await accepted({
      bytes: await bytesOf(table),
      mode,
      operations: [
        {
          id: "merge",
          type: "mergeTableCells",
          blockId: cellId(1, 1),
          endBlockId: cellId(2, 1),
        },
        { id: "delete", type: "deleteTableRow", blockId: cellId(0, 0) },
      ],
    });
    expect(applied).toEqual(["merge", "delete"]);
    expect(skipped).toEqual([]);
  },
);
