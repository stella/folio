/**
 * Table edits made one call after another on a table with a vertical merge.
 *
 * The rows a merge continues into have cells the editor shows as one cell, so
 * it carries them hidden on that cell, as a tree. A tracked edit of such a
 * cell records its earlier formatting beside the current one, and the two
 * state many of the same values: width, borders, shading, margins. Whatever
 * the calls before left pending, each cell carries its own copy of every
 * record, and the next call and the save read them.
 */
import { panic } from "better-result";
import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  buildTableDocx,
  type TableSpec,
} from "../__tests__/tableOperationDocument";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import type { Table, TableCellFormatting } from "../types/document";
import { FolioDocxReviewer } from "./headless";

const COLUMNS = 3;
const ROWS = 3;

const border = { style: "single", size: 4 } as const;
const FORMATTINGS = [
  {},
  { width: { value: 1400, type: "dxa" } },
  { borders: { top: border } },
  { shading: { fill: { rgb: "EEEEEE" }, pattern: "clear" } },
  { margins: { top: { value: 50, type: "dxa" } } },
] as const satisfies readonly TableCellFormatting[];

const EDITS = [
  "insertTableRow",
  "deleteTableRow",
  "insertTableColumn",
  "deleteTableColumn",
  "splitTableCell",
] as const;

const editArbitrary = fc.record({
  type: fc.constantFrom(...EDITS),
  anchor: fc.nat(),
  position: fc.constantFrom("before", "after"),
});
type Edit = typeof editArbitrary extends fc.Arbitrary<infer T> ? T : never;

/** One cell over the first two rows, one or two columns wide, among single cells. */
const specOf = (column: number, columnSpan: number): TableSpec => {
  const cells: TableSpec["cells"] = [];
  for (let row = 0; row < ROWS; row += 1)
    for (let at = 0; at < COLUMNS; at += 1) {
      const covered = row < 2 && at >= column && at < column + columnSpan;
      if (covered && (row > 0 || at > column)) continue;
      cells.push({
        row,
        column: at,
        rowSpan: covered ? 2 : 1,
        columnSpan: covered ? columnSpan : 1,
        text: `r${row}c${at}`,
      });
    }
  return { rows: ROWS, columns: COLUMNS, cells };
};

const withFormatting = (
  table: Table,
  formatting: TableCellFormatting,
): Table => ({
  ...table,
  rows: table.rows.map((row) => ({
    ...row,
    cells: row.cells.map((cell) => ({
      ...cell,
      formatting: { ...cell.formatting, ...formatting },
    })),
  })),
});

/** The paths of `value` that state an object another path states already. */
const sharedPaths = (value: unknown): string[] => {
  const seen = new Set<object>();
  const shared: string[] = [];
  const visit = (node: unknown, path: string) => {
    if (typeof node !== "object" || node === null) return;
    if (seen.has(node)) {
      shared.push(path);
      return;
    }
    seen.add(node);
    for (const [key, child] of Object.entries(node))
      visit(child, `${path}.${key}`);
  };
  visit(value, "");
  return shared;
};

const operationOf = (
  { type, position }: Edit,
  blockId: string,
): FolioDocumentOperation => {
  switch (type) {
    case "insertTableRow":
    case "insertTableColumn":
      return { id: "edit", type, blockId, position };
    case "deleteTableRow":
    case "deleteTableColumn":
    case "splitTableCell":
      return { id: "edit", type, blockId };
    default: {
      const unreachable: never = type;
      return unreachable;
    }
  }
};

type ApplyEditOptions = {
  reviewer: FolioDocxReviewer;
  edit: Edit;
  mode: "direct" | "tracked-changes";
};

/** One call, after which every hidden cell owns its records; none without a table. */
const applyEdit = ({ reviewer, edit, mode }: ApplyEditOptions) => {
  const snapshot = reviewer.snapshot();
  const inTable = snapshot.blocks.filter(({ table }) => table !== undefined);
  if (inTable.length === 0) return undefined;
  const { id: blockId } =
    inTable[edit.anchor % inTable.length] ??
    panic("A table paragraph is missing");
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [operationOf(edit, blockId)],
    },
    { snapshot, undefinedReferences: "refuse" },
  );
  reviewer["state"].doc.descendants((node) => {
    const hidden: unknown = node.attrs["_docxVMergeContinuationCells"];
    expect(sharedPaths(hidden)).toEqual([]);
  });
  return result;
};

test.each([
  { mode: "direct", skipped: [] },
  { mode: "tracked-changes", skipped: ["pendingTableChange"] },
] as const)(
  "a row beside a column deleted across the merge is answered: $mode",
  async ({ mode, skipped }) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await buildTableDocx(specOf(0, 2), (table) =>
        withFormatting(table, { width: { value: 1400, type: "dxa" } }),
      ),
      { author: "Tester" },
    );
    const call = (type: Edit["type"]) =>
      applyEdit({
        reviewer,
        edit: { type, anchor: 0, position: "after" },
        mode,
      });
    expect(call("deleteTableColumn")?.skipped).toEqual([]);
    expect(call("insertTableRow")?.skipped.map(({ reason }) => reason)).toEqual(
      [...skipped],
    );
    await FolioDocxReviewer.fromBuffer(await reviewer.toBuffer());
  },
);

test(
  "edits called one after another leave every hidden cell its own records",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.record({
          column: fc.nat({ max: 1 }),
          columnSpan: fc.integer({ min: 1, max: 2 }),
          formatting: fc.constantFrom(...FORMATTINGS),
        }),
        fc.array(editArbitrary, { minLength: 2, maxLength: 4 }),
        fc.constantFrom("direct", "tracked-changes"),
        async ({ column, columnSpan, formatting }, edits, mode) => {
          const reviewer = await FolioDocxReviewer.fromBuffer(
            await buildTableDocx(specOf(column, columnSpan), (table) =>
              withFormatting(table, formatting),
            ),
            { author: "Tester" },
          );
          for (const [index, edit] of edits.entries()) {
            const result = applyEdit({ reviewer, edit, mode });
            if (result === undefined) break;
            // An edit applies or says why not; nothing is pending before the
            // first, which only a split of a single cell has no work for.
            expect(result.applied.length + result.skipped.length).toBe(1);
            if (index === 0 && edit.type !== "splitTableCell")
              expect(result.skipped).toEqual([]);
          }
          await FolioDocxReviewer.fromBuffer(await reviewer.toBuffer());
        },
      ),
      {
        numRuns: 120,
        id: "edits called one after another leave every hidden cell its own records",
      },
    );
  },
  propertyTestTimeout(60_000),
);
