import { panic } from "better-result";
import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { buildTableDocx } from "../__tests__/tableOperationDocument";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { FolioDocxReviewer } from "./headless";

const mergedTable = fc.record({
  columns: fc.integer({ min: 3, max: 5 }),
  rows: fc.integer({ min: 2, max: 5 }),
  reverse: fc.boolean(),
});

test(
  "table receipts name exactly the new snapshot blocks, including in previews",
  async () => {
    await assertProperty(
      fc.asyncProperty(mergedTable, async ({ columns, rows, reverse }) => {
        const merged = reverse ? columns - 1 : 0;
        const cells = [];
        for (let row = 0; row < rows; row += 1) {
          for (let column = 0; column < columns; column += 1) {
            if (column === merged && row > 0) continue;
            cells.push({
              row,
              column,
              rowSpan: column === merged ? rows : 1,
              columnSpan: 1,
              text: row === 0 ? String(column) : "Value",
            });
          }
        }
        const bytes = await buildTableDocx({ columns, rows, cells });
        const open = () =>
          FolioDocxReviewer.fromBuffer(bytes, {
            author: "Reviewer",
            session: "canonical",
          });
        const before = (await open()).snapshot().blocks;
        const known = new Set(before.map(({ id }) => id));
        const idOf = (text: string) =>
          before.find((block) => block.text === text)?.id ??
          panic("Missing table fixture block", { text });
        const blockId = idOf("1");
        const operations = [
          { id: "merge", type: "mergeTableCells", blockId, rowCount: 2 },
          {
            id: "split",
            type: "splitTableCell",
            blockId: idOf(String(merged)),
          },
          { id: "row", type: "insertTableRow", blockId, position: "after" },
          {
            id: "column",
            type: "insertTableColumn",
            blockId: idOf(String(merged)),
            position: "after",
          },
          {
            id: "middle",
            type: "insertTable",
            blockId: idOf("Before."),
            position: "after",
            rows: [["New"]],
          },
          {
            id: "end",
            type: "insertTable",
            blockId: idOf("After."),
            position: "after",
            rows: [["New"]],
          },
        ] satisfies FolioDocumentOperation[];
        for (const mode of ["direct", "tracked-changes"] as const) {
          for (const operation of operations) {
            const reviewer = await open();
            const apply = (dryRun: boolean) =>
              reviewer.applyDocumentOperations(
                {
                  version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                  mode,
                  operations: [operation],
                  dryRun,
                },
                {
                  snapshot: reviewer.snapshot(),
                  undefinedReferences: "refuse",
                },
              );
            const preview = apply(true);
            const result = apply(false);
            expect(result.skipped).toEqual([]);
            const inserted = reviewer
              .snapshot()
              .blocks.filter(({ id }) => !known.has(id))
              .map(({ id }) => id);
            for (const receipt of [preview, result]) {
              expect(receipt.applied.map(({ id }) => id)).toEqual([
                operation.id,
              ]);
              expect(receipt.applied.at(0)?.blockIds).toEqual(
                inserted.length === 0 ? undefined : inserted,
              );
            }
          }
        }
      }),
      {
        numRuns: 12,
        id: "table receipts name exactly the new snapshot blocks, including in previews",
      },
    );
  },
  propertyTestTimeout(60_000),
);
