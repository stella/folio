/**
 * A table's property revision snapshots cross the wire checked whole.
 *
 * Rejecting a table, row or cell property revision writes its snapshot back
 * as the live formatting, so a snapshot the wire let through malformed would
 * become the table's formatting on a reject. The property sends a table whose
 * property revisions carry snapshots, each either as read or with one field
 * broken, and expects the wire to accept exactly the intact ones; an accepted
 * table then applies and its revisions reject cleanly.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  applyDocumentOps,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  validateDocumentBatch,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { Document, Table } from "../types/document";
import { parseDocx } from "./parser";
import { createEmptyDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(60_000));

const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
].join(" ");
const PARAGRAPH = '<w:p w14:paraId="10000001"><w:r><w:t>a</w:t></w:r></w:p>';
const TABLE_REVISION_ID = 11;
const ROW_REVISION_ID = 12;
const CELL_REVISION_ID = 13;
const GRID_REVISION_ID = 14;

/** A table whose table, row and cell properties each carry a tracked change. */
const STRUCTURAL_REVISION_ID = 21;
const TABLE_XML = `<w:tbl><w:tblPr><w:jc w:val="center"/><w:tblPrChange w:id="${TABLE_REVISION_ID}" w:author="A"><w:tblPr><w:jc w:val="left"/></w:tblPr></w:tblPrChange></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:tblGridChange w:id="${GRID_REVISION_ID}"><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid></w:tblGridChange></w:tblGrid><w:tr><w:trPr><w:jc w:val="center"/><w:trPrChange w:id="${ROW_REVISION_ID}" w:author="A"><w:trPr><w:jc w:val="left"/></w:trPr></w:trPrChange></w:trPr><w:tc><w:tcPr><w:vAlign w:val="center"/><w:tcPrChange w:id="${CELL_REVISION_ID}" w:author="A"><w:tcPr><w:vAlign w:val="top"/></w:tcPr></w:tcPrChange></w:tcPr><w:p w14:paraId="20000001"><w:r><w:t>c</w:t></w:r></w:p></w:tc><w:tc><w:p w14:paraId="20000002"><w:r><w:t>d</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;

const documentOf = async (body: string): Promise<Document> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body>${body}<w:sectPr/></w:body></w:document>`,
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

/** Where a broken snapshot sits, and what breaks it. */
const SNAPSHOT_BREAKS = {
  "a table snapshot's grid change without its columns": (table: unknown) => {
    const previous = snapshotOf(Reflect.get(Object(table), "propertyChanges"));
    Reflect.set(previous, "gridChange", { id: GRID_REVISION_ID });
  },
  "a table snapshot's grid change with a columns record": (table: unknown) => {
    const previous = snapshotOf(Reflect.get(Object(table), "propertyChanges"));
    Reflect.set(previous, "gridChange", {
      id: GRID_REVISION_ID,
      columns: { length: 1 },
    });
  },
  "a row snapshot with a field row properties lack": (table: unknown) => {
    const previous = snapshotOf(
      Reflect.get(firstRow(table), "propertyChanges"),
    );
    Reflect.set(previous, "columns", []);
  },
  "a cell snapshot with a field cell properties lack": (table: unknown) => {
    const cell = Reflect.get(Reflect.get(firstRow(table), "cells"), 0);
    const previous = snapshotOf(Reflect.get(Object(cell), "propertyChanges"));
    Reflect.set(previous, "gridChange", { id: GRID_REVISION_ID, columns: [] });
  },
  "a cell revision without its metadata": (table: unknown) => {
    Reflect.deleteProperty(firstCellChange(table), "info");
  },
  "a row revision with null metadata": (table: unknown) => {
    const change = Reflect.get(
      Object(Reflect.get(firstRow(table), "propertyChanges")),
      0,
    );
    Reflect.set(Object(change), "info", null);
  },
  "a cell revision whose prior structural change is null": (table: unknown) => {
    Reflect.set(firstCellChange(table), "previousStructuralChange", null);
  },
  "a cell snapshot's span as text": (table: unknown) => {
    Reflect.set(
      Object(Reflect.get(firstCellChange(table), "previousFormatting")),
      "gridSpan",
      "2",
    );
  },
  "a row snapshot's skipped columns as a record": (table: unknown) => {
    const previous = snapshotOf(
      Reflect.get(firstRow(table), "propertyChanges"),
    );
    Reflect.set(previous, "gridBefore", {});
  },
  "a row carrying a cell insertion": (table: unknown) => {
    Reflect.set(firstRow(table), "structuralChange", {
      type: "tableCellInsertion",
      info: { id: STRUCTURAL_REVISION_ID, author: "A" },
    });
  },
  "a cell carrying a row insertion": (table: unknown) => {
    Reflect.set(
      Object(Reflect.get(Reflect.get(firstRow(table), "cells"), 0)),
      "structuralChange",
      {
        type: "tableRowInsertion",
        info: { id: STRUCTURAL_REVISION_ID, author: "A" },
      },
    );
  },
  "a cell snapshot recording a row deletion": (table: unknown) => {
    Reflect.set(firstCellChange(table), "previousStructuralChange", {
      type: "tableRowDeletion",
      info: { id: STRUCTURAL_REVISION_ID, author: "A" },
    });
  },
} as const;

const firstCellChange = (table: unknown): object => {
  const cell = Reflect.get(Reflect.get(firstRow(table), "cells"), 0);
  return Object(
    Reflect.get(Object(Reflect.get(Object(cell), "propertyChanges")), 0),
  );
};

const firstRow = (table: unknown): object =>
  Object(Reflect.get(Reflect.get(Object(table), "rows"), 0));

const snapshotOf = (changes: unknown): object =>
  Object(
    Reflect.get(Object(Reflect.get(Object(changes), 0)), "previousFormatting"),
  );

const sendTable = (table: unknown) =>
  validateDocumentBatch(
    JSON.parse(
      JSON.stringify({
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId: "insert-table",
        actor: "peer",
        baseRev: 0,
        ops: [
          {
            type: DOCUMENT_OP_TYPES.INSERT_TABLE,
            story: OP_STORIES.MAIN,
            at: { type: "before", blockId: "10000001" },
            table,
          },
        ],
      }),
    ),
  );

const readTable = async (): Promise<Table> => {
  const source = await documentOf(TABLE_XML + PARAGRAPH);
  const table = source.package.document.content.find(
    (block) => block.type === "table",
  );
  if (table?.type !== "table") throw new Error("The source has no table.");
  return table;
};

test("a table's property revision snapshots cross the wire checked whole", async () => {
  const table = await readTable();
  await assertProperty(
    fc.property(
      fc.option(fc.constantFrom(...Object.values(SNAPSHOT_BREAKS)), {
        nil: undefined,
      }),
      async (broken) => {
        const sent: unknown = JSON.parse(JSON.stringify(table));
        broken?.(sent);
        const decoded = sendTable(sent);
        expect(decoded.isErr()).toBe(broken !== undefined);
        if (decoded.isErr()) return;

        const applied = applyDocumentOps(await documentOf(PARAGRAPH), [
          ...decoded.value.ops,
          {
            type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
            story: OP_STORIES.MAIN,
            revisionIds: [TABLE_REVISION_ID, ROW_REVISION_ID, CELL_REVISION_ID],
            decision: REVISION_DECISIONS.REJECT,
          },
        ]);
        expect(applied.isOk()).toBe(true);
        if (applied.isErr()) return;
        const rejected = applied.value.document.package.document.content.find(
          (block) => block.type === "table",
        );
        if (rejected?.type !== "table") throw new Error("The table is gone.");
        const row = rejected.rows.at(0);
        expect({
          table: rejected.formatting?.justification,
          row: row?.formatting?.justification,
          cell: row?.cells.at(0)?.formatting?.verticalAlign,
          changes: [
            rejected.propertyChanges,
            row?.propertyChanges,
            row?.cells.at(0)?.propertyChanges,
          ],
        }).toEqual({
          table: "left",
          row: "left",
          cell: "top",
          changes: [undefined, undefined, undefined],
        });
      },
    ),
    {
      id: "a table's property revision snapshots cross the wire checked whole",
      numRuns: 20,
      examples: [
        [undefined],
        ...Object.values(SNAPSHOT_BREAKS).map((broken): [typeof broken] => [
          broken,
        ]),
      ],
    },
  );
});
