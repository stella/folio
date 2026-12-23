/**
 * A table's grid counts survive a read, an edit and a save, or the read stops.
 *
 * `w:gridSpan`, `w:gridBefore` and `w:gridAfter` count grid columns, and a
 * file can state any. The property reads a row that skips `skipped` columns,
 * then a cell spanning `span`, then one more cell, then skips `skippedAfter`,
 * under a grid as wide as the row. Up to
 * `MAX_TABLE_GRID_COLUMNS` columns, an unedited save and a save after setting
 * a property of the wide cell both write the counts, the grid and the last
 * cell back as read: a count narrowed on the way would leave the row covering
 * fewer columns than its grid. Past it, the read fails instead.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import { gridColumnOf, tableGridIsOversized } from "@stll/docx-core/model";
import {
  applyDocumentOps,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { Document } from "../types/document";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(120_000));

const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
].join(" ");
const WIDE_CELL_BLOCK_ID = "20000001";
const LAST_CELL_TEXT = "last cell";
const MAX_TABLE_GRID_COLUMNS = 4096;
const TOO_WIDE = `more than ${MAX_TABLE_GRID_COLUMNS} grid columns`;
const OVERSIZED_COUNT = 2_000_000_000;

type GridRow = {
  skipped: number;
  span: number;
  skippedAfter: number;
  /** Grid columns with no stated width, which the reader counts rather than measures. */
  gridColumn: string;
};

const MEASURED_GRID_COLUMN = '<w:gridCol w:w="100"/>';
const UNMEASURED_GRID_COLUMN = "<w:gridCol/>";

const readTable = async ({
  rowXml,
  tableProperties = "<w:tblPr/>",
  gridColumns,
  gridColumn,
}: {
  rowXml: string;
  tableProperties?: string;
  gridColumns: number;
  gridColumn: string;
}): Promise<Document> => {
  const body = `<w:tbl>${tableProperties}<w:tblGrid>${gridColumn.repeat(gridColumns)}</w:tblGrid>${rowXml}</w:tbl><w:p w14:paraId="10000001"/>`;
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body>${body}<w:sectPr/></w:body></w:document>`,
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

const rowWidth = ({ skipped, span, skippedAfter }: GridRow) =>
  skipped + span + 1 + skippedAfter;

const readRow = (row: GridRow) =>
  readTable({
    rowXml: `<w:tr><w:trPr>${row.skipped > 0 ? `<w:gridBefore w:val="${row.skipped}"/>` : ""}${row.skippedAfter > 0 ? `<w:gridAfter w:val="${row.skippedAfter}"/>` : ""}</w:trPr><w:tc><w:tcPr><w:gridSpan w:val="${row.span}"/></w:tcPr><w:p w14:paraId="${WIDE_CELL_BLOCK_ID}"><w:r><w:t>wide</w:t></w:r></w:p></w:tc><w:tc><w:p w14:paraId="20000002"><w:r><w:t>${LAST_CELL_TEXT}</w:t></w:r></w:p></w:tc></w:tr>`,
    // Past the limit the grid stays within it, so only the row can stop the
    // read; an oversized count is not spelled out column by column.
    gridColumns: Math.min(rowWidth(row), MAX_TABLE_GRID_COLUMNS),
    gridColumn: row.gridColumn,
  });

/** The saved row as written: its counts, grid columns, the wide cell's alignment, and the last cell's text. */
const savedRow = async (document: Document) => {
  const saved = await repackDocx(document, { updateModifiedDate: false });
  const xml =
    (await (await ZipArchive.read(saved)).entry("word/document.xml")?.text()) ??
    "";
  const counts = (name: string) =>
    [...xml.matchAll(new RegExp(`<w:${name} w:val="(\\d+)"/>`, "gu"))].map(
      ([, count]) => Number(count),
    );
  return {
    skipped: counts("gridBefore"),
    skippedAfter: counts("gridAfter"),
    spans: counts("gridSpan"),
    gridColumns: xml.match(/<w:gridCol\b/gu)?.length ?? 0,
    bottomAligned: xml.includes('<w:vAlign w:val="bottom"/>'),
    lastCell: xml.includes(`>${LAST_CELL_TEXT}<`),
  };
};

const gridCount = (min: number) =>
  fc.oneof(
    { weight: 18, arbitrary: fc.integer({ min, max: 300 }) },
    fc.integer({
      min: MAX_TABLE_GRID_COLUMNS - 3,
      max: MAX_TABLE_GRID_COLUMNS + 50,
    }),
    fc.constant(OVERSIZED_COUNT),
  );

test("a table's grid counts survive a read, a property edit and a save, or the read stops", async () => {
  await assertProperty(
    fc.asyncProperty(
      fc.record({
        skipped: fc.oneof(fc.constant(0), gridCount(1)),
        span: gridCount(2),
        skippedAfter: fc.oneof(fc.constant(0), gridCount(1)),
        gridColumn: fc.constantFrom(
          MEASURED_GRID_COLUMN,
          UNMEASURED_GRID_COLUMN,
        ),
      }),
      async (row) => {
        const width = rowWidth(row);
        if (width > MAX_TABLE_GRID_COLUMNS) {
          await expect(readRow(row)).rejects.toThrow(TOO_WIDE);
          return;
        }
        const read = await readRow(row);
        const expected = {
          skipped: row.skipped > 0 ? [row.skipped] : [],
          skippedAfter: row.skippedAfter > 0 ? [row.skippedAfter] : [],
          spans: [row.span],
          gridColumns: width,
          bottomAligned: false,
          lastCell: true,
        };
        expect(await savedRow(read)).toEqual(expected);

        const edited = applyDocumentOps(read, [
          {
            type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
            story: OP_STORIES.MAIN,
            cells: [
              {
                blockId: WIDE_CELL_BLOCK_ID,
                patch: { verticalAlign: "bottom" },
              },
            ],
          },
        ]);
        expect(edited.isOk()).toBe(true);
        if (edited.isErr()) return;
        expect(await savedRow(edited.value.document)).toEqual({
          ...expected,
          bottomAligned: true,
        });
      },
    ),
    {
      id: "a table's grid counts survive a read, a property edit and a save, or the read stops",
      numRuns: 40,
      examples: [
        [
          {
            skipped: 0,
            span: 64,
            skippedAfter: 0,
            gridColumn: MEASURED_GRID_COLUMN,
          },
        ],
        [
          {
            skipped: 0,
            span: 70,
            skippedAfter: 0,
            gridColumn: UNMEASURED_GRID_COLUMN,
          },
        ],
        [
          {
            skipped: 0,
            span: MAX_TABLE_GRID_COLUMNS - 1,
            skippedAfter: 0,
            gridColumn: MEASURED_GRID_COLUMN,
          },
        ],
        [
          {
            skipped: 0,
            span: MAX_TABLE_GRID_COLUMNS,
            skippedAfter: 0,
            gridColumn: MEASURED_GRID_COLUMN,
          },
        ],
        [
          {
            skipped: OVERSIZED_COUNT,
            span: 2,
            skippedAfter: 0,
            gridColumn: MEASURED_GRID_COLUMN,
          },
        ],
        [
          {
            skipped: 0,
            span: 2,
            skippedAfter: OVERSIZED_COUNT,
            gridColumn: UNMEASURED_GRID_COLUMN,
          },
        ],
        [
          {
            skipped: 5,
            span: 70,
            skippedAfter: 7,
            gridColumn: UNMEASURED_GRID_COLUMN,
          },
        ],
      ],
    },
  );
});

test("a grid wider than folio reads stops the read rather than narrowing", async () => {
  await expect(
    readTable({
      rowXml: `<w:tr><w:tc><w:p w14:paraId="${WIDE_CELL_BLOCK_ID}"/></w:tc><w:tc><w:p w14:paraId="20000002"/></w:tc></w:tr>`,
      gridColumns: MAX_TABLE_GRID_COLUMNS + 1,
      gridColumn: UNMEASURED_GRID_COLUMN,
    }),
  ).rejects.toThrow(TOO_WIDE);
});

test("independent row and cell revisions fit even when the declared grid differs", async () => {
  const count = fc.integer({ min: 1, max: 800 });
  const previous = fc.oneof(
    { weight: 20, arbitrary: count },
    fc.constant(4096),
  );
  const rows = fc.array(
    fc.record({
      before: count,
      after: count,
      span: count,
      previousBefore: previous,
      previousAfter: count,
      previousSpan: previous,
    }),
    { minLength: 2, maxLength: 5 },
  );
  await assertProperty(
    fc.asyncProperty(
      rows,
      fc.integer({ min: 1, max: 100 }),
      fc.oneof(
        fc.integer({ min: 1, max: 100 }),
        fc.constant(4096),
        fc.constant(4097),
      ),
      async (records, gridColumns, previousColumns) => {
        const rowXml = records
          .map(
            (row, index) =>
              `<w:tr><w:trPr><w:gridBefore w:val="${row.before}"/><w:gridAfter w:val="${row.after}"/><w:trPrChange w:id="${2 * index + 1}" w:author="A"><w:trPr><w:gridBefore w:val="${row.previousBefore}"/><w:gridAfter w:val="${row.previousAfter}"/></w:trPr></w:trPrChange></w:trPr><w:tc><w:tcPr><w:gridSpan w:val="${row.span}"/><w:tcPrChange w:id="${2 * index + 2}" w:author="B"><w:tcPr><w:gridSpan w:val="${row.previousSpan}"/></w:tcPr></w:tcPrChange></w:tcPr><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>`,
          )
          .join("");
        const read = readTable({
          rowXml,
          tableProperties:
            '<w:tblPr><w:tblPrChange w:id="20" w:author="C"><w:tblPr><w:jc w:val="center"/></w:tblPr></w:tblPrChange></w:tblPr>',
          gridColumns,
          gridColumn: UNMEASURED_GRID_COLUMN,
        });
        const oversized = records.some((row) =>
          [row.before + row.after, row.previousBefore + row.previousAfter].some(
            (offset) =>
              [row.span, row.previousSpan].some(
                (span) => offset + span + 1 > MAX_TABLE_GRID_COLUMNS,
              ),
          ),
        );
        if (oversized) {
          await expect(read).rejects.toThrow(TOO_WIDE);
          return;
        }
        const document = await read;
        const table = document.package.document.content.at(0);
        if (table?.type !== "table")
          return expect.unreachable("expected a table");
        const change = table.propertyChanges?.at(0);
        if (!change)
          return expect.unreachable("expected a table property change");
        // A grid snapshot on previousFormatting is a model state. In XML
        // tblGridChange belongs to tblGrid, outside tblPrChange.
        expect(
          tableGridIsOversized({
            ...table,
            propertyChanges: [
              {
                ...change,
                previousFormatting: {
                  ...change.previousFormatting,
                  gridChange: {
                    id: 21,
                    columns: Array.from({ length: previousColumns }, (_, i) =>
                      gridColumnOf(i % 2 === 0 ? undefined : 100),
                    ),
                  },
                },
              },
            ],
          }),
        ).toBe(previousColumns > MAX_TABLE_GRID_COLUMNS);
        const saved = await savedRow(document);
        expect(saved.gridColumns).toBe(gridColumns);
        expect(saved.spans).toEqual(
          records.flatMap((row) => [row.span, row.previousSpan]),
        );
        expect(saved.skipped).toEqual(
          records.flatMap((row) => [row.before, row.previousBefore]),
        );
        expect(saved.skippedAfter).toEqual(
          records.flatMap((row) => [row.after, row.previousAfter]),
        );
      },
    ),
    {
      id: "independent row and cell revisions fit even when the declared grid differs",
      numRuns: 40,
    },
  );
});
