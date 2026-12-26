/** Forward effects are checked against logical slots and content, independently of inverse snapshots. */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  BlockContent,
  Document,
  Paragraph,
  Table,
  TableCell,
  TableRow,
} from "../../model/document";
import { gridColumnOf, gridColumnWidth } from "../../model/formatting";
import { MAX_TABLE_GRID_COLUMNS } from "../../model/tableGridLimits";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { contractViolation } from "../contract";
import { revisionIdDemand } from "../plan";
import { DOCUMENT_OP_REFUSAL_REASONS } from "../refusal";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  toOpEnvelope,
} from "../types";

const NUM_RUNS = 120;
const id = (value: number) => value.toString(16).toUpperCase().padStart(8, "0");
const paragraph = (value: number): Paragraph => ({
  type: "paragraph",
  paraId: id(value),
  content: [
    { type: "run", content: [{ type: "text", text: `cell-${value}` }] },
  ],
});
const cell = (value: number, span = 1): TableCell => ({
  type: "tableCell",
  content: [paragraph(value)],
  ...(span === 1 ? {} : { formatting: { gridSpan: span } }),
});
const documentOf = (table: Table): Document => ({
  package: {
    document: {
      content: [paragraph(1), table, paragraph(2)],
    },
  },
});
const address = (blockId: string) => ({ story: OP_STORIES.MAIN, blockId });
const tableOf = (document: Document): Table => {
  const table = document.package.document.content.at(1);
  if (table?.type !== "table") throw new Error("Fixture table missing.");
  return table;
};
const targetOf = (table: Table) => {
  const first = table.rows.at(0)?.cells.at(0)?.content.at(0);
  if (first?.type !== "paragraph" || !first.paraId)
    throw new Error("Fixture target missing.");
  return first.paraId;
};

// A span of 0 covers one column, as an absent one does (MS-OI29500 §2.1.130).
const oracleSpan = (span: number | undefined) =>
  span === undefined || span === 0 ? 1 : span;

// Expanded physical content slots, including omitted slots; no production grid helper is imported.
const independentSlots = (table: Table) => {
  let width = table.columnWidths?.length;
  let previous = new Map<number, { end: number; cell: TableCell }>();
  return table.rows.map((row) => {
    const current = new Map<number, { end: number; cell: TableCell }>();
    const result: (TableCell | null)[] = Array.from(
      { length: row.formatting?.gridBefore ?? 0 },
      () => null,
    );
    for (const value of row.cells) {
      if (value.structuralChange?.type === "tableCellDeletion") continue;
      const span = oracleSpan(value.formatting?.gridSpan);
      expect(Number.isSafeInteger(span) && span > 0).toBe(true);
      const start = result.length;
      if (value.formatting?.vMerge === "continue") {
        const above = previous.get(start);
        expect(above?.end).toBe(start + span);
        expect(
          above?.cell.formatting?.vMerge === "restart" ||
            above?.cell.formatting?.vMerge === "continue",
        ).toBe(true);
      }
      current.set(start, { end: start + span, cell: value });
      for (let column = 0; column < span; column++) result.push(value);
    }
    for (let column = 0; column < (row.formatting?.gridAfter ?? 0); column++)
      result.push(null);
    width ??= result.length;
    expect(result.length).toBe(width);
    previous = current;
    return result;
  });
};
// A row an edit leaves nothing of its own to start, only merges from above,
// goes with the edit: no reader can hold a row of continuations.
const startsACell = (row: readonly (TableCell | null)[]) =>
  row.some(
    (value) => value !== null && value.formatting?.vMerge !== "continue",
  );
const withoutClosedRows = (
  before: readonly (TableCell | null)[][],
  after: (TableCell | null)[][],
) =>
  after.filter(
    (row, index) => !startsACell(before.at(index) ?? []) || startsACell(row),
  );
const payloads = (slots: (TableCell | null)[][]) =>
  slots.map((row) => row.map((value) => value?.content ?? null));
const check = (document: Document) => {
  expect(contractViolation(document)).toBeUndefined();
  const ids: string[] = [];
  const walk = (blocks: readonly BlockContent[]) => {
    for (const block of blocks) {
      if (block.type === "paragraph" && block.paraId) ids.push(block.paraId);
      else if (block.type === "table") {
        independentSlots(block);
        for (const row of block.rows)
          for (const value of row.cells) walk(value.content);
      } else if (block.type === "blockSdt" || block.type === "blockCustomXml")
        walk(block.content);
    }
  };
  walk(document.package.document.content);
  expect(new Set(ids).size).toBe(ids.length);
  // Model and wire serialization are independent: either can lose data while the snapshot inverse still passes.
  expect(JSON.parse(JSON.stringify(document))).toStrictEqual(document);
};
const applied = (document: Document, op: DocumentOp) => {
  const snapshot = structuredClone(document);
  const wire = JSON.parse(JSON.stringify(toOpEnvelope(op)));
  expect(wire.op).toStrictEqual(op);
  const result = applyDocumentOp(document, wire.op);
  if (result.isErr()) throw result.error;
  check(result.value.document);
  const inverse = applyDocumentOps(result.value.document, result.value.inverse);
  if (inverse.isErr()) throw inverse.error;
  expect(inverse.value.document).toStrictEqual(snapshot);
  expect(document).toStrictEqual(snapshot);
  return result.value;
};
const refused = (document: Document, op: DocumentOp, reason: string) => {
  const snapshot = structuredClone(document);
  const result = applyDocumentOp(document, op);
  if (result.isOk()) throw new Error(`${op.type} must refuse ${reason}.`);
  expect(result.error.reason).toBe(reason);
  expect(document).toStrictEqual(snapshot);
};
const geometry = fc.record({
  rows: fc.integer({ min: 2, max: 4 }),
  before: fc.boolean(),
  after: fc.boolean(),
  span: fc.boolean(),
  nested: fc.boolean(),
  vertical: fc.boolean(),
});
type Geometry = ReturnType<typeof geometry.generate>["value"];
const fixture = ({ rows, before, after, span, nested, vertical }: Geometry) => {
  const table: Table = {
    type: "table",
    columnWidths: Array.from(
      { length: 3 + Number(before) + Number(after) },
      () => 900,
    ),
    rows: Array.from({ length: rows }, (_, rowIndex): TableRow => {
      const cells = span
        ? [cell(0x100 + rowIndex * 16, 2), cell(0x102 + rowIndex * 16)]
        : [
            cell(0x100 + rowIndex * 16),
            cell(0x101 + rowIndex * 16),
            cell(0x102 + rowIndex * 16),
          ];
      const first = cells.at(0);
      if (!first) throw new Error("Fixture first cell missing.");
      if (vertical)
        first.formatting = {
          ...first.formatting,
          vMerge: rowIndex === 0 ? "restart" : "continue",
        };
      if (nested)
        first.content.push(
          {
            type: "table",
            columnWidths: [300],
            rows: [{ type: "tableRow", cells: [cell(0x1000 + rowIndex)] }],
          },
          paragraph(0x2000 + rowIndex),
        );
      return {
        type: "tableRow",
        formatting: { gridBefore: Number(before), gridAfter: Number(after) },
        cells,
      };
    }),
  };
  return documentOf(table);
};

const insertionOracle = (table: Table, column: number, firstId: number) => {
  const expected = independentSlots(table);
  const newBlockIds: string[] = [];
  for (const [rowIndex, row] of expected.entries()) {
    const before = table.rows.at(rowIndex)?.formatting?.gridBefore ?? 0;
    const end =
      row.length - (table.rows.at(rowIndex)?.formatting?.gridAfter ?? 0);
    const left = row.at(column - 1);
    const right = row.at(column);
    let added: TableCell | null;
    if (column < before || column > end) added = null;
    else if (
      column > before &&
      column < end &&
      left === right &&
      left !== null &&
      left !== undefined
    )
      added = left;
    else {
      const paraId = id(firstId + newBlockIds.length);
      newBlockIds.push(paraId);
      added = {
        type: "tableCell",
        content: [{ type: "paragraph", paraId, content: [] }],
      };
    }
    row.splice(column, 0, added);
  }
  return { expected: payloads(expected), newBlockIds };
};

describe("independent table forward oracles", () => {
  test(
    "absolute columns keep positive twips and conserve the available width",
    async () => {
      const twips = fc.integer({ min: 1, max: 6000 });
      await assertProperty(
        fc.property(
          fc.array(twips, { minLength: 1, maxLength: 8 }),
          twips,
          fc.integer({ min: 1, max: 3 }),
          fc.nat(),
          (columnWidths, width, count, seed) => {
            const total = columnWidths.reduce((sum, w) => sum + w, 0);
            const target = Math.max(total, columnWidths.length + count);
            const table: Table = {
              type: "table",
              columnWidths,
              formatting: { width: { type: "dxa", value: target } },
              rows: [
                {
                  type: "tableRow",
                  cells: columnWidths.map((_, i) => cell(10 + i)),
                },
              ],
            };
            const result = applied(documentOf(table), {
              ...address(targetOf(table)),
              type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
              column: seed % (columnWidths.length + 1),
              width,
              count,
              newBlockIds: Array.from({ length: count }, (_, i) => id(100 + i)),
            });
            const fitted = tableOf(result.document).columnWidths ?? [];
            expect(fitted).toHaveLength(columnWidths.length + count);
            expect(fitted.every((w) => Number.isSafeInteger(w) && w > 0)).toBe(
              true,
            );
            expect(fitted.reduce((sum, w) => sum + w, 0)).toBe(target);
          },
        ),
        {
          numRuns: NUM_RUNS,
          id: "absolute columns keep positive twips and conserve the available width",
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test("inserted columns share the absolute grid across spans and omitted cells", () => {
    const borders = { top: { style: "single", size: 8 } } as const;
    const table: Table = {
      type: "table",
      formatting: { width: { type: "dxa", value: 3001 } },
      columnWidths: [1000, 1000, 1001],
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              ...cell(10),
              formatting: { width: { type: "dxa", value: 1000 } },
            },
            {
              ...cell(11),
              formatting: { borders, width: { type: "dxa", value: 1000 } },
            },
            {
              ...cell(12),
              formatting: { width: { type: "pct", value: 1500 } },
            },
          ],
        },
        {
          type: "tableRow",
          cells: [
            {
              ...cell(20),
              formatting: { gridSpan: 2, width: { type: "dxa", value: 2000 } },
            },
            cell(21),
          ],
        },
        {
          type: "tableRow",
          formatting: {
            gridBefore: 1,
            widthBefore: { type: "dxa", value: 1000 },
          },
          cells: [
            {
              ...cell(30),
              formatting: { width: { type: "dxa", value: 1000 } },
            },
            cell(31),
          ],
        },
      ],
    };
    const result = applied(documentOf(table), {
      ...address(targetOf(table)),
      type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
      column: 1,
      width: 1000,
      newBlockIds: [id(100), id(101)],
    });
    const updated = tableOf(result.document);
    expect(updated.columnWidths).toEqual([750, 750, 750, 751]);
    const [top, spanning, omitted] = updated.rows;
    expect(top?.cells.at(0)?.formatting?.width?.value).toBe(750);
    expect(top?.cells.at(1)?.formatting).toEqual({ borders });
    expect(top?.cells.at(2)?.formatting?.width?.value).toBe(750);
    expect(top?.cells.at(3)?.formatting?.width).toEqual({
      type: "pct",
      value: 1500,
    });
    expect(spanning?.cells.at(0)?.formatting).toMatchObject({
      gridSpan: 3,
      width: { type: "dxa", value: 2250 },
    });
    expect(omitted?.formatting?.widthBefore?.value).toBe(750);
    expect(omitted?.cells.at(0)?.formatting?.borders).toBeUndefined();
    expect(omitted?.cells.at(1)?.formatting?.width?.value).toBe(750);
  });

  test.each(["accept", "reject"] as const)(
    "a geometry group ignores a revision on another table (%s)",
    (decision) => {
      const table: Table = {
        type: "table",
        columnWidths: [1200, 1200],
        rows: [
          { type: "tableRow", cells: [cell(10, 2)] },
          { type: "tableRow", cells: [cell(20), cell(21)] },
        ],
      };
      const pending = applyDocumentOp(documentOf(table), {
        type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
        ...address(targetOf(table)),
        column: 0,
        revision: {
          id: 100_000,
          author: "Reviewer",
          date: "2026-11-26T00:00:00Z",
        },
        newIds: { revision: [100_001, 100_002, 100_003] },
      }).unwrap().document;
      const tracked = tableOf(pending);
      const grid = tracked.formatting?.gridChange;
      const group = grid?.geometryChange;
      if (grid === undefined || group === undefined)
        throw new Error("Fixture geometry missing.");
      const foreignId = 200_000;
      const updatedTracked: Table = {
        ...tracked,
        formatting: {
          ...tracked.formatting,
          gridChange: {
            ...grid,
            geometryChange: {
              ...group,
              revisionIds: [...group.revisionIds, foreignId],
            },
          },
        },
      };
      const foreignTable: Table = {
        type: "table",
        columnWidths: [2400],
        formatting: {
          gridChange: { id: foreignId, columns: [1800].map(gridColumnOf) },
        },
        rows: [{ type: "tableRow", cells: [cell(30)] }],
      };
      const edited: Document = {
        ...pending,
        package: {
          ...pending.package,
          document: {
            ...pending.package.document,
            content: [
              ...pending.package.document.content
                .slice(0, -1)
                .map((block) => (block === tracked ? updatedTracked : block)),
              foreignTable,
              ...pending.package.document.content.slice(-1),
            ],
          },
        },
      };

      const resolved = applyDocumentOp(edited, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [foreignId],
        decision,
      }).unwrap().document;
      expect(tableOf(resolved)).toStrictEqual(updatedTracked);
      const foreign = resolved.package.document.content.at(-2);
      if (foreign?.type !== "table") throw new Error("Fixture table missing.");
      expect(foreign.formatting?.gridChange).toBeUndefined();
    },
  );

  test(
    "column edits preserve every surviving slot, including vertical owners, spans, omissions and nested contents",
    async () => {
      // Width-only assertions admit dropping whole cells. The oracle checks every surviving physical payload.
      await assertProperty(
        fc.property(geometry, fc.nat(), (shape, seed) => {
          const document = fixture(shape);
          const table = tableOf(document);
          const width = table.columnWidths?.length ?? 0;
          const column = seed % width;
          const original = independentSlots(table);
          const spliced = independentSlots(table);
          for (const row of spliced) row.splice(column, 1);
          const expected = withoutClosedRows(original, spliced);
          const deletion = applied(document, {
            ...address(targetOf(table)),
            type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
            column,
          });
          expect(
            payloads(independentSlots(tableOf(deletion.document))),
          ).toStrictEqual(payloads(expected));
          expect(tableOf(deletion.document).columnWidths).toEqual(
            Array.from({ length: width - 1 }, () => 900),
          );
          const insertion = insertionOracle(table, column, 0x3000);
          const inserted = applied(document, {
            ...address(targetOf(table)),
            type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
            column,
            width: 1200,
            newBlockIds: insertion.newBlockIds,
          });
          expect(
            payloads(independentSlots(tableOf(inserted.document))),
          ).toStrictEqual(insertion.expected);
          expect(tableOf(inserted.document).columnWidths).toEqual([
            ...Array.from({ length: column }, () => 900),
            1200,
            ...Array.from({ length: width - column }, () => 900),
          ]);
        }),
        {
          numRuns: NUM_RUNS,
          id: "column edits preserve every surviving slot, including vertical owners, spans, omissions and nested contents",
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "multi-step changes match an independent slot oracle after every forward step",
    async () => {
      // Final rollback permits paired errors. Intermediate payload checks prevent an insertion/deletion pair masking lost data.
      await assertProperty(
        fc.property(
          geometry,
          fc.array(fc.integer({ min: 0, max: 5 }), {
            minLength: 3,
            maxLength: 10,
          }),
          (shape, steps) => {
            let document = fixture(shape);
            const original = structuredClone(document);
            const inverses: (readonly DocumentOp[])[] = [];
            for (const [step, kind] of steps.entries()) {
              const table = tableOf(document);
              const target = address(targetOf(table));
              const width = independentSlots(table).at(0)?.length ?? 0;
              let expected = payloads(independentSlots(table));
              let op: DocumentOp;
              switch (kind) {
                case 0: {
                  const column = step % (width + 1);
                  const insertion = insertionOracle(
                    table,
                    column,
                    0x4000 + step * 16,
                  );
                  expected = insertion.expected;
                  op = {
                    ...target,
                    type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
                    column,
                    width: 700,
                    newBlockIds: insertion.newBlockIds,
                  };
                  break;
                }
                case 1:
                  op = {
                    ...target,
                    type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
                    columnWidths: Array.from(
                      { length: width },
                      () => 800 + step,
                    ),
                  };
                  break;
                case 2:
                  op = {
                    type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
                    story: target.story,
                    cells: [
                      {
                        blockId: target.blockId,
                        patch: { verticalAlign: "bottom", fitText: true },
                      },
                    ],
                  };
                  break;
                case 3:
                  op = {
                    ...target,
                    type: DOCUMENT_OP_TYPES.SET_ROW_PROPS,
                    patch: { hidden: true, cantSplit: true },
                  };
                  break;
                case 4:
                  op = {
                    ...target,
                    type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
                    patch: { styleId: `forward-${step}`, layout: "autofit" },
                  };
                  break;
                default: {
                  const column = width - 1;
                  const rowCanDelete = table.rows.every(
                    (row) =>
                      (row.formatting?.gridAfter ?? 0) > 0 ||
                      row.cells.length > 1 ||
                      oracleSpan(row.cells.at(-1)?.formatting?.gridSpan) > 1,
                  );
                  if (rowCanDelete && width > 2) {
                    const unchanged = independentSlots(table);
                    const spliced = independentSlots(table);
                    for (const row of spliced) row.splice(column, 1);
                    expected = payloads(withoutClosedRows(unchanged, spliced));
                    op = {
                      ...target,
                      type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
                      column,
                    };
                  } else
                    op = {
                      ...target,
                      type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
                      columnWidths: Array.from(
                        { length: width },
                        () => 1300 + step,
                      ),
                    };
                }
              }
              const result = applied(document, op);
              expect(
                payloads(independentSlots(tableOf(result.document))),
              ).toStrictEqual(expected);
              const after = tableOf(result.document);
              switch (op.type) {
                case DOCUMENT_OP_TYPES.SET_TABLE_GRID:
                  expect(after.columnWidths).toStrictEqual(op.columnWidths);
                  break;
                case DOCUMENT_OP_TYPES.SET_CELL_PROPS:
                  expect(
                    after.rows.at(0)?.cells.at(0)?.formatting?.fitText,
                  ).toBe(true);
                  break;
                case DOCUMENT_OP_TYPES.SET_ROW_PROPS:
                  expect(after.rows.at(0)?.formatting?.hidden).toBe(true);
                  break;
                case DOCUMENT_OP_TYPES.SET_TABLE_PROPS:
                  expect(after.formatting?.styleId).toBe(`forward-${step}`);
                  break;
              }
              inverses.push(result.inverse);
              document = result.document;
            }
            const undone = applyDocumentOps(
              document,
              inverses.reverse().flat(),
            );
            if (undone.isErr()) throw undone.error;
            expect(undone.value.document).toStrictEqual(original);
          },
        ),
        {
          numRuns: NUM_RUNS,
          id: "multi-step changes match an independent slot oracle after every forward step",
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "mixed-chain merges preserve nested content; splits preserve owners across columns and rows",
    async () => {
      // A merge that drops continuation/nested content passes snapshot restoration. Pin every moved block and new empty slot.
      await assertProperty(
        fc.property(geometry, (shape) => {
          // The merge leaves each row its last column, so every row keeps a
          // cell it starts and stays.
          const document = fixture({ ...shape, vertical: true });
          const table = tableOf(document);
          const left = Number(shape.before);
          const content = table.rows.flatMap((row) =>
            row.cells.slice(0, -1).flatMap((value) => value.content),
          );
          const merged = applied(document, {
            ...address(targetOf(table)),
            type: DOCUMENT_OP_TYPES.MERGE_CELLS,
            top: 0,
            bottom: shape.rows,
            left,
            right: left + 2,
            newBlockIds: Array.from({ length: shape.rows - 1 }, (_, index) =>
              id(0x5000 + index),
            ),
          });
          const mergedTable = tableOf(merged.document);
          const mergeExpected = table.rows.map((_, rowIndex) => {
            const blocks =
              rowIndex === 0
                ? content
                : [
                    {
                      type: "paragraph",
                      paraId: id(0x5000 + rowIndex - 1),
                      content: [],
                    },
                  ];
            return [
              ...Array.from({ length: left }, () => null),
              blocks,
              blocks,
              table.rows.at(rowIndex)?.cells.at(-1)?.content ?? [],
              ...Array.from({ length: Number(shape.after) }, () => null),
            ];
          });
          expect(payloads(independentSlots(mergedTable))).toStrictEqual(
            mergeExpected,
          );
          for (const [rowIndex, row] of mergedTable.rows.entries()) {
            expect(row.cells.length).toBe(2);
            expect(row.cells.at(0)?.formatting?.gridSpan).toBe(2);
            expect(row.cells.at(0)?.formatting?.vMerge).toBe(
              rowIndex === 0 ? "restart" : "continue",
            );
          }
          // Splitting the merge gives each row its own cells again: the
          // first keeps the row's content and identity, the rest are new.
          const owner = mergedTable.rows.at(0)?.cells.at(0)?.content.at(0);
          if (owner?.type !== "paragraph" || !owner.paraId)
            throw new Error("Merged owner paragraph missing.");
          const unmerged = tableOf(
            applied(merged.document, {
              ...address(owner.paraId),
              type: DOCUMENT_OP_TYPES.SPLIT_CELL,
              newBlockIds: Array.from({ length: shape.rows }, (_, index) =>
                id(0x7000 + index),
              ),
            }).document,
          );
          const unmergedExpected = mergedTable.rows.map((row, rowIndex) =>
            Array.from({ length: left }, (): unknown => null).concat(
              [
                row.cells.at(0)?.content ?? [],
                [
                  {
                    type: "paragraph",
                    paraId: id(0x7000 + rowIndex),
                    content: [],
                  },
                ],
                row.cells.at(1)?.content ?? [],
              ],
              Array.from({ length: Number(shape.after) }, () => null),
            ),
          );
          expect(payloads(independentSlots(unmerged))).toStrictEqual(
            unmergedExpected,
          );
          for (const row of unmerged.rows)
            for (const value of row.cells) {
              expect(oracleSpan(value.formatting?.gridSpan)).toBe(1);
              expect(value.formatting?.vMerge).toBeUndefined();
            }
          const horizontalDocument = fixture({ ...shape, vertical: false });
          const horizontalTable = tableOf(horizontalDocument);
          const horizontalMerge = applied(horizontalDocument, {
            ...address(targetOf(horizontalTable)),
            type: DOCUMENT_OP_TYPES.MERGE_CELLS,
            top: 0,
            bottom: 1,
            left,
            right: left + 3,
            newBlockIds: [],
          });
          const horizontalMerged = tableOf(horizontalMerge.document);
          const split = applied(horizontalMerge.document, {
            ...address(targetOf(horizontalMerged)),
            type: DOCUMENT_OP_TYPES.SPLIT_CELL,
            newBlockIds: [id(0x6000), id(0x6001)],
          });
          const splitExpected = payloads(independentSlots(horizontalMerged));
          splitExpected.splice(0, 1, [
            ...Array.from({ length: left }, () => null),
            horizontalMerged.rows.at(0)?.cells.at(0)?.content ?? [],
            [{ type: "paragraph", paraId: id(0x6000), content: [] }],
            [{ type: "paragraph", paraId: id(0x6001), content: [] }],
            ...Array.from({ length: Number(shape.after) }, () => null),
          ]);
          const after = tableOf(split.document);
          expect(payloads(independentSlots(after))).toStrictEqual(
            splitExpected,
          );
          for (const value of after.rows.at(0)?.cells ?? []) {
            expect(oracleSpan(value.formatting?.gridSpan)).toBe(1);
            expect(value.formatting?.vMerge).toBeUndefined();
          }
          const restored = applied(split.document, {
            ...address(targetOf(after)),
            type: DOCUMENT_OP_TYPES.SET_TABLE,
            expected: after,
            table,
          });
          expect(restored.document).toStrictEqual(document);
        }),
        {
          numRuns: NUM_RUNS,
          id: "mixed-chain merges preserve nested content; splits preserve owners across columns and rows",
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test(
    "nonrectangular merge selections refuse their exact reasons, and a deletion taking every cell removes the table",
    async () => {
      // A fixture with no omissions cannot detect clipped-grid merges; asymmetric rows and active omissions close that gap.
      await assertProperty(
        fc.property(geometry, (shape) => {
          const document = fixture({
            ...shape,
            before: true,
            after: true,
            span: true,
            vertical: true,
          });
          const table = tableOf(document);
          const ops = [
            {
              ...address(targetOf(table)),
              type: DOCUMENT_OP_TYPES.MERGE_CELLS,
              top: 0,
              bottom: shape.rows,
              left: 0,
              right: 4,
              newBlockIds: [],
            },
            {
              ...address(targetOf(table)),
              type: DOCUMENT_OP_TYPES.MERGE_CELLS,
              top: 0,
              bottom: shape.rows,
              left: 2,
              right: 4,
              newBlockIds: [],
            },
            {
              ...address(targetOf(table)),
              type: DOCUMENT_OP_TYPES.MERGE_CELLS,
              top: 0,
              bottom: 1,
              left: 1,
              right: 4,
              newBlockIds: [],
            },
          ] as const satisfies readonly DocumentOp[];
          for (const op of ops)
            refused(
              document,
              op,
              DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
            );
          const sparse: Table = {
            type: "table",
            columnWidths: [900, 900, 900],
            rows: [
              {
                type: "tableRow",
                formatting: { gridBefore: 1, gridAfter: 1 },
                cells: [cell(0x100)],
              },
            ],
          };
          // The column holds every cell the table has: removing it removes
          // the table.
          const emptied = applyDocumentOp(documentOf(sparse), {
            ...address(id(0x100)),
            type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
            column: 1,
          });
          expect(
            emptied
              .unwrap()
              .document.package.document.content.some(
                (block) => block.type === "table",
              ),
          ).toBe(false);
        }),
        {
          numRuns: NUM_RUNS,
          id: "nonrectangular merge selections refuse their exact reasons, and a deletion taking every cell removes the table",
        },
      );
    },
    propertyTestTimeout(30_000),
  );

  test("topology edits preserve indexed markup and refuse conflicting reviews", () => {
    // Different op-specific guards can assign different reasons to the same cause; exercise every affected family.
    const counts = new Map<string, number>();
    for (const cause of ["markup", "review"] as const) {
      const document = fixture({
        rows: 2,
        before: false,
        after: false,
        span: true,
        nested: true,
        vertical: false,
      });
      const table = tableOf(document);
      const target = address(targetOf(table));
      // Markup a row keeps beside its cells, counted by the cells before it.
      if (cause === "markup") {
        const first = table.rows[0];
        if (first === undefined) throw new Error("The fixture has rows.");
        table.rows[0] = {
          ...first,
          preserved: {
            children: [{ index: 1, xml: '<opaque xmlns="urn:fixture"/>' }],
          },
        };
      } else
        table.propertyChanges = [
          {
            type: "tablePropertyChange",
            info: { id: 42, author: "Reviewer", date: "2026-10-02T10:00:00Z" },
            previousFormatting: { layout: "fixed" },
          },
        ];
      const operations = [
        {
          ...target,
          type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
          column: 0,
          width: 900,
          newBlockIds: [id(0xa000), id(0xa001)],
        },
        { ...target, type: DOCUMENT_OP_TYPES.DELETE_COLUMN, column: 2 },
        {
          ...target,
          type: DOCUMENT_OP_TYPES.MERGE_CELLS,
          top: 0,
          bottom: 1,
          left: 0,
          right: 3,
          newBlockIds: [],
        },
        {
          ...target,
          type: DOCUMENT_OP_TYPES.SPLIT_CELL,
          newBlockIds: [id(0xa000)],
        },
      ] as const satisfies readonly DocumentOp[];
      for (const op of operations) {
        if (cause === "markup") {
          const edited = tableOf(applied(document, op).document);
          expect(
            edited.rows.at(0)?.preserved?.children?.map(({ xml }) => xml),
          ).toEqual(['<opaque xmlns="urn:fixture"/>']);
          continue;
        }
        const reason = DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE;
        refused(
          document,
          {
            ...op,
            revision: {
              id: 0xb000,
              author: "Reviewer",
              date: "2026-10-02T10:00:00Z",
            },
          },
          reason,
        );
        counts.set(reason, (counts.get(reason) ?? 0) + 1);
      }
    }
    expect(counts.get(DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE)).toBe(
      4,
    );
    expect(counts.size).toBe(1);
  });

  test(
    "tracked columns resolve captured row gaps to their direct edit or their authored positions",
    async () => {
      await assertProperty(
        fc.property(fc.boolean(), fc.nat(3), fc.nat(3), (insert, slot, gap) => {
          const document = fixture({
            rows: 2,
            before: false,
            after: false,
            span: false,
            nested: false,
            vertical: false,
          });
          const table = tableOf(document);
          const marker = {
            index: gap,
            xml: '<w:proofErr w:type="spellStart"/>',
          };
          for (const row of table.rows) row.preserved = { children: [marker] };
          const column = insert ? slot : slot % 3;
          const target = address(targetOf(table));
          const op = insert
            ? ({
                ...target,
                type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
                column,
                width: 900,
                newBlockIds: insertionOracle(table, column, 0xa000).newBlockIds,
              } satisfies DocumentOp)
            : ({
                ...target,
                type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
                column,
              } satisfies DocumentOp);
          const direct = applied(document, op);
          const shifted =
            gap + (insert ? Number(column <= gap) : -Number(column < gap));
          for (const row of tableOf(direct.document).rows) {
            expect(row.preserved?.children).toEqual([
              { ...marker, index: shifted },
            ]);
          }
          const tracked = applyDocumentOp(document, {
            ...op,
            revision: {
              id: 100_000,
              author: "Reviewer",
              date: "2026-11-26T00:00:00Z",
            },
            newIds: {
              revision: Array.from(
                { length: 16 },
                (_, index) => 100_001 + index,
              ),
            },
          }).unwrap();
          expect(contractViolation(tracked.document)).toBeUndefined();
          expect(
            applyDocumentOps(tracked.document, tracked.inverse).unwrap()
              .document,
          ).toStrictEqual(document);
          for (const decision of ["accept", "reject"] as const) {
            const resolution = applied(tracked.document, {
              type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
              story: OP_STORIES.MAIN,
              revisionIds: tracked.revisions,
              decision,
            });
            expect(resolution.document).toStrictEqual(
              decision === "accept" ? direct.document : document,
            );
          }
        }),
        { numRuns: 30, id: "tracked columns relocate captured cell gaps" },
      );
    },
    propertyTestTimeout(10_000),
  );

  test(
    "tracked grid edits restore spans, omissions and unmeasured widths",
    async () => {
      await assertProperty(
        fc.property(
          fc.constantFrom("span", "leading", "trailing", "resize"),
          fc.integer({ min: 2, max: 6 }),
          fc.boolean(),
          (kind, width, measured) => {
            const rows = [0x100, 0x200].map((value) => {
              const row: TableRow = {
                type: "tableRow",
                cells: [cell(value, kind === "span" ? width : width - 1)],
              };
              if (kind === "leading") row.formatting = { gridBefore: 1 };
              if (kind === "trailing") row.formatting = { gridAfter: 1 };
              return row;
            });
            const table: Table = {
              type: "table",
              rows,
              ...(measured && kind !== "resize"
                ? { columnWidths: Array.from({ length: width }, () => 800) }
                : {}),
            };
            const document = documentOf(table);
            const target = address(targetOf(table));
            const op =
              kind === "resize"
                ? ({
                    ...target,
                    type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
                    columnWidths: Array.from({ length: width - 1 }, () => 900),
                  } satisfies DocumentOp)
                : ({
                    ...target,
                    type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
                    column: kind === "trailing" ? width - 1 : 0,
                  } satisfies DocumentOp);
            const direct = applied(document, op);
            const pending = applyDocumentOp(document, {
              ...op,
              revision: {
                id: 100_000,
                author: "Reviewer",
                date: "2026-11-26T00:00:00Z",
              },
              newIds: { revision: [100_001, 100_002, 100_003] },
            }).unwrap();
            const pendingTable = tableOf(pending.document);
            expect(
              pendingTable.formatting?.gridChange?.columns.map(gridColumnWidth),
            ).toHaveLength(kind === "resize" ? width - 1 : width);
            for (const row of pendingTable.rows) {
              if (kind === "span")
                expect(
                  row.cells.at(0)?.propertyChanges?.at(0)?.previousFormatting,
                ).toEqual({ gridSpan: width });
              if (kind === "leading" || kind === "trailing")
                expect(row.propertyChanges?.at(0)?.previousFormatting).toEqual(
                  kind === "leading" ? { gridBefore: 1 } : { gridAfter: 1 },
                );
            }
            expect(
              applyDocumentOps(pending.document, pending.inverse).unwrap()
                .document,
            ).toStrictEqual(document);
            for (const decision of ["accept", "reject"] as const) {
              const resolved = applyDocumentOp(pending.document, {
                type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
                story: OP_STORIES.MAIN,
                revisionIds: pending.revisions,
                decision,
              }).unwrap();
              expect(resolved.document).toStrictEqual(
                decision === "accept" ? direct.document : document,
              );
              expect(
                applyDocumentOps(resolved.document, resolved.inverse).unwrap()
                  .document,
              ).toStrictEqual(pending.document);
            }
          },
        ),
        {
          numRuns: 60,
          id: "tracked grid edits restore spans, omissions and unmeasured widths",
        },
      );
    },
    propertyTestTimeout(10_000),
  );

  test("edits and table snapshots respect the shared grid width limit", () => {
    const row = {
      type: "tableRow",
      formatting: { gridAfter: MAX_TABLE_GRID_COLUMNS - 1 },
      cells: [cell(10)],
    } satisfies TableRow;
    const table = {
      type: "table",
      rows: [row],
    } satisfies Table;
    const document = documentOf(table);
    expect(contractViolation(document)).toBeUndefined();
    const target = address(targetOf(table));
    const insert = {
      ...target,
      type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
      column: 0,
      width: 900,
      newBlockIds: [id(11)],
    } as const;
    const narrower = documentOf({
      ...table,
      rows: [{ ...row, formatting: { gridAfter: MAX_TABLE_GRID_COLUMNS - 2 } }],
    });
    const expanded = applied(narrower, insert);
    expect(independentSlots(tableOf(expanded.document)).at(0)).toHaveLength(
      MAX_TABLE_GRID_COLUMNS,
    );
    refused(document, insert, DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH);
    refused(
      document,
      {
        ...target,
        type: DOCUMENT_OP_TYPES.SET_TABLE,
        expected: table,
        table: {
          ...table,
          rows: [{ ...row, formatting: { gridAfter: MAX_TABLE_GRID_COLUMNS } }],
        },
      },
      DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
    );
  });

  test("a direct column range deletion narrows both sides of an earlier grid revision", () => {
    const table: Table = {
      type: "table",
      columnWidths: [400, 500, 600, 700],
      formatting: {
        gridChange: { id: 81, columns: [410, 510, 610, 710].map(gridColumnOf) },
      },
      rows: [
        { type: "tableRow", cells: [cell(10), cell(11), cell(12), cell(13)] },
      ],
    };
    const document = documentOf(table);
    const changed = applied(document, {
      ...address(targetOf(table)),
      type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
      column: 1,
      count: 2,
    });
    const edited = tableOf(changed.document);
    expect(edited.columnWidths).toEqual([400, 700]);
    expect(edited.formatting?.gridChange?.columns.map(gridColumnWidth)).toEqual(
      [410, 710],
    );
    const rejected = applied(changed.document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [81],
      decision: "reject",
    });
    expect(tableOf(rejected.document).columnWidths).toEqual([410, 710]);
  });

  test(
    "mixed column deletions keep vertical merges aligned in both review outcomes",
    async () => {
      await assertProperty(
        fc.property(
          fc.boolean(),
          fc.boolean(),
          fc.integer({ min: 3, max: 6 }),
          fc.integer({ min: 1, max: 2 }),
          (measured, omitted, width, count) => {
            const table: Table = {
              type: "table",
              ...(measured
                ? { columnWidths: Array.from({ length: width + 1 }, () => 900) }
                : {}),
              rows: [
                {
                  type: "tableRow",
                  cells: [
                    cell(0x100, width),
                    { ...cell(0x101), formatting: { vMerge: "restart" } },
                  ],
                },
                {
                  type: "tableRow",
                  cells: [
                    cell(0x200),
                    cell(0x201, width - 1),
                    { ...cell(0x202), formatting: { vMerge: "continue" } },
                  ],
                },
                {
                  type: "tableRow",
                  ...(omitted ? { formatting: { gridBefore: 1 } } : {}),
                  cells: [
                    cell(0x300, width - Number(omitted)),
                    { ...cell(0x301), formatting: { vMerge: "continue" } },
                  ],
                },
              ],
            };
            const document = documentOf(table);
            const op = {
              type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
              ...address(targetOf(table)),
              column: 0,
              count,
            } satisfies DocumentOp;
            const direct = applied(document, op);
            const pending = applyDocumentOp(document, {
              ...op,
              revision: {
                id: 100_000,
                author: "Reviewer",
                date: "2026-11-26T00:00:00Z",
              },
              newIds: {
                revision: Array.from(
                  { length: 6 },
                  (_, index) => 100_001 + index,
                ),
              },
            }).unwrap();
            const tracked = tableOf(pending.document);
            const group = tracked.formatting?.gridChange?.geometryChange;
            const deleted = tracked.rows.at(1)?.cells.at(0)?.structuralChange;
            if (group === undefined || deleted?.type !== "tableCellDeletion")
              throw new Error("Selected cell was not recorded.");
            expect(
              tracked.rows.at(0)?.cells.at(0)?.propertyChanges?.at(0)
                ?.previousFormatting?.gridSpan,
            ).toBe(width);
            expect(contractViolation(pending.document)).toBeUndefined();
            expect(
              applyDocumentOps(pending.document, pending.inverse).unwrap()
                .document,
            ).toStrictEqual(document);
            for (const decision of ["accept", "reject"] as const) {
              const resolved = applyDocumentOp(pending.document, {
                type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
                story: OP_STORIES.MAIN,
                revisionIds: Array.from(
                  { length: group.revisionIds.length + 1 },
                  () => deleted.info.id,
                ),
                decision,
              }).unwrap();
              expect(resolved.document).toStrictEqual(
                decision === "accept" ? direct.document : document,
              );
              expect(
                applyDocumentOps(resolved.document, resolved.inverse).unwrap()
                  .document,
              ).toStrictEqual(pending.document);
            }
          },
        ),
        {
          numRuns: 40,
          id: "mixed column deletions keep vertical merges aligned in both review outcomes",
        },
      );
    },
    propertyTestTimeout(10_000),
  );

  test(
    "a tracked horizontal merge accepts source paragraph identities at their new locations",
    async () => {
      await assertProperty(
        fc.property(
          fc.boolean(),
          fc.integer({ min: 2, max: 6 }),
          fc.boolean(),
          fc.boolean(),
          (measured, width, movesText, emptyOwner) => {
            const table: Table = {
              type: "table",
              ...(measured
                ? { columnWidths: Array.from({ length: width + 1 }, () => 900) }
                : {}),
              rows: [
                {
                  type: "tableRow",
                  cells: [
                    {
                      type: "tableCell",
                      content: [
                        emptyOwner
                          ? {
                              type: "paragraph",
                              paraId: id(0x100),
                              content: [],
                            }
                          : paragraph(0x100),
                      ],
                    },
                    ...Array.from(
                      { length: width - 1 },
                      (_, index): TableCell => ({
                        type: "tableCell",
                        content: [
                          movesText
                            ? paragraph(0x200 + index)
                            : {
                                type: "paragraph",
                                paraId: id(0x200 + index),
                                content: [],
                              },
                        ],
                      }),
                    ),
                    cell(0x300),
                  ],
                },
              ],
            };
            const document = documentOf(table);
            const op = {
              type: DOCUMENT_OP_TYPES.MERGE_CELLS,
              ...address(targetOf(table)),
              top: 0,
              bottom: 1,
              left: 0,
              right: width,
              newBlockIds: [],
            } satisfies DocumentOp;
            const direct = applied(document, op);
            const pending = applyDocumentOp(document, {
              ...op,
              newBlockIds: movesText
                ? Array.from({ length: width - 1 }, (_, index) =>
                    id(0xa000 + index),
                  )
                : [],
              revision: {
                id: 100_000,
                author: "Reviewer",
                date: "2026-11-26T00:00:00Z",
              },
              newIds: {
                revision: Array.from(
                  { length: width + 1 + (movesText ? (width - 1) * 3 : 0) },
                  (_, index) => 100_001 + index,
                ),
              },
            }).unwrap();
            const pendingCells =
              tableOf(pending.document).rows.at(0)?.cells ?? [];
            expect(pendingCells.at(0)?.formatting?.gridSpan).toBe(width);
            expect(
              pendingCells
                .slice(1, width)
                .every(
                  (record) =>
                    record.structuralChange?.type === "tableCellDeletion",
                ),
            ).toBe(true);
            expect(
              applyDocumentOps(pending.document, pending.inverse).unwrap()
                .document,
            ).toStrictEqual(document);
            for (const decision of ["accept", "reject"] as const) {
              const resolved = applied(pending.document, {
                type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
                story: OP_STORIES.MAIN,
                revisionIds: [movesText ? 100_000 + width + 3 : 100_000],
                decision,
              });
              expect(resolved.document).toStrictEqual(
                decision === "accept" ? direct.document : document,
              );
            }
          },
        ),
        {
          numRuns: 30,
          id: "a tracked horizontal merge accepts source paragraph identities at their new locations",
        },
      );
    },
    propertyTestTimeout(10_000),
  );

  test("a merge refuses before staging more paragraph moves than DOCX can save", () => {
    const paragraphs = Array.from({ length: 320 }, (_, index) =>
      paragraph(0x200 + index),
    );
    const table = {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [cell(0x100), { type: "tableCell", content: paragraphs }],
        },
      ],
    } satisfies Table;
    const document = documentOf(table);
    const op = {
      type: DOCUMENT_OP_TYPES.MERGE_CELLS,
      ...address(targetOf(table)),
      top: 0,
      bottom: 1,
      left: 0,
      right: 2,
      newBlockIds: paragraphs.map((_block, index) => id(0xa000 + index)),
      revision: {
        id: 100_000,
        author: "Reviewer",
        date: "2026-11-27T00:00:00Z",
      },
    } satisfies DocumentOp;
    const planned = revisionIdDemand(document, op);
    expect(planned.isErr() && planned.error.message).toMatch(
      /exceeds the saved history limit/u,
    );
    const result = applyDocumentOp(document, {
      ...op,
      newIds: {
        revision: Array.from(
          {
            length: 3 * paragraphs.length + 4,
          },
          (_, index) => 100_001 + index,
        ),
      },
    });
    expect(result.isErr() && result.error.message).toMatch(
      /exceeds the saved history limit/u,
    );
  });

  test("merge review only uses the table's native paragraph move records", () => {
    const table = {
      type: "table",
      rows: [{ type: "tableRow", cells: [cell(0x100), cell(0x200)] }],
    } satisfies Table;
    const pending = structuredClone(
      applyDocumentOp(documentOf(table), {
        type: DOCUMENT_OP_TYPES.MERGE_CELLS,
        ...address(targetOf(table)),
        top: 0,
        bottom: 1,
        left: 0,
        right: 2,
        newBlockIds: [id(0xa000)],
        revision: {
          id: 100_000,
          author: "Reviewer",
          date: "2026-11-27T00:00:00Z",
        },
        newIds: {
          revision: [100_001, 100_002, 100_003, 100_004, 100_005, 100_006],
        },
      }).unwrap().document,
    );
    const tracked = tableOf(pending);
    const grid = tracked.formatting?.gridChange;
    const moved = tracked.rows.at(0)?.cells.at(0)?.content.at(1);
    if (
      grid === undefined ||
      moved?.type !== "paragraph" ||
      moved.pPrMark === undefined
    )
      throw new TypeError("Expected the moved paragraph and its mark.");
    delete moved.pPrMark;
    const group = grid.geometryChange;
    const move = group?.type === "mergeCells" ? group.moves?.at(0) : undefined;
    if (
      group?.type !== "mergeCells" ||
      move === undefined ||
      move.kind === "empty"
    )
      throw new TypeError("Expected a saved paragraph move.");
    for (const revisionId of [grid.id, move.fromRevision]) {
      const result = applyDocumentOp(pending, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [revisionId],
        decision: "accept",
      });
      expect(result.isErr() && result.error.reason).toBe(
        DOCUMENT_OP_REFUSAL_REASONS.STALE,
      );
    }

    const foreignId = 200_000;
    const updatedTracked: Table = {
      ...tracked,
      formatting: {
        ...tracked.formatting,
        gridChange: {
          ...grid,
          geometryChange: {
            ...group,
            moves: [{ ...move, destinationMark: foreignId }],
          },
        },
      },
    };
    const foreignTable: Table = {
      type: "table",
      columnWidths: [2400],
      formatting: {
        gridChange: { id: foreignId, columns: [1800].map(gridColumnOf) },
      },
      rows: [{ type: "tableRow", cells: [cell(30)] }],
    };
    const edited: Document = {
      ...pending,
      package: {
        ...pending.package,
        document: {
          ...pending.package.document,
          content: [
            ...pending.package.document.content
              .slice(0, -1)
              .map((block) => (block === tracked ? updatedTracked : block)),
            foreignTable,
            ...pending.package.document.content.slice(-1),
          ],
        },
      },
    };
    const resolved = applyDocumentOp(edited, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [foreignId],
      decision: "accept",
    }).unwrap().document;
    expect(tableOf(resolved)).toStrictEqual(updatedTracked);
    const foreign = resolved.package.document.content.at(-2);
    if (foreign?.type !== "table") throw new Error("Fixture table missing.");
    expect(foreign.formatting?.gridChange).toBeUndefined();
  });

  test("accepting a merge places a bookmark end beside its original cells", () => {
    const table = {
      type: "table",
      columnWidths: [800, 900, 1000],
      rows: [
        { type: "tableRow", cells: [cell(0x100), cell(0x101), cell(0x102)] },
        {
          type: "tableRow",
          cells: [cell(0x200), cell(0x201), cell(0x202)],
          bookmarks: [{ index: 2, marker: { type: "bookmarkEnd", id: 42 } }],
        },
      ],
    } satisfies Table;
    const document = documentOf(table);
    const preceding = document.package.document.content.at(0);
    if (preceding?.type !== "paragraph")
      throw new TypeError("Expected the preceding paragraph.");
    preceding.content.push({
      type: "bookmarkStart",
      id: 42,
      name: "MergedRows",
    });
    const merge = {
      type: DOCUMENT_OP_TYPES.MERGE_CELLS,
      ...address(targetOf(table)),
      top: 0,
      bottom: 2,
      left: 0,
      right: 2,
      newBlockIds: [id(0xa000)],
    } satisfies DocumentOp;
    const direct = applied(document, merge);
    const suggestion = {
      ...merge,
      newBlockIds: [id(0xa000), id(0xa001), id(0xa002), id(0xa003)],
      revision: {
        id: 100_000,
        author: "Reviewer",
        date: "2026-11-27T00:00:00Z",
      },
    };
    const pending = applied(document, {
      ...suggestion,
      newIds: {
        revision: Array.from(
          { length: revisionIdDemand(document, suggestion).unwrap() },
          (_, index) => 100_001 + index,
        ),
      },
    });
    const grid = tableOf(pending.document).formatting?.gridChange;
    if (grid === undefined)
      throw new TypeError("Expected pending merge geometry.");
    const accepted = applied(pending.document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [grid.id],
      decision: "accept",
    });
    const expected = tableOf(direct.document).rows.at(1)?.bookmarks;
    expect(expected?.at(0)?.index).toBe(0);
    expect(tableOf(accepted.document).rows.at(1)?.bookmarks).toStrictEqual(
      expected,
    );
  });

  test("a row-closing tracked merge replaces adjacent vertical owners exactly", () => {
    const table = {
      type: "table",
      columnWidths: [600, 600],
      rows: [
        {
          type: "tableRow",
          cells: [
            { ...cell(0x100), formatting: { vMerge: "restart" } },
            cell(0x101),
          ],
        },
        {
          type: "tableRow",
          cells: [
            { ...cell(0x200), formatting: { vMerge: "continue" } },
            { ...cell(0x201), formatting: { vMerge: "restart" } },
          ],
        },
        {
          type: "tableRow",
          cells: [
            cell(0x300),
            { ...cell(0x301), formatting: { vMerge: "continue" } },
          ],
        },
      ],
    } satisfies Table;
    const source = documentOf(table);
    const op = {
      type: DOCUMENT_OP_TYPES.MERGE_CELLS,
      ...address(id(0x101)),
      top: 0,
      bottom: 3,
      left: 1,
      right: 2,
      newBlockIds: [id(0x401), id(0x402)],
    } satisfies DocumentOp;
    const direct = applyDocumentOp(source, op).unwrap();
    const pending = applyDocumentOp(source, {
      ...op,
      newBlockIds: [id(0x401), id(0x402), id(0x403), id(0x404)],
      revision: { id: 100, author: "Reviewer", date: "2026-11-27T00:00:00Z" },
      newIds: {
        revision: [101, 102, 103, 104, 105, 106, 107, 108, 109, 110, 111],
      },
    }).unwrap();
    const grid = tableOf(pending.document).formatting?.gridChange;
    if (grid === undefined) throw new TypeError("Expected a merge revision.");
    for (const decision of ["accept", "reject"] as const) {
      const resolved = applyDocumentOp(pending.document, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [grid.id],
        decision,
      }).unwrap();
      expect(resolved.document).toStrictEqual(
        decision === "accept" ? direct.document : source,
      );
      expect(
        applyDocumentOps(resolved.document, resolved.inverse).unwrap().document,
      ).toStrictEqual(pending.document);
    }
  });

  test(
    "a tracked merge moves words across both retained and absorbed rows",
    async () => {
      await assertProperty(
        fc.property(
          fc.integer({ min: 2, max: 5 }),
          fc.integer({ min: 1, max: 4 }),
          fc.boolean(),
          (height, width, retained) => {
            const columns = width + Number(retained);
            const table: Table = {
              type: "table",
              columnWidths: Array.from({ length: columns }, () => 1000),
              rows: Array.from({ length: height }, (_, row) => ({
                type: "tableRow",
                cells: Array.from({ length: columns }, (_unused, col) =>
                  cell(0x100 + row * 16 + col),
                ),
              })),
            };
            const document = documentOf(table);
            const op = {
              type: DOCUMENT_OP_TYPES.MERGE_CELLS,
              ...address(targetOf(table)),
              top: 0,
              bottom: height,
              left: 0,
              right: width,
              newBlockIds: Array.from({ length: height - 1 }, (_, index) =>
                id(0xa000 + index),
              ),
            } satisfies DocumentOp;
            const direct = applied(document, op);
            expect(tableOf(direct.document).rows).toHaveLength(
              retained ? height : 1,
            );
            const suggested = {
              ...op,
              newBlockIds: [
                ...op.newBlockIds,
                ...Array.from({ length: height * width - 1 }, (_, index) =>
                  id(0xb000 + index),
                ),
              ],
              revision: {
                id: 100_000,
                author: "Reviewer",
                date: "2026-11-26T00:00:00Z",
              },
            } satisfies DocumentOp;
            const freshCount = revisionIdDemand(document, suggested).unwrap();
            const pending = applyDocumentOp(document, {
              ...suggested,
              newIds: {
                revision: Array.from(
                  { length: freshCount },
                  (_, index) => 100_001 + index,
                ),
              },
            }).unwrap();
            const lower = tableOf(pending.document).rows.at(1);
            const selected = retained
              ? lower?.cells.find(
                  ({ structuralChange }) =>
                    structuralChange?.type === "tableCellInsertion",
                )?.structuralChange
              : lower?.structuralChange;
            if (
              selected === undefined ||
              selected.type !==
                (retained ? "tableCellInsertion" : "tableRowDeletion")
            )
              throw new Error(
                "The merged row needs a continuation or a deletion record.",
              );
            expect(
              applyDocumentOps(pending.document, pending.inverse).unwrap()
                .document,
            ).toStrictEqual(document);
            for (const decision of ["accept", "reject"] as const) {
              const resolved = applied(pending.document, {
                type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
                story: OP_STORIES.MAIN,
                revisionIds: [selected.info.id],
                decision,
              });
              expect(resolved.document).toStrictEqual(
                decision === "accept" ? direct.document : document,
              );
            }
          },
        ),
        {
          numRuns: 20,
          id: "a tracked merge moves words across both retained and absorbed rows",
        },
      );
    },
    propertyTestTimeout(10_000),
  );

  test("a tracked merge refuses before recording more history than DOCX can save", () => {
    const width = 3300;
    const table = {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: Array.from({ length: width }, (_, index) => ({
            type: "tableCell",
            content: [
              { type: "paragraph", paraId: id(0x10000 + index), content: [] },
            ],
          })),
        },
      ],
    } satisfies Table;
    const start = 1_900_000_000;
    const result = applyDocumentOp(documentOf(table), {
      type: DOCUMENT_OP_TYPES.MERGE_CELLS,
      ...address(targetOf(table)),
      top: 0,
      bottom: 1,
      left: 0,
      right: width,
      newBlockIds: [],
      revision: { id: start, author: "Reviewer", date: "2026-11-27T00:00:00Z" },
      newIds: {
        revision: Array.from(
          { length: width + 1 },
          (_, index) => start + index + 1,
        ),
      },
    });
    expect(result.isErr() && result.error.message).toMatch(
      /exceeds the saved history limit/u,
    );
  });

  test("sparse raw identity, width and revision arrays refuse their shape before use", () => {
    // Array.every skips holes; sparse production-shaped payloads close the gap left by ordinary missing-field cases.
    const document = fixture({
      rows: 2,
      before: false,
      after: false,
      span: true,
      nested: false,
      vertical: false,
    });
    const target = address(targetOf(tableOf(document)));
    const sparseIds = [id(0xa000), id(0xa001)];
    Reflect.deleteProperty(sparseIds, "0");
    const sparseWidths = [900, 900, 900];
    Reflect.deleteProperty(sparseWidths, "1");
    const sparseRevisions = [0xb001, 0xb002, 0xb003];
    Reflect.deleteProperty(sparseRevisions, "0");
    const operations = [
      {
        ...target,
        type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
        column: 0,
        width: 900,
        newBlockIds: sparseIds,
      },
      {
        ...target,
        type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
        columnWidths: sparseWidths,
      },
      {
        ...target,
        type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
        columnWidths: [900, 950, 1000],
        revision: {
          id: 0xb000,
          author: "Reviewer",
          date: "2026-10-02T10:00:00Z",
        },
        newIds: { revision: sparseRevisions },
      },
    ] as const satisfies readonly DocumentOp[];
    for (const op of operations)
      refused(document, op, DOCUMENT_OP_REFUSAL_REASONS.INVALID_OPERATION);
  });

  test("required raw payloads refuse missing and null fields without mutation or throws", () => {
    // Typed callers hide malformed JSON. Delete required keys from otherwise valid operation-shaped values at the boundary.
    const document = fixture({
      rows: 2,
      before: false,
      after: false,
      span: true,
      nested: false,
      vertical: true,
    });
    const target = address(targetOf(tableOf(document)));
    const cases = [
      {
        op: {
          ...target,
          type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
          column: 0,
          width: 900,
          newBlockIds: [id(0x7000), id(0x7001)],
        },
        fields: ["newBlockIds", "column", "width"],
      },
      {
        op: { ...target, type: DOCUMENT_OP_TYPES.DELETE_COLUMN, column: 0 },
        fields: ["column"],
      },
      {
        op: {
          ...target,
          type: DOCUMENT_OP_TYPES.MERGE_CELLS,
          top: 0,
          bottom: 2,
          left: 0,
          right: 3,
          newBlockIds: [id(0x7000)],
        },
        fields: ["top", "bottom", "left", "right", "newBlockIds"],
      },
      {
        op: {
          ...target,
          type: DOCUMENT_OP_TYPES.SPLIT_CELL,
          newBlockIds: [id(0x7000), id(0x7001)],
        },
        fields: ["newBlockIds"],
      },
      {
        op: {
          ...target,
          type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
          columnWidths: [900, 900, 900],
        },
        fields: ["columnWidths"],
      },
      {
        op: {
          type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
          story: target.story,
          cells: [{ blockId: target.blockId, patch: { fitText: true } }],
        },
        fields: ["cells", "patch"],
      },
      {
        op: {
          ...target,
          type: DOCUMENT_OP_TYPES.SET_ROW_PROPS,
          patch: { hidden: true },
        },
        fields: ["patch"],
      },
      {
        op: {
          ...target,
          type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
          patch: { bidi: true },
        },
        fields: ["patch"],
      },
    ] as const satisfies readonly {
      op: DocumentOp;
      fields: readonly string[];
    }[];
    let refusals = 0;
    for (const { op, fields } of cases)
      for (const field of ["story", "blockId", ...fields]) {
        const missing = structuredClone(op);
        const owner = (edit: typeof op) =>
          edit.type === DOCUMENT_OP_TYPES.SET_CELL_PROPS &&
          (field === "blockId" || field === "patch")
            ? edit.cells[0]
            : edit;
        Reflect.deleteProperty(owner(missing), field);
        refused(
          document,
          missing,
          DOCUMENT_OP_REFUSAL_REASONS.INVALID_OPERATION,
        );
        const nullField = structuredClone(op);
        Reflect.set(owner(nullField), field, null);
        refused(
          document,
          nullField,
          DOCUMENT_OP_REFUSAL_REASONS.INVALID_OPERATION,
        );
        refusals += 2;
      }
    expect(refusals).toBe(
      cases.reduce((count, entry) => count + 2 * (entry.fields.length + 2), 0),
    );
  });

  test("revision id collisions refuse locally and identical tracked patches create no records", () => {
    // Package-uniqueness checks cannot detect duplicate unused ids before creation. Exercise duplicate pools explicitly.
    const document = fixture({
      rows: 2,
      before: false,
      after: false,
      span: false,
      nested: false,
      vertical: false,
    });
    const target = address(targetOf(tableOf(document)));
    const revision = {
      id: 0x8000,
      author: "Reviewer",
      date: "2026-10-02T10:00:00Z",
    };
    for (const ids of [
      [0x8001, 0x8001, 0x8002],
      [0x8000, 0x8001, 0x8002],
    ]) {
      refused(
        document,
        {
          ...target,
          type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
          column: 0,
          width: 900,
          newBlockIds: [id(0x9000), id(0x9001)],
          revision,
          newIds: { revision: ids },
        },
        DOCUMENT_OP_REFUSAL_REASONS.ID_COLLISION,
      );
    }
    const table = tableOf(document);
    const row = table.rows.at(0);
    const value = row?.cells.at(0);
    if (!row || !value) throw new Error("Fixture cell missing.");
    value.formatting = { fitText: true };
    row.formatting = { cantSplit: true };
    table.formatting = { bidi: true };
    const ops = [
      {
        type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
        story: target.story,
        cells: [{ blockId: target.blockId, patch: { fitText: true } }],
        revision,
      },
      {
        ...target,
        type: DOCUMENT_OP_TYPES.SET_ROW_PROPS,
        patch: { cantSplit: true },
        revision,
      },
      {
        ...target,
        type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
        patch: { bidi: true },
        revision,
      },
    ] as const satisfies readonly DocumentOp[];
    for (const op of ops) {
      const result = applied(document, op);
      expect(result.document).toStrictEqual(document);
      expect(result.inverse).toEqual([]);
      expect(result.revisions ?? []).toEqual([]);
      expect(result.touched).toEqual({
        modified: [],
        inserted: [],
        removed: [],
      });
    }
  });

  test("splitting a unit cell is an explicit no-change refusal", () => {
    // A splitter can silently strip provenance on a 1x1 cell; no-op geometry must stop before mutation.
    const document = fixture({
      rows: 2,
      before: false,
      after: false,
      span: false,
      nested: true,
      vertical: false,
    });
    const table = tableOf(document);
    const first = table.rows.at(0)?.cells.at(0);
    if (!first) throw new Error("Fixture cell missing.");
    first.formatting = {
      sourceXml: '<w:tcPr><w:tcW w:w="900" w:type="dxa"/></w:tcPr>',
    };
    refused(
      document,
      {
        ...address(targetOf(table)),
        type: DOCUMENT_OP_TYPES.SPLIT_CELL,
        newBlockIds: [],
      },
      DOCUMENT_OP_REFUSAL_REASONS.NO_CHANGE,
    );
  });

  test("deletion refuses a bookmark or comment reaching past the column, takes the cell's own revisions, and permits span narrowing", () => {
    // Crossing anchors must use producer-shaped range ids; dropping one endpoint would otherwise pass grid/inverse checks.
    for (const kind of ["bookmark", "comment", "revision"] as const) {
      const removed = cell(0x100);
      const survivor = cell(0x101);
      const first = removed.content.at(0);
      const second = survivor.content.at(0);
      if (first?.type !== "paragraph" || second?.type !== "paragraph")
        throw new Error("Fixture paragraph missing.");
      switch (kind) {
        case "bookmark":
          first.content.unshift({
            type: "bookmarkStart",
            id: 42,
            name: "_RefCrossCell",
          });
          second.content.push({ type: "bookmarkEnd", id: 42 });
          break;
        case "comment":
          first.content.unshift({ type: "commentRangeStart", id: 42 });
          second.content.push({ type: "commentRangeEnd", id: 42 });
          break;
        case "revision":
          first.content = [
            {
              type: "insertion",
              info: {
                id: 42,
                author: "Reviewer",
                date: "2026-10-02T10:00:00Z",
              },
              content: first.content,
            },
          ];
          break;
      }
      const table: Table = {
        type: "table",
        columnWidths: [900, 900],
        rows: [{ type: "tableRow", cells: [removed, survivor] }],
      };
      const document = documentOf(table);
      const deletion = {
        ...address(id(0x100)),
        type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
        column: 0,
      } as const;
      if (kind === "revision")
        // A revision wholly inside the removed cell goes with it.
        expect(
          tableOf(applied(document, deletion).document).rows.at(0)?.cells,
        ).toStrictEqual([survivor]);
      else
        refused(
          document,
          deletion,
          DOCUMENT_OP_REFUSAL_REASONS.DEPENDENT_RECORDS,
        );
      const sole: Table = {
        type: "table",
        columnWidths: [900],
        rows: [{ type: "tableRow", cells: [removed] }],
      };
      const soleDocument = documentOf(sole);
      soleDocument.package.document.content.push(second);
      if (kind === "revision") {
        const deleted = applied(soleDocument, deletion);
        expect(deleted.document.package.document.content).toStrictEqual(
          soleDocument.package.document.content.filter(
            (block) => block !== sole,
          ),
        );
      } else {
        refused(
          soleDocument,
          deletion,
          DOCUMENT_OP_REFUSAL_REASONS.DEPENDENT_RECORDS,
        );
      }
      removed.formatting = { gridSpan: 2 };
      table.columnWidths = [900, 900, 900];
      const narrowed = applied(document, {
        ...address(id(0x100)),
        type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
        column: 1,
      });
      expect(
        tableOf(narrowed.document).rows.at(0)?.cells.at(0)?.content,
      ).toStrictEqual(removed.content);
      expect(
        oracleSpan(
          tableOf(narrowed.document).rows.at(0)?.cells.at(0)?.formatting
            ?.gridSpan,
        ),
      ).toBe(1);
    }
  });

  test("deletion takes bookmarks wholly inside the removed cells with them", () => {
    const top = cell(0x100);
    const bottom = cell(0x102);
    const first = top.content.at(0);
    const last = bottom.content.at(0);
    if (first?.type !== "paragraph" || last?.type !== "paragraph")
      panic("Expected fixture paragraphs");
    // One bookmark inside a cell, one running down the removed column.
    first.content.unshift(
      { type: "bookmarkStart", id: 7, name: "_Inside" },
      { type: "bookmarkEnd", id: 7 },
      { type: "bookmarkStart", id: 8, name: "_Down" },
    );
    last.content.push({ type: "bookmarkEnd", id: 8 });
    const table: Table = {
      type: "table",
      columnWidths: [900, 900],
      rows: [
        { type: "tableRow", cells: [top, cell(0x101)] },
        { type: "tableRow", cells: [bottom, cell(0x103)] },
      ],
    };
    const result = applied(documentOf(table), {
      ...address(id(0x100)),
      type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
      column: 0,
    });
    expect(
      tableOf(result.document).rows.map((row) => row.cells.length),
    ).toStrictEqual([1, 1]);
  });
});
