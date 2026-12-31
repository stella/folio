/**
 * Taking part of a table out directly takes the words of what goes and no
 * others, however the table states its vertical merges: in the cells, in a
 * pending record alone, or in a record that takes a merge away. The rest can
 * still be accepted and rejected, and undoing gives the document back.
 */
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  Document,
  Paragraph,
  Table,
  TableCell,
  TableCellStructuralChange,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { storyParagraphs } from "../blocks";
import { contractViolation } from "../contract";
import { DOCUMENT_OP_REFUSAL_REASONS } from "../refusal";
import { tableGrid } from "../tableGrid";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const revision = { id: 500, author: "Reviewer", date: "2026-05-06T07:08:09Z" };
const other = { author: "Other", date: "2026-05-01T00:00:00Z" };
const newIds = {
  revision: Array.from({ length: 64 }, (_value, index) => 501 + index),
};

type Merge = "none" | "restart" | "continue";
type MergeShape = {
  rows: number;
  /** Rows the first column merges once every change is accepted. */
  accepted: { from: number; length: number };
  /** Rows it merges once every change is rejected. */
  rejected: { from: number; length: number };
  /** Whether a suggested merge stands in its record alone. */
  recordOnly: boolean;
  /** Whether a pending paragraph mark splits the words of each cell. */
  pendingMarks: boolean;
};
const chain = fc.record({
  from: fc.integer({ min: 0, max: 2 }),
  length: fc.integer({ min: 0, max: 4 }),
});
const shape: fc.Arbitrary<MergeShape> = fc.record({
  rows: fc.integer({ min: 2, max: 4 }),
  accepted: chain,
  rejected: chain,
  recordOnly: fc.boolean(),
  pendingMarks: fc.boolean(),
});

const mergeAt = (
  row: number,
  rows: number,
  { from, length }: MergeShape["accepted"],
): Merge => {
  const end = Math.min(from + length, rows);
  if (end - from < 2 || row < from || row >= end) return "none";
  return row === from ? "restart" : "continue";
};
const RECORDED = {
  none: undefined,
  restart: "rest",
  continue: "continue",
} as const;

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});
const blockId = (row: number, column: number): string =>
  `0000${row + 1}${column + 1}00`;

const tableOf = (from: MergeShape): Table => ({
  type: "table",
  columnWidths: [2000, 2000],
  rows: Array.from({ length: from.rows }, (_row, row) => {
    const accepted = mergeAt(row, from.rows, from.accepted);
    const rejected = mergeAt(row, from.rows, from.rejected);
    const record: TableCellStructuralChange | undefined =
      accepted === rejected
        ? undefined
        : {
            type: "tableCellMerge",
            info: { id: 10 + row, ...other },
            ...(RECORDED[accepted] === undefined
              ? {}
              : { verticalMerge: RECORDED[accepted] }),
            ...(RECORDED[rejected] === undefined
              ? {}
              : { verticalMergeOriginal: RECORDED[rejected] }),
          };
    const stated = record !== undefined && from.recordOnly ? "none" : accepted;
    const first = paragraph(blockId(row, 0), `A${row}`);
    const merged: TableCell = {
      type: "tableCell",
      ...(stated === "none" ? {} : { formatting: { vMerge: stated } }),
      ...(record === undefined ? {} : { structuralChange: record }),
      content: from.pendingMarks
        ? [
            {
              ...first,
              pPrMark: { kind: "ins", info: { id: 30 + row, ...other } },
            },
            paragraph(`0000${row + 1}101`, `a${row}`),
          ]
        : [first],
    };
    return {
      type: "tableRow",
      cells: [
        merged,
        { type: "tableCell", content: [paragraph(blockId(row, 1), `B${row}`)] },
      ],
    };
  }),
});
const documentOf = (table: Table): Document => ({
  package: {
    document: {
      content: [
        paragraph("00000001", "Before"),
        table,
        paragraph("00000002", "After"),
      ],
    },
  },
});
const tableIn = (document: Document): Table | undefined =>
  document.package.document.content.find((block) => block.type === "table");
const wordsIn = (content: Document["package"]["document"]["content"]) =>
  storyParagraphs({ content }).flatMap(({ paragraph: { content: items } }) =>
    [...JSON.stringify(items).matchAll(/"text":"([^"]*)"/gu)].map(
      (match) => match[1] ?? "",
    ),
  );
const words = (document: Document): string[] =>
  wordsIn(document.package.document.content).toSorted();

const applied = (document: Document, op: DocumentOp): Document => {
  const result = applyDocumentOp(document, op);
  if (result.isErr()) throw result.error;
  expect(contractViolation(result.value.document)).toBeUndefined();
  const undone = applyDocumentOps(result.value.document, result.value.inverse);
  if (undone.isErr()) throw undone.error;
  expect(undone.value.document).toStrictEqual(document);
  return result.value.document;
};
const idsIn = (document: Document): number[] => [
  ...new Set(
    [...JSON.stringify(document).matchAll(/"info":\{"id":(\d+)/gu)].map(
      (match) => Number(match[1]),
    ),
  ),
];
const resolve = (
  document: Document,
  revisionIds: number[],
  decision: RevisionDecision,
): Document =>
  revisionIds.length === 0
    ? document
    : applied(document, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds,
        decision,
      });
const covers = (document: Document): boolean => {
  const table = tableIn(document);
  return (
    table === undefined || tableGrid(table, DOCUMENT_OP_TYPES.SET_TABLE).isOk()
  );
};
/** Accepting everything and rejecting everything both leave a whole table. */
const expectDecidable = (document: Document): void => {
  for (const decision of Object.values(REVISION_DECISIONS))
    expect(covers(resolve(document, idsIn(document), decision))).toBe(true);
};
/** Whether the first cell of `row` starts a merge the next row continues. */
const handsOn = (from: MergeShape, row: number): boolean =>
  mergeAt(row, from.rows, from.accepted) === "restart";

/**
 * Whether the row takes the start of a merge only rejecting brings back, from
 * a cell below with no record of its own to state it.
 */
const strandsBelow = (from: MergeShape, row: number): boolean =>
  !handsOn(from, row) &&
  mergeAt(row, from.rows, from.rejected) === "restart" &&
  mergeAt(row + 1, from.rows, from.accepted) === "continue";
const expectStranded = (document: Document, op: DocumentOp): void => {
  const result = applyDocumentOp(document, op);
  expect(result.isErr() && result.error.reason).toBe(
    DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE,
  );
};

const deleteRow = (row: number, tracked = false): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.DELETE_ROW,
  story: OP_STORIES.MAIN,
  blockId: blockId(row, 1),
  ...(tracked ? { revision, newIds } : {}),
});

/** A merge suggested in its records alone, over three rows. */
const SUGGESTED: MergeShape = {
  rows: 4,
  accepted: { from: 0, length: 3 },
  rejected: { from: 0, length: 0 },
  recordOnly: true,
  pendingMarks: true,
};
/** A merge that ends in another row under each decision. */
const moved = (
  accepted: MergeShape["accepted"],
  rejected: MergeShape["rejected"],
  rows = 3,
): MergeShape => ({
  rows,
  accepted,
  rejected,
  recordOnly: false,
  pendingMarks: false,
});
const SHORTENED = moved({ from: 0, length: 2 }, { from: 0, length: 3 });
const SHIFTED_DOWN = moved({ from: 0, length: 2 }, { from: 1, length: 2 });
const STARTED_EARLIER = moved({ from: 0, length: 3 }, { from: 1, length: 2 });

const PARTS = [0, 1, "table"] as const;

describe("a table part taken out of a table with vertical merges", () => {
  test(
    "a deleted row takes its own words and none of a merged cell's",
    async () => {
      await assertProperty(
        fc.property(shape, fc.nat(), (from, pick) => {
          const document = documentOf(tableOf(from));
          // Mixed records can state no whole table; the reader's view decides.
          fc.pre(covers(document));
          const row = pick % from.rows;
          if (strandsBelow(from, row)) {
            expectStranded(document, deleteRow(row));
            return;
          }
          const after = applied(document, deleteRow(row));
          const source = tableIn(document)?.rows[row]?.cells ?? [];
          const gone = new Set(
            source
              .slice(handsOn(from, row) ? 1 : 0)
              .flatMap((cell) => wordsIn(cell.content)),
          );
          expect(words(after)).toStrictEqual(
            words(document).filter((word) => !gone.has(word)),
          );
          expect(covers(after)).toBe(true);
          expectDecidable(after);
        }),
        {
          numRuns: 300,
          id: "a deleted row keeps a merged cell's words",
          examples: [
            [SHORTENED, 0],
            [SHORTENED, 1],
            [SHIFTED_DOWN, 0],
            [SHIFTED_DOWN, 2],
            [STARTED_EARLIER, 1],
            [SUGGESTED, 0],
            [{ ...SUGGESTED, accepted: { from: 0, length: 2 } }, 0],
            [{ ...SUGGESTED, recordOnly: false }, 0],
            [
              {
                ...SUGGESTED,
                accepted: { from: 0, length: 0 },
                rejected: { from: 0, length: 3 },
              },
              0,
            ],
          ],
        },
      );
    },
    propertyTestTimeout(60_000),
  );

  test(
    "accepting a suggested row deletion equals deleting the row",
    async () => {
      await assertProperty(
        fc.property(shape, fc.nat(), (from, pick) => {
          const document = documentOf(tableOf(from));
          fc.pre(covers(document));
          const row = pick % from.rows;
          const suggested = applied(document, deleteRow(row, true));
          const own = idsIn(suggested).filter((id) => id >= revision.id);
          expect(
            resolve(suggested, own, REVISION_DECISIONS.REJECT),
          ).toStrictEqual(document);
          expectDecidable(suggested);
          if (strandsBelow(from, row)) {
            expectStranded(suggested, {
              type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
              story: OP_STORIES.MAIN,
              revisionIds: own,
              decision: REVISION_DECISIONS.ACCEPT,
            });
            return;
          }
          expect(
            resolve(suggested, own, REVISION_DECISIONS.ACCEPT),
          ).toStrictEqual(applied(document, deleteRow(row)));
        }),
        {
          numRuns: 300,
          id: "an accepted row deletion equals the direct one",
          examples: [
            [SUGGESTED, 0],
            [SHORTENED, 1],
            [SHIFTED_DOWN, 0],
            [STARTED_EARLIER, 1],
          ],
        },
      );
    },
    propertyTestTimeout(60_000),
  );

  test(
    "a deleted column or table takes its own words only",
    async () => {
      await assertProperty(
        fc.property(shape, fc.constantFrom(...PARTS), (from, part) => {
          const document = documentOf(tableOf(from));
          fc.pre(covers(document));
          const op: DocumentOp =
            part === "table"
              ? {
                  type: DOCUMENT_OP_TYPES.DELETE_TABLE,
                  story: OP_STORIES.MAIN,
                  blockId: blockId(0, 1),
                }
              : {
                  type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
                  story: OP_STORIES.MAIN,
                  blockId: blockId(0, 1),
                  column: part,
                };
          const result = applyDocumentOp(document, op);
          if (result.isErr()) {
            // A row that closes can hold the start of a merge that only
            // rejecting brings back.
            expect(part).toBe(1);
            expect(result.error.reason).toBe(
              DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE,
            );
            return;
          }
          const after = applied(document, op);
          // A row left only continuing a merge closes, and with it the cell
          // no reader shows: its words stand under the merged cell.
          const gone = new Set(
            (tableIn(document)?.rows ?? []).flatMap(({ cells }) =>
              cells
                .filter(
                  ({ formatting }, column) =>
                    part === "table" ||
                    column === part ||
                    formatting?.vMerge === "continue",
                )
                .flatMap((cell) => wordsIn(cell.content)),
            ),
          );
          expect(words(after)).toStrictEqual(
            words(document).filter((word) => !gone.has(word)),
          );
          expectDecidable(after);
        }),
        {
          numRuns: 300,
          id: "a deleted column or table takes its own words",
          examples: [
            [SHIFTED_DOWN, 1],
            [SUGGESTED, 1],
            [SUGGESTED, 0],
            [SUGGESTED, "table"],
          ],
        },
      );
    },
    propertyTestTimeout(60_000),
  );

  test(
    "a row put into a table splits no merge a decision would need",
    async () => {
      await assertProperty(
        fc.property(shape, fc.nat(), (from, pick) => {
          const document = documentOf(tableOf(from));
          fc.pre(covers(document));
          const at = pick % (from.rows + 1);
          const near = Math.min(at, from.rows - 1);
          const op: DocumentOp = {
            type: DOCUMENT_OP_TYPES.INSERT_ROW,
            story: OP_STORIES.MAIN,
            blockId: blockId(near, 1),
            at,
            row: {
              type: "tableRow",
              cells: ["0000A100", "0000A200"].map((paraId) => ({
                type: "tableCell",
                content: [paragraph(paraId, paraId)],
              })),
            },
          };
          const result = applyDocumentOp(document, op);
          if (result.isErr()) {
            expect(result.error.reason).toBe(
              DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE,
            );
            return;
          }
          const after = applied(document, op);
          expect(words(after)).toStrictEqual(
            [...words(document), "0000A100", "0000A200"].toSorted(),
          );
          expectDecidable(after);
        }),
        {
          numRuns: 300,
          id: "an inserted row keeps the table decidable",
          examples: [
            [SUGGESTED, 1],
            [SHIFTED_DOWN, 0],
          ],
        },
      );
    },
    propertyTestTimeout(60_000),
  );
});
