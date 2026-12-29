/**
 * A cell's own insertion, deletion or merge, stated a second time in the
 * snapshot of its property change: deciding the record decides its copy, in
 * any order and all at once.
 */
import { panic } from "better-result";
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import type { ArbitraryValue } from "../../../../../test/arbitraryValue";
import { checkCoverageSample } from "../../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  Document,
  Table,
  TableCell,
  TableCellStructuralChange,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { contractViolation } from "../contract";
import { identityKeysIn } from "../ids";
import { DOCUMENT_OP_REFUSAL_REASONS } from "../refusal";
import { tablesIn } from "../resolveTableRows";
import { tableGrid } from "../tableGrid";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

setDefaultTimeout(propertyTestTimeout(60_000));

const paraIdOf = (value: number) =>
  value.toString(16).toUpperCase().padStart(8, "0");
const info = (id: number) => ({
  id,
  author: "Reviewer",
  date: "2026-01-01T00:00:00Z",
});
const record = (
  type: "tableCellInsertion" | "tableCellDeletion",
  id: number,
): TableCellStructuralChange => ({ type, info: info(id) });

const OWN = 1_000;
const PROPERTY = 2_000;
const COPY = 3_000;
const ROW = 4_000;

const SNAPSHOTS = ["none", "bare", "restated"] as const;
const cellStates = fc.record({
  kind: fc.constantFrom("plain", "inserted", "deleted"),
  snapshot: fc.constantFrom(...SNAPSHOTS),
});
const tables = fc.integer({ min: 1, max: 4 }).chain((columns) =>
  fc.record({
    rows: fc.array(
      fc.record({
        change: fc.constantFrom("none", "none", "inserted", "deleted"),
        cells: fc.array(cellStates, { minLength: columns, maxLength: columns }),
      }),
      { minLength: 1, maxLength: 4 },
    ),
    nested: fc.boolean(),
  }),
);
type TableShape = ArbitraryValue<typeof tables>;

const TYPE_OF = {
  inserted: "tableCellInsertion",
  deleted: "tableCellDeletion",
} as const;

/** The table; with `copies` false its snapshots leave the cell's record out. */
const tableOf = (shape: TableShape, copies: boolean): Table => ({
  type: "table",
  columnWidths: (shape.rows[0]?.cells ?? []).map(() => 900),
  rows: shape.rows.map((row, rowIndex) => ({
    type: "tableRow",
    ...(row.change === "none"
      ? {}
      : {
          structuralChange: {
            type:
              row.change === "inserted"
                ? ("tableRowInsertion" as const)
                : ("tableRowDeletion" as const),
            info: info(ROW + rowIndex),
          },
        }),
    cells: row.cells.map(({ kind, snapshot }, column): TableCell => {
      const slot = rowIndex * 8 + column;
      const type = kind === "plain" ? undefined : TYPE_OF[kind];
      return {
        type: "tableCell",
        content: [
          {
            type: "paragraph",
            paraId: paraIdOf(0x1000 + slot),
            content: [
              {
                type: "run",
                content: [{ type: "text", text: `cell ${slot}` }],
              },
            ],
          },
        ],
        ...(type === undefined
          ? {}
          : { structuralChange: record(type, OWN + slot) }),
        ...(snapshot === "none"
          ? {}
          : {
              formatting: { verticalAlign: "center" as const },
              propertyChanges: [
                {
                  type: "tableCellPropertyChange" as const,
                  info: info(PROPERTY + slot),
                  previousFormatting: { verticalAlign: "bottom" as const },
                  ...(snapshot === "restated" && type !== undefined && copies
                    ? { previousStructuralChange: record(type, COPY + slot) }
                    : {}),
                },
              ],
            }),
      };
    }),
  })),
});
const documentOf = (table: Table, nested = false): Document => ({
  package: {
    document: {
      content: [
        nested
          ? {
              type: "table",
              columnWidths: [5_000],
              rows: [
                {
                  type: "tableRow",
                  cells: [
                    {
                      type: "tableCell",
                      content: [
                        table,
                        { type: "paragraph", paraId: "00000002", content: [] },
                      ],
                    },
                  ],
                },
              ],
            }
          : table,
        { type: "paragraph", paraId: "00000001", content: [] },
      ],
    },
  },
});

const revisionIdsOf = (document: Document): number[] =>
  identityKeysIn(document.package.document.content).flatMap((key) => {
    const [space, id] = key.split(":");
    return space === "revision" ? [Number(id)] : [];
  });

type Outcome =
  | { type: "resolved"; document: Document }
  | { type: "refused"; reason: string; message: string };
const resolve = (
  document: Document,
  revisionIds: readonly number[],
  decision: RevisionDecision,
): Outcome => {
  const before = structuredClone(document);
  const result = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds,
    decision,
  });
  expect(document).toStrictEqual(before);
  if (result.isErr())
    return {
      type: "refused",
      reason: result.error.reason,
      message: result.error.message,
    };
  const resolved = result.value.document;
  expect(contractViolation(resolved)).toBeUndefined();
  for (const table of tablesIn(resolved, OP_STORIES.MAIN))
    expect(tableGrid(table, DOCUMENT_OP_TYPES.SET_TABLE).isOk()).toBe(true);
  expect(
    applyDocumentOps(resolved, result.value.inverse).unwrap().document,
  ).toStrictEqual(before);
  return { type: "resolved", document: resolved };
};
const resolvedDocument = (outcome: Outcome): Document =>
  outcome.type === "resolved" ? outcome.document : panic(outcome.message);

const paragraphsIn = (document: Document): string[] =>
  [
    ...JSON.stringify(document.package.document.content).matchAll(
      /"cell (\d+)"/gu,
    ),
  ].map(([, slot]) => slot ?? "");

const decisions = fc.constantFrom(...Object.values(REVISION_DECISIONS));
const stays = (kind: "inserted" | "deleted", decision: RevisionDecision) =>
  (kind === "inserted") === (decision === REVISION_DECISIONS.ACCEPT);

describe("a cell record restated in its property change's snapshot", () => {
  /** `resolved` counts the cases the decision resolves rather than refuses. */
  const atOnceLaw = (tally: { resolved: number }) =>
    fc.property(tables, decisions, (shape, decision) => {
      const restated = documentOf(tableOf(shape, true), shape.nested);
      const once = documentOf(tableOf(shape, false), shape.nested);
      const outcome = resolve(restated, revisionIdsOf(restated), decision);
      expect(outcome).toStrictEqual(
        resolve(once, revisionIdsOf(once), decision),
      );
      if (outcome.type === "refused") return;
      tally.resolved += 1;
      expect(revisionIdsOf(outcome.document)).toEqual([]);
      expect(paragraphsIn(outcome.document)).toEqual(
        shape.rows.flatMap((row, rowIndex) =>
          row.cells.flatMap(({ kind }, column) =>
            (row.change === "none" || stays(row.change, decision)) &&
            (kind === "plain" || stays(kind, decision))
              ? [String(rowIndex * 8 + column)]
              : [],
          ),
        ),
      );
    });

  test("resolves all at once as the record stated once does", async () => {
    await assertProperty(atOnceLaw({ resolved: 0 }), {
      id: "cell record copies resolve all at once",
      numRuns: 1_000,
    });
  });

  test("the generated tables mostly resolve rather than refuse", async () => {
    const tally = { resolved: 0 };
    await checkCoverageSample(atOnceLaw(tally), 200);
    expect(tally.resolved).toBeGreaterThan(100);
  });

  test("resolves one change at a time in any order, none decided twice", async () => {
    await assertProperty(
      fc.property(
        tables.map(({ rows, nested }) => ({
          nested,
          rows: rows.map(({ cells }) => ({ change: "none" as const, cells })),
        })),
        fc.array(decisions, { minLength: 32, maxLength: 32 }),
        fc.array(fc.nat(), { minLength: 32, maxLength: 32 }),
        fc.constantFrom(OWN, COPY),
        (shape, choices, order, named) => {
          const ownDecision = new Map<number, RevisionDecision>();
          const steps = shape.rows
            .flatMap((row, rowIndex) =>
              row.cells.flatMap(({ kind, snapshot }, column) => {
                const slot = rowIndex * 8 + column;
                const own =
                  kind === "plain"
                    ? []
                    : [(snapshot === "restated" ? named : OWN) + slot];
                return [
                  ...own,
                  ...(snapshot === "none" ? [] : [PROPERTY + slot]),
                ];
              }),
            )
            .map((id, index) => ({
              id,
              rank: order[index] ?? 0,
              decision: choices[index] ?? REVISION_DECISIONS.ACCEPT,
            }))
            .toSorted((left, right) => left.rank - right.rank);
          let document = documentOf(tableOf(shape, true), shape.nested);
          for (const { id, decision } of steps) {
            const present = new Set(revisionIdsOf(document));
            // A decided property change takes its copy with it; the cell's
            // own id names the record from then on.
            const target =
              id >= COPY && !present.has(id) ? id - COPY + OWN : id;
            if (!present.has(target)) continue;
            const outcome = resolve(document, [target], decision);
            if (outcome.type === "refused") return;
            if (target < PROPERTY || target >= COPY)
              ownDecision.set(target % 1_000, decision);
            document = outcome.document;
            const left = new Set(revisionIdsOf(document));
            for (const slot of ownDecision.keys()) {
              expect(left.has(OWN + slot)).toBe(false);
              expect(left.has(COPY + slot)).toBe(false);
            }
          }
          expect(revisionIdsOf(document)).toEqual([]);
          expect(paragraphsIn(document)).toEqual(
            shape.rows.flatMap((row, rowIndex) =>
              row.cells.flatMap(({ kind }, column) => {
                const slot = rowIndex * 8 + column;
                return kind === "plain" ||
                  stays(
                    kind,
                    ownDecision.get(slot) ?? panic(`Undecided cell ${slot}`),
                  )
                  ? [String(slot)]
                  : [];
              }),
            ),
          );
        },
      ),
      { id: "cell record copies resolve in any order", numRuns: 1_000 },
    );
  });
});

describe("a restated vertical merge", () => {
  const merges = fc.record({
    height: fc.integer({ min: 2, max: 4 }),
    below: fc.integer({ min: 0, max: 2 }),
    beside: fc.integer({ min: 0, max: 2 }),
    span: fc.integer({ min: 1, max: 2 }),
    original: fc.constantFrom("none", "merged"),
    /** Whether the cell states the new merge beside its record. */
    stated: fc.boolean(),
    /** Whether the snapshot states a merge the record says there was not. */
    stale: fc.boolean(),
    /**
     * What each row's snapshot states beside the formatting: nothing, the
     * record again, a merge record of other values, or an earlier deletion.
     */
    copies: fc.array(
      fc.constantFrom("none", "restated", "differing", "deleted"),
      { minLength: 4, maxLength: 4 },
    ),
  });
  // An empty row made entirely of continuations closes. Give the empty
  // control a neighbour so the row survives to show its merge marks.
  const twins = (shape: ArbitraryValue<typeof merges>) => [
    { ...shape, empty: false },
    { ...shape, empty: true, beside: Math.max(shape.beside, 1) },
  ];
  const mergeTable = ({
    height,
    below,
    beside,
    span,
    original,
    stated,
    stale,
    copies,
    empty,
  }: ArbitraryValue<typeof merges> & { empty: boolean }): Table => ({
    type: "table",
    columnWidths: Array.from({ length: span + beside }, () => 900),
    rows: Array.from({ length: height + below }, (_, rowIndex) => ({
      type: "tableRow",
      cells: Array.from({ length: 1 + beside }, (__, column): TableCell => {
        const slot = rowIndex * 8 + column;
        const content: TableCell["content"] = [
          {
            type: "paragraph",
            paraId: paraIdOf(0x1000 + slot),
            content: [
              {
                type: "run",
                content: [{ type: "text", text: `cell ${slot}` }],
              },
            ],
          },
        ];
        const spans = span === 1 ? {} : { gridSpan: span };
        if (column > 0) return { type: "tableCell", content };
        if (empty && rowIndex > 0 && rowIndex < height)
          content[0] = {
            type: "paragraph",
            paraId: paraIdOf(0x1000 + slot),
            content: [],
          };
        if (rowIndex >= height)
          return { type: "tableCell", content, formatting: { ...spans } };
        const state = rowIndex === 0 ? "rest" : "continue";
        const vMerge = rowIndex === 0 ? "restart" : "continue";
        const change = (
          id: number,
          was: typeof original,
        ): TableCellStructuralChange => ({
          type: "tableCellMerge",
          info: info(id),
          ...(was === "none"
            ? { verticalMerge: state }
            : { verticalMergeOriginal: state }),
        });
        const earlier = {
          none: undefined,
          restated: change(COPY + slot, original),
          differing: change(
            COPY + slot,
            original === "none" ? "merged" : "none",
          ),
          deleted: record("tableCellDeletion", COPY + slot),
        }[copies[rowIndex] ?? "none"];
        return {
          type: "tableCell",
          content,
          formatting: {
            ...spans,
            verticalAlign: "center",
            ...(original === "none" && stated ? { vMerge } : {}),
          },
          structuralChange: change(OWN + slot, original),
          propertyChanges: [
            {
              type: "tableCellPropertyChange",
              info: info(PROPERTY + slot),
              previousFormatting: {
                ...spans,
                verticalAlign: "bottom",
                ...(original === "none" && !stale ? {} : { vMerge }),
              },
              ...(earlier === undefined
                ? {}
                : { previousStructuralChange: earlier }),
            },
          ],
        };
      }),
    })),
  });
  /** The document once the deletions its restored snapshots state are rejected. */
  const withEarlierRejected = (document: Document): Document => {
    const ids = revisionIdsOf(document);
    expect(ids.every((id) => id >= COPY)).toBe(true);
    return ids.length === 0
      ? document
      : resolvedDocument(resolve(document, ids, REVISION_DECISIONS.REJECT));
  };
  const columnMerges = (document: Document, height: number) =>
    // A nested table is listed before the one holding it.
    tablesIn(document, OP_STORIES.MAIN)
      .at(0)
      ?.rows.slice(0, height)
      .map((row) => row.cells[0]?.formatting?.vMerge);
  const mergedColumn = (height: number) =>
    Array.from({ length: height }, (_, index) =>
      index === 0 ? ("restart" as const) : ("continue" as const),
    );

  test("takes or leaves the merge whichever change is decided first", async () => {
    await assertProperty(
      fc.property(
        merges,
        fc.boolean(),
        decisions,
        decisions,
        fc.constantFrom(
          "together",
          "withoutEarlier",
          "mergeFirst",
          "propertyFirst",
        ),
        (shape, nested, merge, property, order) => {
          for (const twin of twins(shape)) {
            const source = documentOf(mergeTable(twin), nested);
            const at = (base: number) =>
              Array.from({ length: shape.height }, (_, row) => base + row * 8);
            let document = source;
            if (order === "together") {
              document = resolvedDocument(
                resolve(source, revisionIdsOf(source), merge),
              );
            } else if (order === "withoutEarlier") {
              document = withEarlierRejected(
                resolvedDocument(
                  resolve(source, [...at(OWN), ...at(PROPERTY)], merge),
                ),
              );
            } else {
              const steps = [
                { ids: at(OWN), decision: merge },
                { ids: at(PROPERTY), decision: property },
              ];
              if (order === "propertyFirst") {
                steps.reverse();
                if (
                  property === REVISION_DECISIONS.REJECT &&
                  shape.copies.slice(0, shape.height).includes("deleted")
                ) {
                  const outcome = resolve(source, at(PROPERTY), property);
                  expect(
                    outcome.type === "refused" ? outcome.reason : outcome.type,
                  ).toBe(DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE);
                  continue;
                }
              }
              for (const { ids, decision } of steps)
                document = resolvedDocument(resolve(document, ids, decision));
              document = withEarlierRejected(document);
            }
            expect(revisionIdsOf(document)).toEqual([]);
            expect(columnMerges(document, shape.height)).toEqual(
              (
                merge === REVISION_DECISIONS.ACCEPT
                  ? shape.original === "none" && twin.empty
                  : shape.original === "merged"
              )
                ? mergedColumn(shape.height)
                : Array.from({ length: shape.height }, () => undefined),
            );
            expect(paragraphsIn(document)).toEqual(paragraphsIn(source));
          }
        },
      ),
      { id: "restated vertical merges resolve in any order", numRuns: 600 },
    );
  });

  test("accepted cell by cell leaves no merge the rows do not show", async () => {
    await assertProperty(
      fc.property(merges, decisions, fc.boolean(), (shape, property, up) => {
        for (const twin of twins(shape)) {
          const source = documentOf(mergeTable({ ...twin, original: "none" }));
          let document = source;
          const rows = Array.from({ length: shape.height }, (_, row) => row);
          if (up) rows.reverse();
          for (const row of rows)
            document = resolvedDocument(
              resolve(document, [OWN + row * 8], REVISION_DECISIONS.ACCEPT),
            );
          const accepted = columnMerges(document, shape.height);
          expect(accepted).toEqual(
            shape.stated && twin.empty
              ? mergedColumn(shape.height)
              : Array.from({ length: shape.height }, () => undefined),
          );
          for (let row = 0; row < shape.height; row += 1)
            document = resolvedDocument(
              resolve(document, [PROPERTY + row * 8], property),
            );
          document = withEarlierRejected(document);
          expect(columnMerges(document, shape.height)).toEqual(accepted);
          expect(revisionIdsOf(document)).toEqual([]);
          expect(paragraphsIn(document)).toEqual(paragraphsIn(source));
        }
      }),
      { id: "restated merges accepted cell by cell", numRuns: 300 },
    );
  });
});

describe("a merge rejected before an earlier record stands again", () => {
  const cellOf = (slot: number, rest: Partial<TableCell> = {}): TableCell => ({
    type: "tableCell",
    content: [
      {
        type: "paragraph",
        paraId: paraIdOf(0x1000 + slot),
        content: [
          { type: "run", content: [{ type: "text", text: `cell ${slot}` }] },
        ],
      },
    ],
    ...rest,
  });
  const owner = (
    earlier: TableCellStructuralChange | undefined,
  ): Partial<TableCell> => ({
    formatting: { vMerge: "restart" },
    structuralChange: {
      type: "tableCellMerge",
      info: info(OWN),
      verticalMerge: "rest",
    },
    propertyChanges: [
      {
        type: "tableCellPropertyChange",
        info: info(PROPERTY),
        previousFormatting: {},
        ...(earlier === undefined ? {} : { previousStructuralChange: earlier }),
      },
    ],
  });
  const continuation = { formatting: { vMerge: "continue" as const } };

  test("leaves the cells below an inserted owner whole once it goes", () => {
    const source = documentOf({
      type: "table",
      columnWidths: [900, 900],
      rows: [
        {
          type: "tableRow",
          cells: [
            cellOf(0, owner(record("tableCellInsertion", COPY))),
            cellOf(1),
          ],
        },
        { type: "tableRow", cells: [cellOf(8, continuation), cellOf(9)] },
      ],
    });
    const resolved = resolvedDocument(
      resolve(source, [OWN, PROPERTY, COPY], REVISION_DECISIONS.REJECT),
    );
    expect(paragraphsIn(resolved)).toEqual(["1", "8", "9"]);
    expect(revisionIdsOf(resolved)).toEqual([]);
  });

  const tableWith = (columns: number, rows: TableCell[][]): Document =>
    documentOf({
      type: "table",
      columnWidths: Array.from({ length: columns }, () => 900),
      rows: rows.map((cells) => ({ type: "tableRow", cells })),
    });
  const merge = (
    id: number,
    state: Partial<
      Extract<TableCellStructuralChange, { type: "tableCellMerge" }>
    >,
  ): TableCellStructuralChange => ({
    type: "tableCellMerge",
    info: info(id),
    ...state,
  });
  const change = (
    id: number,
    previousStructuralChange: TableCellStructuralChange,
  ) => ({
    type: "tableCellPropertyChange" as const,
    info: info(id),
    previousStructuralChange,
  });

  test("keeps a merge beside a cell stating no formatting", () => {
    const restart = { formatting: { vMerge: "restart" as const } };
    const source = tableWith(2, [
      [
        cellOf(0, {
          structuralChange: merge(OWN, { verticalMergeOriginal: "rest" }),
        }),
        cellOf(1, restart),
      ],
      [
        cellOf(8, {
          structuralChange: merge(OWN + 8, {
            verticalMergeOriginal: "continue",
          }),
          propertyChanges: [
            change(PROPERTY, record("tableCellDeletion", COPY)),
          ],
        }),
        cellOf(9, {
          ...continuation,
          structuralChange: record("tableCellInsertion", OWN + 9),
        }),
      ],
      [cellOf(16), cellOf(17, continuation)],
    ]);
    const resolved = resolvedDocument(
      resolve(source, revisionIdsOf(source), REVISION_DECISIONS.REJECT),
    );
    expect(revisionIdsOf(resolved)).toEqual([]);
    expect(paragraphsIn(resolved)).toContain("17");
  });

  test("takes its copy out of a change still pending", () => {
    const source = tableWith(1, [
      [
        cellOf(0, {
          formatting: { vMerge: "restart" },
          structuralChange: merge(OWN, { verticalMerge: "rest" }),
          propertyChanges: [
            change(PROPERTY, merge(COPY, { verticalMerge: "rest" })),
            change(PROPERTY + 1, record("tableCellDeletion", COPY + 1)),
          ],
        }),
      ],
      [
        cellOf(8, {
          ...continuation,
          structuralChange: merge(OWN + 8, { verticalMerge: "continue" }),
        }),
      ],
    ]);
    const resolved = resolvedDocument(
      resolve(source, [OWN, OWN + 8, PROPERTY + 1], REVISION_DECISIONS.REJECT),
    );
    expect(revisionIdsOf(resolved).toSorted()).toEqual([PROPERTY, COPY + 1]);
  });

  test("starts in the row left when only a snapshot records it", () => {
    const source = tableWith(1, [
      [cellOf(0, { formatting: { vMerge: "restart" } })],
      [
        cellOf(8, {
          propertyChanges: [
            change(
              PROPERTY,
              merge(COPY, { verticalMergeOriginal: "continue" }),
            ),
          ],
        }),
      ],
    ]);
    const [table] = tablesIn(source, OP_STORIES.MAIN);
    const [first] = table?.rows ?? [];
    if (first === undefined) panic("Expected the first row");
    first.structuralChange = { type: "tableRowDeletion", info: info(ROW) };
    const removed = resolvedDocument(
      resolve(source, [ROW], REVISION_DECISIONS.ACCEPT),
    );
    const resolved = resolvedDocument(
      resolve(removed, [PROPERTY, COPY], REVISION_DECISIONS.REJECT),
    );
    expect(paragraphsIn(resolved)).toEqual(["8"]);
    expect(revisionIdsOf(resolved)).toEqual([]);
  });

  test("keeps a pending mark in the content its row hands on", () => {
    const MARK = 5_000;
    const rejected = (earlier: TableCellStructuralChange | undefined) => {
      const first = cellOf(0, owner(earlier));
      const [paragraph] = first.content;
      if (paragraph?.type !== "paragraph") panic("Expected the paragraph");
      paragraph.pPrMark = { kind: "ins", info: info(MARK) };
      return resolvedDocument(
        resolve(
          documentOf({
            type: "table",
            columnWidths: [900],
            rows: [
              {
                type: "tableRow",
                structuralChange: {
                  type: "tableRowInsertion",
                  info: info(ROW),
                },
                cells: [first],
              },
              { type: "tableRow", cells: [cellOf(8, continuation)] },
            ],
          }),
          [ROW, OWN, PROPERTY],
          REVISION_DECISIONS.REJECT,
        ),
      );
    };
    const plain = rejected(undefined);
    expect(revisionIdsOf(plain)).toEqual([MARK]);
    // The earlier deletion was not decided, so it is pending there too.
    const earlier = rejected(record("tableCellDeletion", COPY));
    expect(revisionIdsOf(earlier).toSorted()).toEqual([COPY, MARK]);
    expect(
      resolvedDocument(resolve(earlier, [COPY], REVISION_DECISIONS.REJECT)),
    ).toStrictEqual(plain);
  });
});

describe("a different record only the snapshot states", () => {
  const table: Table = {
    type: "table",
    columnWidths: [900, 900],
    rows: [0, 1].map((row) => ({
      type: "tableRow",
      cells: [0, 1].map((column): TableCell => {
        const slot = row * 8 + column;
        const each: TableCell = {
          type: "tableCell",
          content: [
            {
              type: "paragraph",
              paraId: paraIdOf(0x1000 + slot),
              content: [
                {
                  type: "run",
                  content: [{ type: "text", text: `cell ${slot}` }],
                },
              ],
            },
          ],
        };
        if (column === 0) return each;
        each.structuralChange = record("tableCellDeletion", OWN + slot);
        each.propertyChanges = [
          {
            type: "tableCellPropertyChange",
            info: info(PROPERTY + slot),
            previousStructuralChange: record("tableCellInsertion", COPY + slot),
          },
        ];
        return each;
      }),
    })),
  };
  const source = documentOf(table);

  test.each(Object.values(REVISION_DECISIONS))(
    "%s all takes the cells inserted and then deleted",
    (decision) => {
      const resolved = resolvedDocument(
        resolve(source, revisionIdsOf(source), decision),
      );
      expect(paragraphsIn(resolved)).toEqual(["0", "8"]);
      expect(revisionIdsOf(resolved)).toEqual([]);
      expect(tablesIn(resolved, OP_STORIES.MAIN)[0]?.columnWidths).toEqual([
        900,
      ]);
    },
  );

  test("goes with its property change accepted alone, the cell kept as it is", () => {
    const accepted = resolvedDocument(
      resolve(source, [PROPERTY + 1, PROPERTY + 9], REVISION_DECISIONS.ACCEPT),
    );
    expect(revisionIdsOf(accepted)).toEqual([OWN + 1, OWN + 9]);
    expect(paragraphsIn(accepted)).toEqual(["0", "1", "8", "9"]);
  });

  test("is never dropped undecided among several property changes", () => {
    const several = structuredClone(table);
    const cell = several.rows[0]?.cells[1] ?? panic("Expected the cell");
    delete cell.structuralChange;
    cell.propertyChanges = [0, 1].map((index) => ({
      type: "tableCellPropertyChange",
      info: info(PROPERTY + index),
      previousStructuralChange: record(
        index === 0 ? "tableCellInsertion" : "tableCellDeletion",
        COPY + index,
      ),
    }));
    several.rows = several.rows.slice(0, 1);
    const pending = documentOf(several);
    const reject = (ids: readonly number[]) => {
      const outcome = resolve(pending, ids, REVISION_DECISIONS.REJECT);
      return outcome.type === "refused"
        ? outcome.reason
        : revisionIdsOf(outcome.document);
    };
    const refused = DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE;
    expect(reject([PROPERTY])).toBe(refused);
    expect(reject([PROPERTY, COPY])).toBe(refused);
    expect(reject([PROPERTY, PROPERTY + 1])).toBe(refused);
    expect(reject([PROPERTY + 1])).toEqual([PROPERTY, COPY, COPY + 1]);
    expect(reject([PROPERTY, PROPERTY + 1, COPY, COPY + 1])).toEqual([]);
  });

  test("stays pending after the later record is rejected", () => {
    const kept = resolvedDocument(
      resolve(source, [OWN + 1, OWN + 9], REVISION_DECISIONS.REJECT),
    );
    expect(paragraphsIn(kept)).toEqual(["0", "1", "8", "9"]);
    const restored = resolvedDocument(
      resolve(kept, [PROPERTY + 1, PROPERTY + 9], REVISION_DECISIONS.REJECT),
    );
    expect(revisionIdsOf(restored)).toEqual([COPY + 1, COPY + 9]);
    expect(paragraphsIn(restored)).toEqual(["0", "1", "8", "9"]);
  });

  test.each([
    ["its property change is rejected", PROPERTY + 1],
    ["it is decided", COPY + 1],
  ] as const)("is not decided apart from the later one when %s", (_, id) => {
    const outcome = resolve(source, [id], REVISION_DECISIONS.REJECT);
    expect(outcome.type === "refused" ? outcome.reason : outcome.type).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.PENDING_TABLE_CHANGE,
    );
  });
});
