import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { gridSpanInColumns } from "../../model/tableGridLimits";

setDefaultTimeout(propertyTestTimeout(30_000));

import type { Document, Paragraph, Table } from "../../model/document";
import { gridColumnOf } from "../../model/formatting";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { contractViolation } from "../contract";
import { allocateEditorIntentIds, compileEditorIntent } from "../editorIntent";
import { DOCUMENT_OP_REFUSAL_REASONS } from "../refusal";
import { findStoryBody } from "../stories";
import { tableGrid } from "../tableGrid";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
  REVISION_DECISIONS,
} from "../types";

const exact = (actual: unknown, expected: unknown): void => {
  expect(actual === null).toBe(expected === null);
  expect(typeof actual).toBe(typeof expected);
  if (
    actual === null ||
    expected === null ||
    typeof actual !== "object" ||
    typeof expected !== "object"
  ) {
    expect(actual).toBe(expected);
    return;
  }
  expect(Array.isArray(actual)).toBe(Array.isArray(expected));
  const keys = Object.keys(expected).sort();
  expect(Object.keys(actual).sort()).toEqual(keys);
  for (const key of keys)
    exact(Reflect.get(actual, key), Reflect.get(expected, key));
};

const paragraph = (paraId: string, text = "cell"): Paragraph => ({
  type: "paragraph",
  paraId,
  content:
    text === "" ? [] : [{ type: "run", content: [{ type: "text", text }] }],
});

const tableOf = (): Table => ({
  type: "table",
  formatting: { layout: "fixed", styleId: "base" },
  columnWidths: [500, 600, 700],
  rows: [
    {
      type: "tableRow",
      formatting: { header: true },
      cells: [0, 1, 2].map((column) => ({
        type: "tableCell",
        content: [paragraph(`0000001${column}`)],
      })),
    },
    {
      type: "tableRow",
      cells: [0, 1, 2].map((column) => ({
        type: "tableCell",
        content: [paragraph(`0000002${column}`)],
      })),
    },
  ],
});

const documentOf = (table: Table): Document => ({
  package: {
    document: {
      content: [
        paragraph("00000001", "before"),
        table,
        paragraph("00000002", "after"),
      ],
    },
  },
});
const tableIn = (document: Document): Table => {
  const block = document.package.document.content.at(1);
  if (block?.type !== "table")
    throw new Error("The table remains at the fixture position.");
  return block;
};
const tableTarget = { story: OP_STORIES.MAIN, blockId: "00000010" } as const;
const revision = (id: number) => ({
  id,
  author: "Reviewer",
  date: "2026-10-02T10:00:00Z",
});
const propertyEdit = (
  kind: "table" | "row" | "cell",
  stamp?: ReturnType<typeof revision>,
): DocumentOp => {
  switch (kind) {
    case "table":
      return {
        ...tableTarget,
        type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
        patch: { styleId: "tracked" },
        ...(stamp === undefined ? {} : { revision: stamp }),
      };
    case "row":
      return {
        ...tableTarget,
        type: DOCUMENT_OP_TYPES.SET_ROW_PROPS,
        patch: { cantSplit: true },
        ...(stamp === undefined ? {} : { revision: stamp }),
      };
    case "cell":
      return {
        type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
        story: tableTarget.story,
        cells: [{ blockId: tableTarget.blockId, patch: { noWrap: true } }],
        ...(stamp === undefined ? {} : { revision: stamp }),
      };
    default: {
      const unreachable: never = kind;
      return unreachable;
    }
  }
};

const applied = (document: Document, op: DocumentOp) => {
  const result = applyDocumentOp(document, op);
  if (result.isErr()) throw result.error;
  expect(contractViolation(result.value.document)).toBeUndefined();
  const undone = applyDocumentOps(result.value.document, result.value.inverse);
  if (undone.isErr()) throw undone.error;
  exact(undone.value.document, document);
  return result.value;
};

const resolved = (
  document: Document,
  revisionIds: readonly number[],
  decision: "accept" | "reject",
) =>
  applied(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds,
    decision,
  });

const appliedWithWireHistory = (document: Document, op: DocumentOp) => {
  const result = applied(document, op);
  const undone = applyDocumentOps(
    result.document,
    JSON.parse(JSON.stringify(result.inverse)),
  ).unwrap();
  exact(undone.document, document);
  const redone = applyDocumentOps(
    undone.document,
    JSON.parse(JSON.stringify(undone.inverse)),
  ).unwrap();
  exact(redone.document, result.document);
  return result;
};

const refused = (document: Document, op: DocumentOp, reason: string) => {
  const before = structuredClone(document);
  const result = applyDocumentOp(document, op);
  if (result.isOk())
    throw new Error(`Expected ${reason} refusal for ${op.type}.`);
  expect(result.error.reason).toBe(reason);
  exact(document, before);
};

describe("tracked table edits", () => {
  test.each(["table", "row", "cell"] as const)(
    "%s property revisions accept to the direct edit and reject to baseline",
    (kind) => {
      const baseline = documentOf(tableOf());
      const id = 300;
      const operation = propertyEdit(kind);
      const direct = applied(baseline, operation);
      const directlyEdited = tableIn(direct.document);
      if (kind === "table")
        expect(directlyEdited.formatting?.styleId).toBe("tracked");
      if (kind === "row")
        expect(directlyEdited.rows.at(0)?.formatting?.cantSplit).toBe(true);
      if (kind === "cell")
        expect(directlyEdited.rows.at(0)?.cells.at(0)?.formatting?.noWrap).toBe(
          true,
        );
      const trackedOperation = propertyEdit(kind, revision(id));
      const tracked = applied(baseline, trackedOperation);
      const pending = tableIn(tracked.document);
      if (kind === "table")
        expect(pending.propertyChanges?.at(0)?.type).toBe(
          "tablePropertyChange",
        );
      if (kind === "row")
        expect(pending.rows.at(0)?.propertyChanges?.at(0)?.type).toBe(
          "tableRowPropertyChange",
        );
      if (kind === "cell")
        expect(
          pending.rows.at(0)?.cells.at(0)?.propertyChanges?.at(0)?.type,
        ).toBe("tableCellPropertyChange");
      const rejected = resolved(
        tracked.document,
        [id],
        REVISION_DECISIONS.REJECT,
      );
      exact(rejected.document, baseline);
      const accepted = resolved(
        tracked.document,
        [id],
        REVISION_DECISIONS.ACCEPT,
      );
      exact(accepted.document, direct.document);
    },
  );

  /** The element a property edit of this kind addresses: the table, its first row or first cell. */
  const element = (kind: "table" | "row" | "cell", table: Table) => {
    if (kind === "table") return table;
    const row = table.rows.at(0);
    return kind === "row" ? row : row?.cells.at(0);
  };

  const secondEdit = (
    kind: "table" | "row" | "cell",
    id: number,
  ): DocumentOp => {
    const stamp = { revision: { ...revision(id), author: "Second" } };
    switch (kind) {
      case "table":
        return {
          ...tableTarget,
          type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
          patch: { justification: "center" },
          ...stamp,
        };
      case "row":
        return {
          ...tableTarget,
          type: DOCUMENT_OP_TYPES.SET_ROW_PROPS,
          patch: { heightRule: "exact", height: { value: 600, type: "dxa" } },
          ...stamp,
        };
      case "cell":
        return {
          type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
          story: tableTarget.story,
          cells: [
            {
              blockId: tableTarget.blockId,
              patch: { verticalAlign: "center" },
            },
          ],
          ...stamp,
        };
      default: {
        const unreachable: never = kind;
        return unreachable;
      }
    }
  };

  test.each(["table", "row", "cell"] as const)(
    "a further %s property change joins the pending record, which still rejects to the baseline",
    (kind) => {
      const baseline = documentOf(tableOf());
      const first = applied(baseline, propertyEdit(kind, revision(300)));
      const second = applied(first.document, secondEdit(kind, 301));
      const directFirst = applied(baseline, propertyEdit(kind));
      const directBoth = applied(
        directFirst.document,
        (() => {
          const { revision: _stamp, ...untracked } = secondEdit(kind, 301) as {
            revision?: unknown;
          } & DocumentOp;
          return untracked as DocumentOp;
        })(),
      );
      const table = tableIn(second.document);
      const records = element(kind, table)?.propertyChanges;
      // One record, stamped by the latest change, holding the formatting before both.
      expect(records).toHaveLength(1);
      expect(records?.at(0)?.info.id).toBe(301);
      const before = element(kind, tableIn(baseline))?.formatting;
      expect(records?.at(0)?.previousFormatting).toEqual(before);
      exact(
        resolved(second.document, [301], REVISION_DECISIONS.REJECT).document,
        baseline,
      );
      exact(
        resolved(second.document, [301], REVISION_DECISIONS.ACCEPT).document,
        directBoth.document,
      );
    },
  );

  test.each(["table", "row", "cell"] as const)(
    "an untracked %s property change keeps the pending record",
    (kind) => {
      const baseline = documentOf(tableOf());
      const tracked = applied(baseline, propertyEdit(kind, revision(300)));
      const { revision: _stamp, ...untracked } = secondEdit(kind, 301) as {
        revision?: unknown;
      } & DocumentOp;
      const after = applied(tracked.document, untracked as DocumentOp);
      const table = tableIn(after.document);
      const records = element(kind, table)?.propertyChanges;
      expect(records?.map(({ info }) => info.id)).toEqual([300]);
    },
  );

  test("grid revisions restore or keep the exact column widths", () => {
    const baseline = documentOf(tableOf());
    const direct = applied(baseline, {
      ...tableTarget,
      type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
      columnWidths: [610, 720, 830],
    });
    expect(tableIn(direct.document).columnWidths).toEqual([610, 720, 830]);
    const tracked = applied(baseline, {
      ...tableTarget,
      type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
      columnWidths: [610, 720, 830],
      revision: revision(400),
      newIds: { revision: [401] },
    });
    expect(tableIn(tracked.document).formatting?.gridChange).toEqual({
      id: 400,
      columns: [500, 600, 700].map(gridColumnOf),
    });
    exact(
      resolved(tracked.document, [400, 401], REVISION_DECISIONS.REJECT)
        .document,
      baseline,
    );
    exact(
      resolved(tracked.document, [400, 401], REVISION_DECISIONS.ACCEPT)
        .document,
      direct.document,
    );
  });

  test.each(["absent", "empty", "sourceXml"] as const)(
    "grid resolution preserves %s table formatting exactly",
    (formattingKind) => {
      const table = tableOf();
      if (formattingKind === "absent") delete table.formatting;
      if (formattingKind === "empty") table.formatting = {};
      if (formattingKind === "sourceXml")
        table.formatting = { sourceXml: "<w:tblPr/>" };
      const baseline = documentOf(table);
      const operation = {
        ...tableTarget,
        type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
        columnWidths: [510, 620, 730],
      } satisfies DocumentOp;
      const direct = applied(baseline, operation);
      const tracked = applied(baseline, {
        ...operation,
        revision: revision(410),
        newIds: { revision: [411] },
      } satisfies DocumentOp);
      const rejected = resolved(
        tracked.document,
        [410, 411],
        REVISION_DECISIONS.REJECT,
      );
      exact(rejected.document, baseline);
      const accepted = resolved(
        tracked.document,
        [410, 411],
        REVISION_DECISIONS.ACCEPT,
      );
      exact(accepted.document, direct.document);
    },
  );

  test("direct grid edits invert own undefined formatting and tracked edits refuse it", () => {
    const table = tableOf();
    table.formatting = undefined;
    const baseline = documentOf(table);
    applied(baseline, {
      ...tableTarget,
      type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
      columnWidths: [510, 620, 730],
    });
    refused(
      baseline,
      {
        ...tableTarget,
        type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
        columnWidths: [510, 620, 730],
        revision: revision(420),
        newIds: { revision: [421] },
      },
      DOCUMENT_OP_REFUSAL_REASONS.TABLE_SNAPSHOT_PRESENCE,
    );
  });

  test("tracked insertion resolves cells before the grid snapshot", () => {
    const baseline = documentOf(tableOf());
    const direct = applied(baseline, {
      ...tableTarget,
      type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
      column: 1,
      width: 550,
      newBlockIds: ["00000301", "00000302"],
    });
    expect(tableIn(direct.document).columnWidths).toEqual([500, 550, 600, 700]);
    expect(tableIn(direct.document).rows.at(0)?.cells).toHaveLength(4);
    const tracked = applied(baseline, {
      ...tableTarget,
      type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
      column: 1,
      width: 550,
      newBlockIds: ["00000301", "00000302"],
      revision: revision(500),
      newIds: { revision: [501, 502, 503] },
    });
    exact(
      resolved(
        tracked.document,
        [500, 501, 502, 503],
        REVISION_DECISIONS.REJECT,
      ).document,
      baseline,
    );
    exact(
      resolved(
        tracked.document,
        [500, 501, 502, 503],
        REVISION_DECISIONS.ACCEPT,
      ).document,
      direct.document,
    );
  });

  test("tracked vertical splits resolve to the direct edit or original with wire undo and redo", async () => {
    const row = fc.record({
      texts: fc.array(fc.string({ maxLength: 16 }), {
        minLength: 1,
        maxLength: 3,
      }),
      width: fc.integer({ min: 101, max: 5000 }),
      noWrap: fc.boolean(),
      verticalAlign: fc.constantFrom("top", "center", "bottom"),
      bold: fc.boolean(),
    });
    await assertProperty(
      fc.property(
        fc.array(row, { minLength: 2, maxLength: 5 }),
        fc.integer({ min: 1, max: 3 }),
        (rows, span) => {
          const id = (value: number) =>
            value.toString(16).toUpperCase().padStart(8, "0");
          const baseline = documentOf({
            type: "table",
            formatting: { layout: "fixed", styleId: "base" },
            columnWidths: Array.from({ length: span + 1 }, () => 700),
            rows: rows.map((value, index) => ({
              type: "tableRow",
              formatting: { header: index === 0, cantSplit: index % 2 === 0 },
              cells: [
                {
                  type: "tableCell",
                  formatting: {
                    vMerge: index === 0 ? "restart" : "continue",
                    ...(span === 1 ? {} : { gridSpan: span }),
                    width: { type: "dxa", value: value.width },
                    noWrap: value.noWrap,
                    verticalAlign: value.verticalAlign,
                  },
                  content: value.texts.map((text, offset) => ({
                    type: "paragraph",
                    paraId: id(0x1000 + index * 16 + offset),
                    formatting: {
                      alignment: index % 2 === 0 ? "left" : "right",
                    },
                    content:
                      text === ""
                        ? []
                        : [
                            {
                              type: "run",
                              formatting: { bold: value.bold },
                              content: [{ type: "text", text }],
                            },
                          ],
                  })),
                },
                {
                  type: "tableCell",
                  content: [paragraph(id(0x100f + index * 16), "beside")],
                },
              ],
            })),
          });
          const intent = {
            type: "table",
            operation: {
              type: DOCUMENT_OP_TYPES.SPLIT_CELL,
              story: OP_STORIES.MAIN,
              blockId: id(0x1000),
            },
          } as const;
          // The public allocator must supply the extra merge records as well
          // as each row's property record and any inserted column cells.
          const allocation = allocateEditorIntentIds(baseline, intent).unwrap();
          const directPlan = compileEditorIntent(baseline, {
            intent,
            mode: { type: "editing", newIds: allocation.newIds },
          }).unwrap();
          const trackedPlan = compileEditorIntent(baseline, {
            intent,
            mode: {
              type: "suggesting",
              revision: revision(allocation.revisionId),
              newIds: allocation.newIds,
            },
          }).unwrap();
          const directOp = directPlan.ops.at(0);
          const trackedOp = trackedPlan.ops.at(0);
          if (!directOp || !trackedOp)
            throw new Error("Both plans emit a split.");
          const direct = appliedWithWireHistory(baseline, directOp);
          const tracked = appliedWithWireHistory(baseline, trackedOp);
          const revisions = tracked.revisions ?? [];
          for (const decision of [
            REVISION_DECISIONS.ACCEPT,
            REVISION_DECISIONS.REJECT,
          ]) {
            const expected =
              decision === REVISION_DECISIONS.ACCEPT
                ? direct.document
                : baseline;
            const resolve = (
              document: Document,
              revisionIds: readonly number[],
            ) =>
              appliedWithWireHistory(document, {
                type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
                story: OP_STORIES.MAIN,
                revisionIds,
                decision,
              });
            exact(resolve(tracked.document, revisions).document, expected);
            // A pure vertical split supports resolving the owner's property
            // record before the paired cellMerge records, as vertical merge does.
            if (span !== 1) continue;
            const propertyId = tableIn(tracked.document)
              .rows.at(0)
              ?.cells.at(0)
              ?.propertyChanges?.at(0)?.info.id;
            if (propertyId === undefined)
              throw new Error("The owner has a property record.");
            const partial = resolve(tracked.document, [propertyId]);
            exact(
              resolve(
                partial.document,
                revisions.filter((revisionId) => revisionId !== propertyId),
              ).document,
              expected,
            );
          }
          expect(revisions).toHaveLength(rows.length * (span + 1));
        },
      ),
      {
        id: "tracked vertical splits resolve to the direct edit or original with wire undo and redo",
        numRuns: 80,
      },
    );
  });

  test.each(["absent", "empty"] as const)(
    "tracked column insertion preserves %s table formatting",
    (formattingKind) => {
      const table = tableOf();
      if (formattingKind === "absent") delete table.formatting;
      if (formattingKind === "empty") table.formatting = {};
      const baseline = documentOf(table);
      const op = {
        ...tableTarget,
        type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
        column: 1,
        width: 550,
        newBlockIds: ["00000311", "00000312"],
      } satisfies DocumentOp;
      const direct = applied(baseline, op);
      const tracked = applied(baseline, {
        ...op,
        revision: revision(430),
        newIds: { revision: [431, 432, 433] },
      } satisfies DocumentOp);
      exact(
        resolved(
          tracked.document,
          [430, 431, 432, 433],
          REVISION_DECISIONS.REJECT,
        ).document,
        baseline,
      );
      exact(
        resolved(
          tracked.document,
          [430, 431, 432, 433],
          REVISION_DECISIONS.ACCEPT,
        ).document,
        direct.document,
      );
    },
  );

  test("tracked deletion accepts to the direct grid change and rejects to baseline", () => {
    const baseline = documentOf(tableOf());
    const direct = applied(baseline, {
      ...tableTarget,
      type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
      column: 1,
    });
    expect(tableIn(direct.document).columnWidths).toEqual([500, 700]);
    expect(tableIn(direct.document).rows.at(0)?.cells).toHaveLength(2);
    const tracked = applied(baseline, {
      ...tableTarget,
      type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
      column: 1,
      revision: revision(600),
      newIds: { revision: [601, 602, 603] },
    });
    exact(
      resolved(
        tracked.document,
        [600, 601, 602, 603],
        REVISION_DECISIONS.REJECT,
      ).document,
      baseline,
    );
    exact(
      resolved(
        tracked.document,
        [600, 601, 602, 603],
        REVISION_DECISIONS.ACCEPT,
      ).document,
      direct.document,
    );
  });

  test("tracked horizontal split rejects through the owner cell property snapshot", () => {
    const baseTable = tableOf();
    const firstRow = baseTable.rows.at(0);
    if (firstRow === undefined) throw new Error("The fixture has a first row.");
    const first = firstRow.cells.at(0);
    const last = firstRow.cells.at(2);
    if (first === undefined || last === undefined)
      throw new Error("The fixture cells exist.");
    baseTable.rows[0] = {
      ...firstRow,
      cells: [{ ...first, formatting: { gridSpan: 2 } }, last],
    };
    const baseline = documentOf(baseTable);
    const direct = applied(baseline, {
      ...tableTarget,
      type: DOCUMENT_OP_TYPES.SPLIT_CELL,
      newBlockIds: ["00000303"],
    });
    expect(tableIn(direct.document).rows.at(0)?.cells).toHaveLength(3);
    expect(
      tableIn(direct.document).rows.at(0)?.cells.at(0)?.formatting?.gridSpan,
    ).toBeUndefined();
    const tracked = applied(baseline, {
      ...tableTarget,
      type: DOCUMENT_OP_TYPES.SPLIT_CELL,
      newBlockIds: ["00000303"],
      revision: revision(650),
      newIds: { revision: [651] },
    });
    exact(
      resolved(tracked.document, [650, 651], REVISION_DECISIONS.REJECT)
        .document,
      baseline,
    );
    exact(
      resolved(tracked.document, [650, 651], REVISION_DECISIONS.ACCEPT)
        .document,
      direct.document,
    );
  });

  test.each(["absent", "empty"] as const)(
    "tracked pure vertical merge resolves paired and partial revisions with %s formatting",
    (formattingKind) => {
      const table = tableOf();
      for (const row of table.rows) {
        const cell = row.cells.at(0);
        if (cell === undefined) throw new Error("The merge cells exist.");
        if (formattingKind === "empty") cell.formatting = {};
        else delete cell.formatting;
      }
      const second = table.rows.at(1)?.cells.at(0);
      if (second === undefined)
        throw new Error("The continuation cell exists.");
      second.content = [paragraph("00000020", "")];
      const baseline = documentOf(table);
      const direct = applied(baseline, {
        ...tableTarget,
        type: DOCUMENT_OP_TYPES.MERGE_CELLS,
        top: 0,
        bottom: 2,
        left: 0,
        right: 1,
        newBlockIds: [],
      });
      const tracked = applied(baseline, {
        ...tableTarget,
        type: DOCUMENT_OP_TYPES.MERGE_CELLS,
        top: 0,
        bottom: 2,
        left: 0,
        right: 1,
        newBlockIds: [],
        revision: revision(660),
        newIds: { revision: [661, 662, 663] },
      });
      const trackedTable = tableIn(tracked.document);
      const owner = trackedTable.rows.at(0)?.cells.at(0);
      const continuation = trackedTable.rows.at(1)?.cells.at(0);
      if (owner?.structuralChange?.type !== "tableCellMerge")
        throw new Error("The owner cell has a cellMerge record.");
      if (continuation?.structuralChange?.type !== "tableCellMerge")
        throw new Error("The continuation cell has a cellMerge record.");
      const ownerProperty = owner.propertyChanges?.at(0);
      const continuationProperty = continuation.propertyChanges?.at(0);
      if (ownerProperty === undefined || continuationProperty === undefined)
        throw new Error("Both vertical cells have paired revision records.");
      const ownerMergeId = owner.structuralChange.info.id;
      const ownerPropertyId = ownerProperty.info.id;
      const continuationMergeId = continuation.structuralChange.info.id;
      const continuationPropertyId = continuationProperty.info.id;

      for (const decision of [
        REVISION_DECISIONS.ACCEPT,
        REVISION_DECISIONS.REJECT,
      ]) {
        const propertyResolved = resolved(
          tracked.document,
          [ownerPropertyId],
          decision,
        );
        const partialTable = tableIn(propertyResolved.document);
        expect(
          partialTable.rows.at(0)?.cells.at(0)?.structuralChange?.info.id,
        ).toBe(ownerMergeId);
        expect(
          partialTable.rows.at(0)?.cells.at(0)?.propertyChanges,
        ).toBeUndefined();
        expect(partialTable.rows.at(0)?.cells.at(0)?.formatting?.vMerge).toBe(
          "restart",
        );
        expect(
          tableGrid(partialTable, DOCUMENT_OP_TYPES.MERGE_CELLS).isOk(),
        ).toBe(true);

        const remaining = [
          ownerMergeId,
          continuationMergeId,
          continuationPropertyId,
        ];
        const final = resolved(propertyResolved.document, remaining, decision);
        if (decision === REVISION_DECISIONS.ACCEPT)
          exact(final.document, direct.document);
        else if (formattingKind === "absent") exact(final.document, baseline);
        else {
          // OOXML has no distinction between absent and empty formatting once its tcPrChange was resolved alone.
          const rejectedTable = tableIn(final.document);
          expect(
            rejectedTable.rows.at(0)?.cells.at(0)?.formatting?.vMerge,
          ).toBeUndefined();
          expect(
            rejectedTable.rows.at(1)?.cells.at(0)?.formatting?.vMerge,
          ).toBeUndefined();
          expect(
            tableGrid(rejectedTable, DOCUMENT_OP_TYPES.MERGE_CELLS).isOk(),
          ).toBe(true);
        }
      }
      exact(
        resolved(
          tracked.document,
          [
            ownerMergeId,
            ownerPropertyId,
            continuationMergeId,
            continuationPropertyId,
          ],
          REVISION_DECISIONS.REJECT,
        ).document,
        baseline,
      );
      exact(
        resolved(
          tracked.document,
          [
            ownerMergeId,
            ownerPropertyId,
            continuationMergeId,
            continuationPropertyId,
          ],
          REVISION_DECISIONS.ACCEPT,
        ).document,
        direct.document,
      );
    },
  );

  test("vertical cellMerge marks resolve their current and original merge states", () => {
    const table = tableOf();
    const first = table.rows.at(0)?.cells.at(0);
    const second = table.rows.at(1)?.cells.at(0);
    if (first === undefined || second === undefined)
      throw new Error("The merge cells exist.");
    first.formatting = { vMerge: "restart" };
    second.formatting = { vMerge: "continue" };
    second.structuralChange = {
      type: "tableCellMerge",
      info: { id: 700, author: "Reviewer" },
      verticalMerge: "continue",
      verticalMergeOriginal: "rest",
    };
    const baseline = documentOf(table);
    const accepted = resolved(baseline, [700], REVISION_DECISIONS.ACCEPT);
    expect(
      tableIn(accepted.document).rows.at(1)?.cells.at(0)?.formatting?.vMerge,
    ).toBe("continue");
    expect(
      tableIn(accepted.document).rows.at(1)?.cells.at(0)?.structuralChange,
    ).toBeUndefined();
    const rejected = resolved(baseline, [700], REVISION_DECISIONS.REJECT);
    expect(
      tableIn(rejected.document).rows.at(1)?.cells.at(0)?.formatting?.vMerge,
    ).toBe("restart");
    expect(
      tableIn(rejected.document).rows.at(1)?.cells.at(0)?.structuralChange,
    ).toBeUndefined();
  });

  test("stale table inverses refuse atomically", () => {
    const baseline = documentOf(tableOf());
    const originalTable = tableIn(baseline);
    refused(
      baseline,
      {
        type: DOCUMENT_OP_TYPES.SET_TABLE,
        ...tableTarget,
        expected: { ...originalTable, columnWidths: [1, 2, 3] },
        table: originalTable,
      },
      DOCUMENT_OP_REFUSAL_REASONS.STALE,
    );
  });

  test("a cell removed from part of a column hands its columns to the cell beside it", () => {
    const baseline = documentOf(tableOf());
    const markedTable = tableIn(baseline);
    const middle = markedTable.rows.at(0)?.cells.at(1);
    const first = markedTable.rows.at(1)?.cells.at(0);
    if (middle === undefined || first === undefined)
      throw new Error("The target cells exist.");
    middle.structuralChange = {
      type: "tableCellDeletion",
      info: { id: 800, author: "Reviewer" },
    };
    first.structuralChange = {
      type: "tableCellDeletion",
      info: { id: 801, author: "Reviewer" },
    };
    const accepted = tableIn(
      resolved(baseline, [800, 801], REVISION_DECISIONS.ACCEPT).document,
    );
    // The grid keeps every column; the cell before the removed one widens,
    // or the one after it when it started its row.
    expect(accepted.columnWidths).toEqual([500, 600, 700]);
    expect(
      accepted.rows.map((row) =>
        row.cells.map((cell) => ({
          id:
            cell.content.at(0)?.type === "paragraph"
              ? cell.content.at(0)?.paraId
              : undefined,
          span: gridSpanInColumns(cell.formatting?.gridSpan),
          tracked: cell.structuralChange !== undefined,
        })),
      ),
    ).toEqual([
      [
        { id: "00000010", span: 2, tracked: false },
        { id: "00000012", span: 1, tracked: false },
      ],
      [
        { id: "00000021", span: 2, tracked: false },
        { id: "00000022", span: 1, tracked: false },
      ],
    ]);
    const rejected = tableIn(
      resolved(baseline, [800, 801], REVISION_DECISIONS.REJECT).document,
    );
    expect(rejected.rows.map((row) => row.cells.length)).toEqual([3, 3]);
  });
});

test("imported grid and table property histories resolve with the selected baseline and exact inverse", async () => {
  await assertProperty(
    fc.property(
      fc.integer({ min: 10, max: 10000 }),
      fc.integer({ min: 10, max: 10000 }),
      fc.integer({ min: 10, max: 10000 }),
      fc.boolean(),
      fc.boolean(),
      (originalWidth, intermediateWidth, currentWidth, reject, selectBoth) => {
        const table = tableOf();
        const dxa = (value: number) =>
          ({
            value,
            type: "dxa",
          }) as const;
        table.formatting = {
          width: dxa(currentWidth),
          gridChange: { id: 503, columns: [510, 610, 710].map(gridColumnOf) },
        };
        table.propertyChanges = [
          {
            type: "tablePropertyChange",
            info: revision(501),
            previousFormatting: { width: dxa(originalWidth) },
          },
          {
            type: "tablePropertyChange",
            info: revision(502),
            previousFormatting: { width: dxa(intermediateWidth) },
          },
        ];
        const before = documentOf(table);
        const result = resolved(
          before,
          selectBoth ? [501, 502, 503] : [502, 503],
          reject ? REVISION_DECISIONS.REJECT : REVISION_DECISIONS.ACCEPT,
        );
        const after = tableIn(result.document);
        let expectedWidth = currentWidth;
        if (reject)
          expectedWidth = selectBoth ? originalWidth : intermediateWidth;
        expect(after.formatting?.width).toEqual(dxa(expectedWidth));
        expect(after.formatting?.gridChange).toBeUndefined();
        expect(after.columnWidths).toEqual(
          reject ? [510, 610, 710] : [500, 600, 700],
        );
        expect(after.propertyChanges?.map(({ info }) => info.id) ?? []).toEqual(
          selectBoth ? [] : [501],
        );
        exact(
          applyDocumentOps(result.document, result.inverse).unwrap().document,
          before,
        );
      },
    ),
    {
      id: "imported grid and table property histories resolve with the selected baseline and exact inverse",
    },
  );
});

describe("table edits in every story", () => {
  const stories = [
    { kind: "header", rId: "rIdHeader" },
    { kind: "footer", rId: "rIdFooter" },
    { kind: "footnote", id: 2 },
    { kind: "endnote", id: 3 },
  ] as const;
  type Story = (typeof stories)[number];

  /** The body holds a paragraph only; `story` holds the fixture table. */
  const storyDocument = (story: Story, table: Table): Document => {
    const content = [
      paragraph("00000001", "before"),
      table,
      paragraph("00000002", "after"),
    ];
    const document: Document = {
      package: { document: { content: [paragraph("00000003", "body")] } },
    };
    switch (story.kind) {
      case "header":
        document.package.headers = new Map([
          [story.rId, { type: "header", hdrFtrType: "default", content }],
        ]);
        return document;
      case "footer":
        document.package.footers = new Map([
          [story.rId, { type: "footer", hdrFtrType: "default", content }],
        ]);
        return document;
      case "footnote":
        document.package.footnotes = [
          { type: "footnote", id: story.id, noteType: "normal", content },
        ];
        return document;
      case "endnote":
        document.package.endnotes = [
          { type: "endnote", id: story.id, noteType: "normal", content },
        ];
        return document;
      default: {
        const unreachable: never = story;
        return unreachable;
      }
    }
  };

  for (const story of stories)
    test.each(["table", "row", "cell"] as const)(
      `%s property revisions in a ${story.kind} accept to the direct edit and reject to baseline`,
      (kind) => {
        const baseline = storyDocument(story, tableOf());
        const id = 300;
        const direct = applied(baseline, { ...propertyEdit(kind), story });
        const tracked = applied(baseline, {
          ...propertyEdit(kind, revision(id)),
          story,
        });
        const resolve = (decision: "accept" | "reject") =>
          applied(tracked.document, {
            type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
            story,
            revisionIds: [id],
            decision,
          }).document;
        exact(resolve(REVISION_DECISIONS.REJECT), baseline);
        exact(resolve(REVISION_DECISIONS.ACCEPT), direct.document);
      },
    );

  test.each(stories)(
    "a column inserted into a $kind table edits that story only",
    (story) => {
      const baseline = storyDocument(story, tableOf());
      const edited = applied(baseline, {
        type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
        story,
        blockId: "00000010",
        column: 1,
        width: 400,
        newBlockIds: ["00000030", "00000031"],
      });
      expect(edited.document.package.document).toBe(baseline.package.document);
      const table = findStoryBody(edited.document, story)?.content.at(1);
      if (table?.type !== "table")
        throw new Error("The story keeps its table.");
      expect(table.rows.map(({ cells }) => cells.length)).toEqual([4, 4]);
    },
  );
});

test("cell batches preserve target order, revisions and exact undo", async () => {
  await assertProperty(
    fc.property(
      fc.shuffledSubarray(
        [
          "00000010",
          "00000011",
          "00000012",
          "00000020",
          "00000021",
          "00000022",
        ],
        { minLength: 1 },
      ),
      fc.boolean(),
      fc.boolean(),
      fc.array(fc.boolean(), { maxLength: 6 }),
      (ids, tracked, pending, skip) => {
        const original = documentOf(tableOf());
        const before = pending
          ? applied(original, propertyEdit("cell", revision(20))).document
          : original;
        const [first, ...rest] = ids.map((blockId, index) => ({
          blockId,
          patch: { fitText: skip[index] ? null : index % 2 === 0 },
        }));
        if (!first) throw new Error("Missing first cell");
        const common = {
          type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
          story: OP_STORIES.MAIN,
        } as const;
        const intent = {
          type: "table",
          operation: { ...common, cells: [first, ...rest] },
        } as const;
        const { revisionId, newIds } = allocateEditorIntentIds(
          before,
          intent,
        ).unwrap();
        const plan = compileEditorIntent(before, {
          intent,
          mode: tracked
            ? { type: "suggesting", revision: revision(revisionId), newIds }
            : { type: "editing", newIds },
        }).unwrap();
        expect(plan.ops).toHaveLength(1);
        const compiled = plan.ops.at(0);
        if (!compiled) throw new Error("Missing compiled operation");
        const result = appliedWithWireHistory(before, compiled);
        const changes = ids.filter((_, index) => !skip[index]).length;
        expect(result.inverse.map((op) => op.type)).toEqual(
          changes ? [DOCUMENT_OP_TYPES.SET_TABLE] : [],
        );
        const stamps = [revisionId, ...newIds.revision];
        let used = 0;
        const singles = applyDocumentOps(
          before,
          [first, ...rest].map((cell, index): DocumentOp => {
            const op = {
              type: common.type,
              story: common.story,
              cells: [cell],
            } as const;
            if (!tracked) return op;
            const id = stamps[used];
            if (id === undefined) throw new Error("Missing revision id");
            if (!skip[index]) used++;
            return Object.assign({}, op, { revision: revision(id) });
          }),
        ).unwrap();
        exact(result.document, singles.document);
        exact(
          applyDocumentOps(singles.document, singles.inverse).unwrap().document,
          before,
        );
      },
    ),
    {
      id: "cell batches preserve single cell edits and undo",
      numRuns: 48,
      examples: [
        [false, false, false],
        [true, false, false],
        [false, true, false],
        [false, false, true],
        [true, true, true],
      ].map((skip): [string[], boolean, boolean, boolean[]] => [
        ["00000022", "00000010", "00000012"],
        true,
        true,
        skip,
      ]),
    },
  );
});

test("cell batches require distinct cells of the same table", () => {
  const table = tableOf();
  table.rows[0]?.cells[0]?.content.push(paragraph("00000033"));
  const before = documentOf(table);
  const foreign = tableOf();
  foreign.rows.forEach((row) =>
    row.cells.forEach((cell) => {
      for (const child of cell.content)
        if (child.type === "paragraph")
          child.paraId = "1" + child.paraId?.slice(1);
    }),
  );
  before.package.document.content.push(foreign);
  for (const blockId of ["00000010", "00000033", "10000010", "00000099"]) {
    const result = applyDocumentOp(before, {
      type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
      story: OP_STORIES.MAIN,
      cells: [
        { blockId: "00000010", patch: { fitText: true } },
        { blockId, patch: { noWrap: true } },
      ],
    });
    expect(result.isErr()).toBe(true);
    expect(table.rows[0]?.cells[0]?.formatting).toBeUndefined();
  }
});
