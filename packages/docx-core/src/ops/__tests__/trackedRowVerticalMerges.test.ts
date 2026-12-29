/**
 * Resolving tracked rows and cell merges keeps the vertical merges the
 * resolved document states. Rejecting an inserted row gives back the rows
 * the source had, merges included: a merge the inserted row split joins
 * again and none of the inserted row's content stays. Accepting a recorded
 * `w:cellMerge` applies the merge it records when the cell states none.
 */
import { describe, expect, test } from "bun:test";

import type {
  Document,
  Paragraph,
  Table,
  TableCell,
  TableRow,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { contractViolation } from "../contract";
import { tableGrid } from "../tableGrid";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

type Merge = "restart" | "continue" | undefined;

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content:
    text === "" ? [] : [{ type: "run", content: [{ type: "text", text }] }],
});
const cell = (paraId: string, text: string, vMerge: Merge): TableCell => ({
  type: "tableCell",
  ...(vMerge === undefined ? {} : { formatting: { vMerge } }),
  content: [paragraph(paraId, text)],
});
const info = (id: number) => ({
  id,
  author: "Reviewer",
  date: "2026-05-06T07:08:09Z",
});
/** A two-column row whose first cell states `merge`. */
const row = (index: number, merge: Merge, inserted?: number): TableRow => ({
  type: "tableRow",
  ...(inserted === undefined
    ? {}
    : {
        structuralChange: { type: "tableRowInsertion", info: info(inserted) },
      }),
  cells: [
    cell(`000000${index}0`, merge === "continue" ? "" : `A${index}`, merge),
    cell(`000000${index}1`, `B${index}`, undefined),
  ],
});
const tableOf = (rows: TableRow[]): Table => ({
  type: "table",
  columnWidths: [2000, 2000],
  rows,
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
const firstTable = (document: Document): Table => {
  const table = document.package.document.content.find(
    (block) => block.type === "table",
  );
  if (table?.type !== "table") throw new Error("The table remains.");
  return table;
};
const resolve = (
  document: Document,
  revisionIds: readonly number[],
  decision: RevisionDecision,
): Document => {
  expect(contractViolation(document)).toBeUndefined();
  const result = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds,
    decision,
  });
  if (result.isErr()) throw result.error;
  expect(contractViolation(result.value.document)).toBeUndefined();
  const undone = applyDocumentOps(result.value.document, result.value.inverse);
  if (undone.isErr()) throw undone.error;
  expect(undone.value.document).toStrictEqual(document);
  return result.value.document;
};
const merges = (table: Table) =>
  table.rows.map((record) => record.cells.at(0)?.formatting?.vMerge);
const texts = (table: Table) =>
  table.rows.map((record) =>
    record.cells.map((entry) =>
      entry.content
        .flatMap((block) => (block.type === "paragraph" ? block.content : []))
        .flatMap((node) => (node.type === "run" ? node.content : []))
        .map((node) => (node.type === "text" ? node.text : ""))
        .join(""),
    ),
  );

describe("rejecting an inserted row inside a vertical merge", () => {
  for (const merge of ["restart", "continue"] as const)
    test(`gives back the merge it lies in (inserted cell ${merge})`, () => {
      const source = tableOf([
        row(1, "restart"),
        row(2, "continue"),
        row(3, "continue"),
        row(4, undefined),
      ]);
      const pending = tableOf([
        source.rows[0] ?? row(1, "restart"),
        row(9, merge, 50),
        ...source.rows.slice(1),
      ]);
      const rejected = firstTable(
        resolve(documentOf(pending), [50], REVISION_DECISIONS.REJECT),
      );
      expect(rejected).toStrictEqual(source);
      expect(
        tableGrid(rejected, DOCUMENT_OP_TYPES.SET_TABLE).isOk(),
      ).toBeTrue();
    });

  test("gives back one merge that several inserted rows split", () => {
    const source = tableOf([
      row(1, "restart"),
      row(2, "continue"),
      row(3, "continue"),
    ]);
    const pending = tableOf([
      row(1, "restart"),
      row(8, "restart", 50),
      row(2, "continue"),
      row(9, "restart", 51),
      row(3, "continue"),
    ]);
    const rejected = firstTable(
      resolve(documentOf(pending), [50, 51], REVISION_DECISIONS.REJECT),
    );
    expect(rejected).toStrictEqual(source);
  });

  test("with no merge above, hands its merge on to the rows that stay", () => {
    const pending = tableOf([
      row(1, undefined),
      row(9, "restart", 50),
      row(2, "continue"),
      row(3, "continue"),
    ]);
    const rejected = firstTable(
      resolve(documentOf(pending), [50], REVISION_DECISIONS.REJECT),
    );
    expect(merges(rejected)).toStrictEqual([undefined, "restart", "continue"]);
    expect(tableGrid(rejected, DOCUMENT_OP_TYPES.SET_TABLE).isOk()).toBeTrue();
  });

  test("accepting it keeps the merges as the rows state them", () => {
    const pending = tableOf([
      row(1, "restart"),
      row(9, "restart", 50),
      row(2, "continue"),
    ]);
    const accepted = firstTable(
      resolve(documentOf(pending), [50], REVISION_DECISIONS.ACCEPT),
    );
    expect(merges(accepted)).toStrictEqual(["restart", "restart", "continue"]);
    expect(texts(accepted).map((cells) => cells[0])).toStrictEqual([
      "A1",
      "A9",
      "",
    ]);
  });
});

describe("a recorded cell merge", () => {
  const original = (empty: boolean) => {
    const table = tableOf([
      row(1, undefined),
      row(2, undefined),
      row(3, undefined),
    ]);
    if (empty)
      for (const [index, entry] of table.rows.entries()) {
        if (index > 0)
          entry.cells[0] = cell(`000000${index + 1}0`, "", undefined);
      }
    return table;
  };
  const recorded = (empty: boolean): Table => {
    const table = original(empty);
    table.rows.forEach((record, index) => {
      const first = record.cells[0];
      if (first === undefined) throw new Error("The row has a first cell.");
      first.structuralChange = {
        type: "tableCellMerge",
        info: info(60 + index),
        verticalMerge: index === 0 ? "rest" : "continue",
      };
    });
    return table;
  };

  test("accepting empty records separately leaves no unpaired mark", () => {
    for (const order of [
      [60, 61, 62],
      [62, 61, 60],
    ]) {
      let doc = documentOf(recorded(true));
      for (const id of order) {
        doc = resolve(doc, [id], REVISION_DECISIONS.ACCEPT);
        expect(merges(firstTable(doc))).toEqual([
          undefined,
          undefined,
          undefined,
        ]);
      }
      expect(doc).toStrictEqual(documentOf(original(true)));
    }
  });

  test("a row of empty continuations closes when the merge is accepted", () => {
    const table = recorded(true);
    table.columnWidths = [2000];
    for (const entry of table.rows) entry.cells = entry.cells.slice(0, 1);
    const accepted = firstTable(
      resolve(documentOf(table), [60, 61, 62], REVISION_DECISIONS.ACCEPT),
    );
    expect(texts(accepted)).toEqual([["A1"]]);
    expect(merges(accepted)).toEqual([undefined]);
  });

  for (const empty of [true, false]) {
    const label = empty
      ? "empty cells merge"
      : "cells with words stay separate";
    test("accepted, " + label, () => {
      const accepted = firstTable(
        resolve(
          documentOf(recorded(empty)),
          [60, 61, 62],
          REVISION_DECISIONS.ACCEPT,
        ),
      );
      expect(merges(accepted)).toStrictEqual(
        empty
          ? ["restart", "continue", "continue"]
          : [undefined, undefined, undefined],
      );
      expect(texts(accepted)).toStrictEqual(texts(original(empty)));
      expect(
        accepted.rows.every((record) =>
          record.cells.every((entry) => entry.structuralChange === undefined),
        ),
      ).toBeTrue();
      expect(
        tableGrid(accepted, DOCUMENT_OP_TYPES.SET_TABLE).isOk(),
      ).toBeTrue();
    });
    test(
      "reject restores the original table where acceptance means " + label,
      () => {
        expect(
          resolve(
            documentOf(recorded(empty)),
            [60, 61, 62],
            REVISION_DECISIONS.REJECT,
          ),
        ).toStrictEqual(documentOf(original(empty)));
      },
    );
  }
});
