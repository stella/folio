import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  cell,
  row,
  table,
  textParagraph,
  wordPackage,
} from "../test/consumer-scenarios/support/structure-fixtures";
import { assertProperty, propertyTestTimeout } from "../test/property-testing";
import { checkMutatedDocument } from "./lib/structure-oracle-cli";

/** Editor-shaped row insertions and nothing else, marked on the rows only. */
const rowInsertions = {
  tables: {
    table: 1,
    insertRow: 0.6,
    deleteRow: 0,
    combinedMarks: 0,
    reformat: 0,
    crossCellBookmark: 0,
    noteInCell: 0,
    noteInRemovedRow: 0,
    rowWrapper: 0,
    allRowsRemoved: 0,
  },
  body: false,
  transforms: ["accept", "reject"],
} as const;

const plain = (text: string) => [textParagraph(text)];

/**
 * A table whose first column merges down the first three rows: a row
 * inserted after one of them copies its merge, as an editor inserting a row
 * below writes it.
 */
const mergedTable = (): Promise<Uint8Array> =>
  wordPackage({
    body:
      table([
        row({
          cells: [
            cell({ paragraphs: plain("Merged"), merge: "restart" }),
            cell({ paragraphs: plain("B1") }),
          ],
        }),
        row({
          cells: [
            cell({ paragraphs: [textParagraph("")], merge: "continue" }),
            cell({ paragraphs: plain("B2") }),
          ],
        }),
        row({
          cells: [
            cell({ paragraphs: [textParagraph("")], merge: "continue" }),
            cell({ paragraphs: plain("B3") }),
          ],
        }),
        row({
          cells: [
            cell({ paragraphs: plain("A4") }),
            cell({ paragraphs: plain("B4") }),
          ],
        }),
      ]) + textParagraph("After"),
  });

test(
  "rows inserted inside a vertical merge resolve to the merges the document states",
  async () => {
    const source = await mergedTable();
    await assertProperty(
      fc.asyncProperty(fc.integer({ min: 2000, max: 2063 }), async (seed) => {
        const result = await checkMutatedDocument(source, seed, rowInsertions);
        if ((result.features["insertRow"] ?? 0) === 0) return;
        expect(
          result.findings.map(({ transform, verdict, detail }) => ({
            transform,
            verdict,
            detail,
          })),
        ).toEqual([
          { transform: "accept", verdict: "match", detail: "" },
          { transform: "reject", verdict: "match", detail: "" },
        ]);
      }),
      {
        id: "rows inserted inside a vertical merge resolve to the merges the document states",
        numRuns: 6,
      },
    );
  },
  propertyTestTimeout(10_000),
);
