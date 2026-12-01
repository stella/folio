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

const tablesSeparatedByBookmarkedParagraph = (): Promise<Uint8Array> =>
  wordPackage({
    body:
      table([
        row({
          cells: [
            cell({ paragraphs: [textParagraph("Table 1 A")] }),
            cell({ paragraphs: [textParagraph("Table 1 B")] }),
          ],
        }),
      ]) +
      textParagraph("Between tables") +
      table([
        row({
          cells: [
            cell({ paragraphs: [textParagraph("Table 2 A")] }),
            cell({ paragraphs: [textParagraph("Table 2 B")] }),
          ],
        }),
      ]) +
      textParagraph("Trailing"),
  });

const twoRowTableDoc = (): Promise<Uint8Array> =>
  wordPackage({
    body:
      textParagraph("Before table") +
      table([
        row({
          cells: [
            cell({ paragraphs: [textParagraph("Row 1 A")] }),
            cell({ paragraphs: [textParagraph("Row 1 B")] }),
          ],
        }),
        row({
          cells: [
            cell({ paragraphs: [textParagraph("Row 2 A")] }),
            cell({ paragraphs: [textParagraph("Row 2 B")] }),
          ],
        }),
      ]) +
      textParagraph("After table"),
  });

const deleteAllRowsIndividually = {
  tables: {
    table: 1,
    insertRow: 0,
    deleteRow: 1,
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

test(
  "range marks running into a following table match the oracle after accept and reject",
  async () => {
    const source = await tablesSeparatedByBookmarkedParagraph();
    await assertProperty(
      fc.asyncProperty(fc.integer({ min: 2000, max: 2063 }), async (seed) => {
        const result = await checkMutatedDocument(source, seed, {
          transforms: ["accept", "reject"],
        });
        if (result.findings.length === 0) return;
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
        id: "range marks running into a following table match the oracle after accept and reject",
        numRuns: 6,
      },
    );
  },
  propertyTestTimeout(10_000),
);

test(
  "tables whose rows are all individually deleted match the oracle after accept and reject",
  async () => {
    const source = await twoRowTableDoc();
    await assertProperty(
      fc.asyncProperty(fc.integer({ min: 2000, max: 2063 }), async (seed) => {
        const result = await checkMutatedDocument(
          source,
          seed,
          deleteAllRowsIndividually,
        );
        if (result.findings.length === 0) return;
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
        id: "tables whose rows are all individually deleted match the oracle after accept and reject",
        numRuns: 6,
      },
    );
  },
  propertyTestTimeout(10_000),
);
