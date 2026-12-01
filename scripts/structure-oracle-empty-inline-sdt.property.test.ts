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

const EMPTY_INLINE_SDT_PARAGRAPH =
  '<w:p><w:r><w:t>Before </w:t></w:r><w:sdt><w:sdtPr><w:id w:val="136"/></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="137"/></w:sdtPr></w:sdt></w:sdtContent></w:sdt><w:r><w:t> after</w:t></w:r></w:p>';

const emptyInlineSdtDoc = (): Promise<Uint8Array> =>
  wordPackage({
    body:
      table([
        row({
          cells: [
            cell({ paragraphs: [EMPTY_INLINE_SDT_PARAGRAPH] }),
            cell({ paragraphs: [textParagraph("Peer cell")] }),
          ],
        }),
        row({
          cells: [
            cell({ paragraphs: [textParagraph("Second row A")] }),
            cell({ paragraphs: [textParagraph("Second row B")] }),
          ],
        }),
      ]) + textParagraph("Trailing paragraph with words"),
  });

test(
  "inline content controls without sdtContent survive tracked review transforms",
  async () => {
    const source = await emptyInlineSdtDoc();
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
        id: "inline content controls without sdtContent survive tracked review transforms",
        numRuns: 6,
      },
    );
  },
  propertyTestTimeout(10_000),
);
