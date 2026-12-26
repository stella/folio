import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  paragraph,
  reformattedRun,
  textParagraph,
  wordPackage,
} from "../test/consumer-scenarios/support/structure-fixtures";
import { assertProperty, propertyTestTimeout } from "../test/property-testing";
import { checkMutatedDocument } from "./lib/structure-oracle-cli";

const neutral = {
  tables: { table: 0 },
  body: {
    insertParagraph: 0,
    deleteParagraph: 0,
    sectionBreak: 1,
    textBox: 0,
  },
};

test(
  "neutral structure mutations still compare without an empty review write",
  async () => {
    const source = new Uint8Array(
      await Bun.file(
        new URL(
          "../parity/fixtures/isolated-page-furniture.docx",
          import.meta.url,
        ),
      ).arrayBuffer(),
    );
    await assertProperty(
      fc.property(fc.integer({ min: 2000, max: 2015 }), async (seed) => {
        const result = await checkMutatedDocument(source, seed, neutral);
        expect(result.features["sectionBreak"]).toBeGreaterThan(0);
        expect(
          result.findings.map(({ transform, verdict }) => ({
            transform,
            verdict,
          })),
        ).toEqual([
          { transform: "compare-accept", verdict: "match" },
          { transform: "compare-reject", verdict: "match" },
        ]);
      }),
      {
        id: "neutral structure mutations still compare without an empty review write",
        numRuns: 8,
      },
    );
  },
  propertyTestTimeout(10_000),
);

test("a property-only review still resolves when the mutation adds no revisions", async () => {
  const source = await wordPackage({
    body:
      paragraph({ content: reformattedRun("Reviewed formatting") }) +
      textParagraph("Plain") +
      textParagraph("Closing"),
  });
  const result = await checkMutatedDocument(source, 2006, neutral);
  expect(result.features).toEqual({ sectionBreak: 1 });
  expect(
    result.findings.map(({ transform, verdict }) => ({ transform, verdict })),
  ).toEqual([
    { transform: "accept", verdict: "match" },
    { transform: "reject", verdict: "match" },
  ]);
});
