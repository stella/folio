import { expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { UNSUPPORTED_CONSTRUCT } from "./display-list/unsupportedConstructs";
import { exportDocxToPdf } from "./export-pdf";
import { buildPdfExportFidelityReport } from "./export-pdf-fidelity";
import {
  readTestFont,
  TEST_FONTS_INSTALLED,
} from "./fonts/sfnt/__tests__/testFonts";

const timestamp = "2026-01-01T00:00:00.000Z";
const PACKAGE_PARTS = {
  "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  "_rels/.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
};

const WORD_NAMESPACES = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;

const documentBytes = async () => {
  const zip = new ZipArchive();
  for (const [path, xml] of Object.entries(PACKAGE_PARTS)) zip.set(path, xml);
  zip.set(
    "word/document.xml",
    `<w:document ${WORD_NAMESPACES}><w:body><w:p><w:r><w:t>Body text</w:t></w:r></w:p></w:body></w:document>`,
  );
  return (await zip.generate()).buffer;
};

test("all diagnostic combinations preserve counts, omit details and prioritize lost content", () => {
  for (let mask = 0; mask < 32; mask++) {
    const issues = (bit: number) =>
      mask & bit ? ["detail", "another detail"] : [];
    const diagnostics = {
      unsupported: issues(1).map((detail) => ({
        construct: UNSUPPORTED_CONSTRUCT.imageFormat,
        detail,
      })),
      layoutGaps: issues(2),
      unencodable: issues(4),
      measurementSubstitutions: issues(8),
      embeddingSubstitutions: issues(16),
    };
    const counts = {
      unsupported: issues(1).length,
      layoutGaps: issues(2).length,
      unencodable: issues(4).length,
      measurementSubstitutions: issues(8).length,
      embeddingSubstitutions: issues(16).length,
    };
    let status: ReturnType<typeof buildPdfExportFidelityReport>["status"] =
      "no-reported-loss";
    if (mask & 7) status = "degraded";
    else if (mask) status = "approximate";
    expect(buildPdfExportFidelityReport(diagnostics)).toEqual({
      status,
      counts,
    });
  }
});

test("export reports missing fonts while preserving the original diagnostics", async () => {
  const result = await exportDocxToPdf(await documentBytes(), {
    fonts: { load: () => [] },
    timestamp,
  });
  if (result.isErr()) throw result.error;
  const { fidelity, measurementSubstitutions, embeddingSubstitutions } =
    result.value;
  expect(measurementSubstitutions.length).toBeGreaterThan(0);
  expect(embeddingSubstitutions.length).toBeGreaterThan(0);
  expect(fidelity).toEqual({
    status: "approximate",
    counts: {
      unsupported: 0,
      layoutGaps: 0,
      unencodable: 0,
      measurementSubstitutions: measurementSubstitutions.length,
      embeddingSubstitutions: embeddingSubstitutions.length,
    },
  });
});

test.skipIf(!TEST_FONTS_INSTALLED)(
  "a fully covered export reports no issues",
  async () => {
    const latin = await readTestFont({ family: "arimo", subset: "latin" });
    const result = await exportDocxToPdf(await documentBytes(), {
      fonts: { load: () => [latin] },
      timestamp,
    });
    if (result.isErr()) throw result.error;
    expect(result.value.fidelity.status).toBe("no-reported-loss");
  },
);

test("hidden text remains visible in diagnostic counts without masking missing content", () => {
  const hidden = { construct: UNSUPPORTED_CONSTRUCT.hiddenRun };
  const input = {
    unsupported: [hidden],
    layoutGaps: [],
    unencodable: [],
    measurementSubstitutions: [],
    embeddingSubstitutions: [],
  };
  const report = buildPdfExportFidelityReport(input);
  expect(report.status).toBe("no-reported-loss");
  expect(report.counts.unsupported).toBe(1);
  expect(
    buildPdfExportFidelityReport({
      ...input,
      unsupported: [hidden, { construct: UNSUPPORTED_CONSTRUCT.mathRun }],
    }).status,
  ).toBe("degraded");
});
