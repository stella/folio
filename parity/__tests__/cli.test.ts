import { describe, expect, test } from "bun:test";

import { isFullyClean, parseArgs } from "../cli";
import { parseAnalysisReport, versionedReport } from "../reportContract";
import type {
  CorpusReport,
  Divergence,
  FeatureAttributedResult,
} from "../types";

describe("parity CLI args", () => {
  test("parses --help and -h without treating them as input documents", () => {
    for (const arg of ["--help", "-h"]) {
      const flags = parseArgs([arg]);
      expect(flags.help).toBe(true);
      expect(flags.paths).toEqual([]);
    }
  });

  test("parses an explicit JSON output path without treating it as an input document", () => {
    const flags = parseArgs([
      "fixture.docx",
      "--max-pages",
      "3",
      "--output",
      "/tmp/out.json",
    ]);
    expect(flags.paths).toEqual(["fixture.docx"]);
    expect(flags.maxPages).toBe(3);
    expect(flags.outputPath).toBe("/tmp/out.json");
  });

  test("parses the explicit playground server reuse opt-in", () => {
    const flags = parseArgs(["fixture.docx", "--reuse-server"]);
    expect(flags.paths).toEqual(["fixture.docx"]);
    expect(flags.reuseServer).toBe(true);
  });

  test("defaults to LibreOffice and accepts Word as an explicit reference", () => {
    expect(parseArgs(["fixture.docx"]).referenceId).toBe("libreoffice");
    expect(parseArgs(["fixture.docx", "--reference", "word"]).referenceId).toBe(
      "word",
    );
  });

  test("validates the reference renderer", () => {
    expect(() => parseArgs(["fixture.docx", "--reference"])).toThrow(
      "--reference requires libreoffice or word",
    );
    expect(() => parseArgs(["fixture.docx", "--reference", "pages"])).toThrow(
      "Unknown reference renderer: pages",
    );
  });

  test("keeps the old refresh flag as an alias", () => {
    expect(parseArgs(["--refresh-reference"]).refreshReference).toBe(true);
    expect(parseArgs(["--refresh-truth"]).refreshReference).toBe(true);
  });

  test("requires a path after --output", () => {
    expect(() => parseArgs(["fixture.docx", "--output"])).toThrow(
      "--output requires a file path",
    );
    expect(() => parseArgs(["fixture.docx", "--output", "--json"])).toThrow(
      "--output requires a file path",
    );
  });

  test("rejects fractional and partially numeric page limits", () => {
    for (const value of ["1.5", "2pages"]) {
      expect(() => parseArgs(["fixture.docx", "--max-pages", value])).toThrow(
        "--max-pages requires a positive integer",
      );
    }
  });
});

const makeResult = (
  rasterComparison: FeatureAttributedResult["rasterComparison"],
): FeatureAttributedResult => ({
  file: "fixture.docx",
  reviewView: "default",
  score: 1,
  referencePages: 1,
  folioPages: 1,
  totalReferenceLines: 0,
  matchedLines: 0,
  medianYOffsetPt: 0,
  divergences: [],
  attributed: [],
  docFeatures: [],
  ...(rasterComparison === undefined ? {} : { rasterComparison }),
});

const makeReport = (result: FeatureAttributedResult): CorpusReport => ({
  generatedAt: "2026-01-01T00:00:00.000Z",
  reference: { id: "libreoffice", displayName: "LibreOffice" },
  results: [result],
  clusters: [],
});

describe("parity clean status", () => {
  test("accepts absent raster diagnostics", () => {
    expect(isFullyClean(makeReport(makeResult(undefined)), [])).toBe(true);
  });

  test("accepts a perfect raster comparison", () => {
    expect(
      isFullyClean(
        makeReport(
          makeResult({
            status: "compared",
            score: 1,
            diffPixels: 0,
            totalPixels: 10,
            pages: [],
          }),
        ),
        [],
      ),
    ).toBe(true);
  });

  test("rejects empty and imperfect raster diagnostics", () => {
    expect(
      isFullyClean(makeReport(makeResult({ status: "empty", pages: [] })), []),
    ).toBe(false);
    expect(
      isFullyClean(
        makeReport(
          makeResult({
            status: "compared",
            score: 0.9,
            diffPixels: 1,
            totalPixels: 10,
            pages: [],
          }),
        ),
        [],
      ),
    ).toBe(false);
  });
});

describe("parity analysis report", () => {
  const line = { page: 1, text: "Title" };
  const divergences: Divergence[] = [
    { kind: "page-count", reference: 1, folio: 2 },
    { kind: "pagination", referencePage: 1, folioPage: 2, text: "Title" },
    {
      kind: "line-break",
      page: 1,
      referenceTexts: ["A B"],
      folioTexts: ["A", "B"],
    },
    { kind: "missing-line", ...line },
    { kind: "extra-line", ...line },
    { kind: "x-drift", ...line, deltaPt: -2 },
    { kind: "y-drift", ...line, residualPt: 0.5 },
    { kind: "width-drift", ...line, deltaPt: 4 },
    { kind: "text-mismatch", page: 1, referenceText: "A", folioText: "B" },
  ];
  const result = {
    ...makeResult({ status: "empty", pages: [] }),
    divergences,
    attributed: divergences.map((divergence) => ({ divergence, features: [] })),
  };
  const report = versionedReport(makeReport(result));

  test("round trips every divergence without inventing a raster score", () => {
    const parsed = parseAnalysisReport(JSON.parse(JSON.stringify(report)));
    expect(parsed.schemaVersion).toBe(1);
    expect(parsed.results[0]?.divergences).toEqual(divergences);
    expect(parsed.results[0]?.rasterComparison).toEqual({
      status: "empty",
      pages: [],
    });
  });

  test("defaults missing metadata only for unversioned input", () => {
    const legacy = {
      results: [
        {
          ...result,
          reviewView: undefined,
          attributed: undefined,
          docFeatures: undefined,
        },
      ],
    };
    expect(parseAnalysisReport(legacy).results[0]).toMatchObject({
      reviewView: "default",
      attributed: [],
      docFeatures: [],
    });
    const incomplete = { ...legacy, schemaVersion: 1 };
    const future = { ...report, schemaVersion: 2 };
    expect(() => parseAnalysisReport(incomplete)).toThrow();
    expect(() => parseAnalysisReport(future)).toThrow();
  });

  test("defaults unversioned failure views and checks current attribution", () => {
    const failure = {
      file: "failed.docx",
      errorName: "Error",
      errorMessage: "No output",
    };
    const legacy = { results: [result], failures: [failure] };
    expect(parseAnalysisReport(legacy).failures).toEqual([
      { ...failure, reviewView: "default" },
    ]);
    const current = { ...legacy, schemaVersion: 1 };
    expect(() => parseAnalysisReport(current)).toThrow();
    const misaligned = { ...report, results: [{ ...result, attributed: [] }] };
    expect(() => parseAnalysisReport(misaligned)).toThrow();
  });

  test("rejects incomplete or unfamiliar variants", () => {
    for (const invalid of [
      { kind: "pagination", referencePage: 1, text: "Title" },
      { kind: "x-drift", ...line },
      { kind: "y-drift", ...line },
      { kind: "future", ...line },
    ]) {
      const bad = { ...result, divergences: [invalid] };
      expect(() => parseAnalysisReport({ results: [bad] })).toThrow();
    }
    for (const rasterComparison of [
      { status: "compared" },
      { status: "empty", pages: [], score: 0 },
    ]) {
      const bad = { ...result, rasterComparison };
      expect(() => parseAnalysisReport({ results: [bad] })).toThrow();
    }
  });
});
