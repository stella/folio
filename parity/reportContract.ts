import { z } from "zod";

import { type CorpusReport, REVIEW_VIEWS } from "./types";

const count = z.number().int().nonnegative();
const score = z.number().min(0).max(1);
const line = { page: count, text: z.string() };
const drift = { ...line, deltaPt: z.number() };

/** Keep the payload specific to each comparison result throughout analysis. */
const divergence = z.discriminatedUnion("kind", [
  z.object({ kind: z.literal("page-count"), reference: count, folio: count }),
  z.object({
    kind: z.literal("pagination"),
    text: z.string(),
    referencePage: count,
    folioPage: count,
  }),
  z.object({
    kind: z.literal("line-break"),
    page: count,
    referenceTexts: z.array(z.string()),
    folioTexts: z.array(z.string()),
  }),
  z.object({ kind: z.literal("missing-line"), ...line }),
  z.object({ kind: z.literal("extra-line"), ...line }),
  z.object({ kind: z.literal("x-drift"), ...drift }),
  z.object({ kind: z.literal("width-drift"), ...drift }),
  z.object({ kind: z.literal("y-drift"), ...line, residualPt: z.number() }),
  z.object({
    kind: z.literal("text-mismatch"),
    page: count,
    referenceText: z.string(),
    folioText: z.string(),
  }),
]);

export type Divergence = z.infer<typeof divergence>;

const view = z.enum(REVIEW_VIEWS);
const attributes = z.array(z.object({ features: z.array(z.string()) }));
const features = z.array(z.string());

// Project only the fields needed for analysis. HTML assets, renderer metadata
// and clusters remain on the full report written by the CLI.
const result = z.object({
  file: z.string(),
  score,
  referencePages: count,
  folioPages: count,
  totalReferenceLines: count,
  divergences: z.array(divergence),
  attributed: attributes,
  docFeatures: features,
  reviewView: view,
  fontEnvironment: z
    .object({
      status: z.string(),
      comparedLines: count,
      matchingLines: count,
    })
    .optional(),
  rasterComparison: z
    .discriminatedUnion("status", [
      z.object({
        status: z.literal("empty"),
        pages: z.tuple([]),
        score: z.never().optional(),
      }),
      z.object({ status: z.literal("compared"), score }),
    ])
    .optional(),
});

const failure = z.object({
  file: z.string(),
  reviewView: view,
  errorName: z.string(),
  errorMessage: z.string(),
});
const legacyFailure = failure.extend({ reviewView: view.default("default") });

// Attribution is indexed by divergence in the analysis output.
const alignedResult = result.refine(
  (doc) => doc.attributed.length === doc.divergences.length,
  { path: ["attributed"], message: "Expected one attribution per divergence" },
);

const VERSION = 1;
const current = z.object({
  schemaVersion: z.literal(VERSION),
  results: z.array(alignedResult),
  failures: z.array(failure).optional(),
});

const legacyResult = result.extend({
  attributed: attributes.default([]),
  docFeatures: features.default([]),
  reviewView: view.default("default"),
});
const legacy = z.object({
  results: z.array(legacyResult),
  failures: z.array(legacyFailure).optional(),
});

export type AnalysisReport = z.output<typeof current>;

export const parseAnalysisReport = (input: unknown): AnalysisReport => {
  if (typeof input === "object" && input !== null && "schemaVersion" in input) {
    return current.parse(input);
  }
  const { results, failures: errors } = legacy.parse(input);
  return { schemaVersion: VERSION, results, failures: errors };
};

/** Check compatibility without cloning the corpus at runtime. */
type VersionedReport = CorpusReport & z.input<typeof current>;

export const versionedReport = (report: CorpusReport): VersionedReport => ({
  ...report,
  schemaVersion: VERSION,
});
