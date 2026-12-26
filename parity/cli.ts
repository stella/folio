#!/usr/bin/env bun
import { TaggedError } from "better-result";
/**
 * Multi-engine DOCX rendering comparison: CLI entry point.
 *
 * Usage:
 *   bun parity/cli.ts                          # full default corpus, HTML report
 *   bun parity/cli.ts path/to/file.docx        # one document
 *   bun parity/cli.ts --help                   # print usage
 *   bun parity/cli.ts some/dir --json          # machine-readable output
 *   bun parity/cli.ts path/to/file.docx --output parity.json
 *   bun parity/cli.ts --reference libreoffice  # open-source reference (default)
 *   bun parity/cli.ts --reference word         # optional proprietary reference
 *   bun parity/cli.ts --refresh-reference      # ignore cached reference exports
 *   bun parity/cli.ts --headed                 # show the folio browser window
 *   bun parity/cli.ts --no-report              # skip writing the HTML report
 *   bun parity/cli.ts path/to/file.docx --max-pages 20
 *
 * Every renderer is an explicit comparison reference, never “ground truth.”
 * LibreOffice is the default. All references require `mutool`
 * (`brew install mupdf-tools`) for normalized PDF geometry extraction.
 */
import { mkdir, stat } from "node:fs/promises";
import path from "node:path";

import { compareGeoms } from "./compare";
import { CACHE_DIR, DEFAULT_CORPUS_DIRS } from "./config";
import {
  assessFontEnvironment,
  attributeDivergences,
  clusterCorpus,
  collectFontPairs,
  extractDocFeatures,
} from "./features";
import type { ParagraphFeatures } from "./features";
import { createFolioExtractor } from "./folioExtract";
import type { FolioExtraction, FolioExtractor } from "./folioExtract";
import { planFontAliases } from "./fontAliases";
import type { FontFaceRecord } from "./fontFaces";
import { comparePageRasters } from "./rasterCompare";
import {
  getReferenceRenderer,
  isReferenceRendererId,
} from "./referenceRenderer";
import type { ReferenceRenderer } from "./referenceRenderer";
import { comparisonAssetKey, writeHtmlReport } from "./report";
import type { DocAssets } from "./report";
import { versionedReport } from "./reportContract";
import type {
  CorpusReport,
  Divergence,
  DivergenceKind,
  DocGeom,
  FeatureAttributedResult,
  FontEnvironmentAssessment,
  ReferenceRendererId,
  ReviewView,
} from "./types";
import { isGeometryScoreReliable } from "./types";
import { getReferenceFontFaces, getReferenceLocalFonts } from "./wordFonts";

const EXIT_OK = 0;
const EXIT_DIVERGENT = 1;
const EXIT_INFRA_FAILURE = 2;

const TOP_CLUSTER_LIMIT = 10;
const PERFECT_SCORE = 1;
const DEFAULT_REFERENCE_RENDERER: ReferenceRendererId = "libreoffice";
const SHA256_PATTERN = /^[a-f\d]{64}$/;
const SOURCE_SHA256_METADATA_KEY = "sha256";

class ReferenceMetadataError extends TaggedError("ReferenceMetadataError")<{
  message: string;
}> {}

/** Read the content hash used to namespace reference-renderer artifacts. */
const requireSourceSha256 = (geometry: DocGeom) => {
  const sha256 = geometry.meta[SOURCE_SHA256_METADATA_KEY];
  if (sha256 === undefined || !SHA256_PATTERN.test(sha256)) {
    throw new ReferenceMetadataError({
      message: "Reference renderer did not expose a valid source hash",
    });
  }
  return sha256;
};

/** Word lock files ("~$name.docx") and dotfiles are never real documents. */
const DOCX_GLOB = "**/*.docx";
const isRealDocxName = (name: string): boolean =>
  !name.startsWith("~$") && !name.startsWith(".");

type CliFlags = {
  help: boolean;
  json: boolean;
  refreshReference: boolean;
  referenceId: ReferenceRendererId;
  headed: boolean;
  reuseServer: boolean;
  noReport: boolean;
  outputPath?: string;
  maxPages?: number;
  paths: string[];
};

export type RunPipelineOptions = Pick<
  CliFlags,
  "refreshReference" | "referenceId" | "headed" | "reuseServer" | "maxPages"
>;

export const parseArgs = (argv: string[]): CliFlags => {
  const flags: CliFlags = {
    help: false,
    json: false,
    refreshReference: false,
    referenceId: DEFAULT_REFERENCE_RENDERER,
    headed: false,
    reuseServer: false,
    noReport: false,
    paths: [],
  };
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === undefined) continue;
    if (arg === "--help" || arg === "-h") {
      flags.help = true;
    } else if (arg === "--json") {
      flags.json = true;
    } else if (arg === "--refresh-reference" || arg === "--refresh-truth") {
      flags.refreshReference = true;
    } else if (arg === "--reference") {
      const value = argv[i + 1];
      if (value === undefined || value.startsWith("--")) {
        throw new Error("--reference requires libreoffice or word");
      }
      if (!isReferenceRendererId(value)) {
        throw new Error(`Unknown reference renderer: ${value}`);
      }
      flags.referenceId = value;
      i += 1;
    } else if (arg === "--headed") {
      flags.headed = true;
    } else if (arg === "--reuse-server") {
      flags.reuseServer = true;
    } else if (arg === "--no-report") {
      flags.noReport = true;
    } else if (arg === "--output") {
      const value = argv[i + 1];
      if (!value || value.startsWith("--")) {
        throw new Error("--output requires a file path");
      }
      flags.outputPath = value;
      i += 1;
    } else if (arg === "--max-pages") {
      const value = argv[i + 1];
      const maxPages = value === undefined ? Number.NaN : Number(value);
      if (!Number.isInteger(maxPages) || maxPages <= 0) {
        throw new Error("--max-pages requires a positive integer");
      }
      flags.maxPages = maxPages;
      i += 1;
    } else {
      flags.paths.push(arg);
    }
  }
  return flags;
};

const HELP_TEXT = `DOCX rendering interoperability comparison

Usage:
  bun parity/cli.ts [doc-or-dir ...] [options]

Options:
  -h, --help           Print this help and exit.
  --json               Print the machine-readable report to stdout.
  --output <path>      Write the JSON report to a file.
  --max-pages <n>      Compare only the first n pages.
  --reference <id>     Reference renderer: libreoffice (default) or word.
  --refresh-reference  Re-render the reference instead of using cache.
  --headed             Show the Folio browser window.
  --reuse-server       Reuse a healthy current-worktree playground server.
  --no-report          Skip writing the HTML report.

Examples:
  bun parity/cli.ts path/to/file.docx --reference libreoffice --max-pages 20
  bun parity/cli.ts path/to/file.docx --reference word
  bun parity/cli.ts some/dir --json --output /tmp/parity.json
`;

const limitGeomPages = (
  geom: DocGeom,
  maxPages: number | undefined,
): DocGeom => {
  if (maxPages === undefined) {
    return geom;
  }
  return { ...geom, pages: geom.pages.slice(0, maxPages) };
};

const limitPaths = (paths: string[], maxPages: number | undefined): string[] =>
  maxPages === undefined ? paths : paths.slice(0, maxPages);

const isDirectory = async (candidate: string): Promise<boolean> => {
  try {
    return (await stat(candidate)).isDirectory();
  } catch {
    return false;
  }
};

const scanDirForDocx = async (dir: string): Promise<string[]> => {
  const glob = new Bun.Glob(DOCX_GLOB);
  const found: string[] = [];
  for await (const rel of glob.scan({ cwd: dir, dot: false })) {
    if (isRealDocxName(path.basename(rel))) {
      found.push(path.resolve(dir, rel));
    }
  }
  return found;
};

/** Resolves CLI path args (or the default corpus dirs) into an absolute,
 * deduplicated, sorted list of .docx files. A directory is scanned
 * recursively for *.docx; a file is taken as-is. */
const resolveCorpus = async (inputPaths: string[]): Promise<string[]> => {
  const roots = inputPaths.length > 0 ? inputPaths : DEFAULT_CORPUS_DIRS;
  const files = new Set<string>();

  for (const root of roots) {
    const absRoot = path.resolve(root);
    // oxlint-disable-next-line no-await-in-loop -- roots are a small, fixed list; scanning is inherently sequential per root
    if (await isDirectory(absRoot)) {
      // oxlint-disable-next-line no-await-in-loop -- see above
      for (const file of await scanDirForDocx(absRoot)) {
        files.add(file);
      }
    } else {
      files.add(absRoot);
    }
  }

  return Array.from(files).toSorted((a, b) => a.localeCompare(b));
};

/** Per-doc pipeline failure: any throw during reference/folio/compare/features. */
export type DocFailure = { file: string; reviewView: ReviewView; error: Error };

/** Result of running the full per-doc pipeline over the corpus. */
export type PipelineOutcome = {
  results: FeatureAttributedResult[];
  paragraphsByDoc: ParagraphFeatures[][];
  assets: Map<string, DocAssets>;
  failures: DocFailure[];
};

type ReferenceFontExtraction = {
  folio: FolioExtraction;
  fontEnvironment: FontEnvironmentAssessment;
};

/** Extract Folio geometry, then re-extract once with aliased faces when the
 * first run shows Chromium falling back for families the reference renderer
 * painted with a locally available face. */
const extractInReferenceFontEnvironment = async ({
  extractor,
  doc,
  requestedFonts,
  pageLimit,
  referenceGeom,
  loadReferenceFontFaces,
}: {
  extractor: FolioExtractor;
  doc: string;
  requestedFonts: string[];
  pageLimit: Parameters<FolioExtractor["extract"]>[1];
  referenceGeom: DocGeom;
  loadReferenceFontFaces: () => Promise<FontFaceRecord[]>;
}): Promise<ReferenceFontExtraction> => {
  const folio = await extractor.extract(doc, pageLimit);
  const fontEnvironment = assessFontEnvironment(
    requestedFonts,
    referenceGeom,
    folio.geom,
  );
  if (fontEnvironment.status !== "mismatch") return { folio, fontEnvironment };

  const plan = planFontAliases(
    collectFontPairs(referenceGeom, folio.geom),
    await loadReferenceFontFaces(),
  );
  if (plan.fonts.length === 0) return { folio, fontEnvironment };

  const aliased = await extractor.extract(doc, {
    ...pageLimit,
    aliasFonts: plan.fonts,
  });
  return {
    folio: aliased,
    fontEnvironment: {
      ...assessFontEnvironment(requestedFonts, referenceGeom, aliased.geom),
      aliases: plan.aliases,
    },
  };
};

/**
 * Runs reference-render -> folio-extract -> compare -> feature-attribution
 * for every document sequentially. Some external renderers are single-instance
 * applications and the folio extractor shares one browser page, so documents
 * cannot be processed concurrently.
 */
export const runPipeline = async (
  docs: string[],
  flags: RunPipelineOptions,
  referenceRenderer: ReferenceRenderer,
): Promise<PipelineOutcome> => {
  const results: FeatureAttributedResult[] = [];
  const paragraphsByDoc: ParagraphFeatures[][] = [];
  const assets = new Map<string, DocAssets>();
  const failures: DocFailure[] = [];

  let extractor: FolioExtractor | undefined;
  const localFonts = await getReferenceLocalFonts(flags.referenceId);
  let referenceFontFaces: Promise<FontFaceRecord[]> | undefined;
  const loadReferenceFontFaces = (): Promise<FontFaceRecord[]> => {
    referenceFontFaces ??= getReferenceFontFaces(flags.referenceId);
    return referenceFontFaces;
  };

  try {
    for (let i = 0; i < docs.length; i++) {
      const doc = docs[i];
      if (!doc) continue;

      const docLabel = `[${i + 1}/${docs.length}] ${path.basename(doc)}`;

      try {
        for (const reviewView of referenceRenderer.reviewViews) {
          const label = `${docLabel} [${reviewView}]`;
          process.stderr.write(`${label}: ${referenceRenderer.displayName}… `);

          try {
            // oxlint-disable-next-line no-await-in-loop -- paragraph text follows the active review view
            const { features: extractedFeatures, requestedFonts } =
              await extractDocFeatures(Bun.file(doc), {
                reviewView,
              });

            // oxlint-disable-next-line no-await-in-loop -- references are rendered sequentially for deterministic app automation
            const referenceGeom = limitGeomPages(
              await referenceRenderer.getGeometry(doc, {
                refresh: flags.refreshReference,
                reviewView,
              }),
              flags.maxPages,
            );

            if (!extractor) {
              // oxlint-disable-next-line no-await-in-loop -- created lazily after the first successful reference export
              extractor = await createFolioExtractor({
                headless: !flags.headed,
                reuseServer: flags.reuseServer,
                localFonts,
              });
            }

            process.stderr.write("folio… ");
            const pageLimit =
              flags.maxPages === undefined
                ? { reviewView }
                : { maxPages: flags.maxPages, reviewView };
            // oxlint-disable-next-line no-await-in-loop -- the extractor shares one browser page across docs and views
            const { folio, fontEnvironment } =
              await extractInReferenceFontEnvironment({
                extractor,
                doc,
                requestedFonts,
                pageLimit,
                referenceGeom,
                loadReferenceFontFaces,
              });

            const result = compareGeoms(referenceGeom, folio.geom, undefined, {
              excludeFontMismatchedLines:
                fontEnvironment.status === "partial-mismatch",
            });
            const docFeatures = {
              ...extractedFeatures,
              docFeatures: [
                ...extractedFeatures.docFeatures,
                `review-view:${reviewView}`,
              ],
            };
            if (
              fontEnvironment.aliases !== undefined &&
              fontEnvironment.aliases.length > 0
            ) {
              process.stderr.write(
                `(aliased ${fontEnvironment.aliases.map(({ requestedFamily, faceFamily }) => `${requestedFamily} -> ${faceFamily}`).join(", ")}) `,
              );
            }
            if (fontEnvironment.tags.length > 0) {
              docFeatures.docFeatures.push(...fontEnvironment.tags);
            }
            if (fontEnvironment.status === "shared-substitution") {
              process.stderr.write(
                `(shared substituted font: ${fontEnvironment.tags.join(", ")}; ${fontEnvironment.comparedLines} lines) `,
              );
            } else if (fontEnvironment.status === "mismatch") {
              if (
                fontEnvironment.tags.includes("font-renderer-metric-mismatch")
              ) {
                process.stderr.write(
                  `(${referenceRenderer.displayName}/Folio font metric mismatch despite ${fontEnvironment.matchingLines}/${fontEnvironment.comparedLines} matching family names) `,
                );
              } else {
                process.stderr.write(
                  `(${referenceRenderer.displayName}/Folio font mismatch: ${fontEnvironment.matchingLines}/${fontEnvironment.comparedLines} lines match) `,
                );
              }
            } else if (fontEnvironment.status === "partial-mismatch") {
              process.stderr.write(
                `(${referenceRenderer.displayName}/Folio font mismatch on ${fontEnvironment.comparedLines - fontEnvironment.matchingLines}/${fontEnvironment.comparedLines} lines; ${result.fontExcludedLines ?? 0} excluded from the score) `,
              );
            } else if (fontEnvironment.status === "unverified") {
              process.stderr.write(
                `(${referenceRenderer.displayName}/Folio font parity unverified) `,
              );
            }
            // oxlint-disable-next-line no-await-in-loop -- sequential per-doc/view pipeline
            const referencePagePngs = limitPaths(
              await referenceRenderer.getPagePngs(doc, pageLimit),
              flags.maxPages,
            );
            // oxlint-disable-next-line no-await-in-loop -- the content hash owns every cached artifact for this document
            const rasterDiffDir = path.join(
              CACHE_DIR,
              requireSourceSha256(referenceGeom),
              `${referenceRenderer.id}-${reviewView}-folio-diffs`,
            );
            // oxlint-disable-next-line no-await-in-loop -- page rasters are compared sequentially to bound memory
            const raster = await comparePageRasters({
              referencePagePngs,
              folioPagePngs: folio.screenshotPaths,
              outputDir: rasterDiffDir,
              normalizeRevisionColors: reviewView === "all-markup",
            });
            const attributed = {
              ...attributeDivergences(result, docFeatures),
              reviewView,
              fontEnvironment,
              rasterComparison: raster.comparison,
            };

            results.push(attributed);
            paragraphsByDoc.push(docFeatures.paragraphs);
            assets.set(comparisonAssetKey(doc, reviewView), {
              referencePagePngs,
              folioPagePngs: folio.screenshotPaths,
              rasterDiffPagePngs: raster.diffPagePngs,
              referenceGeom,
              folioGeom: folio.geom,
            });

            const scoreLabel = isGeometryScoreReliable(fontEnvironment)
              ? result.score.toFixed(2)
              : `unscored (raw diagnostic ${result.score.toFixed(2)})`;
            const rasterScoreLabel =
              raster.comparison.status === "compared"
                ? `, raster ${(raster.comparison.score * 100).toFixed(1)}%${
                    raster.comparison.revisionColorAdjustedScore === undefined
                      ? ""
                      : ` (${(raster.comparison.revisionColorAdjustedScore * 100).toFixed(1)}% reviewer-color adjusted)`
                  }`
                : "";
            process.stderr.write(`score ${scoreLabel}${rasterScoreLabel}\n`);
          } catch (error) {
            const err =
              error instanceof Error ? error : new Error(String(error));
            process.stderr.write(
              `\n${label}: FAILED — ${err.name}: ${err.message}\n`,
            );
            failures.push({ file: doc, reviewView, error: err });
          }
        }
      } catch (error) {
        const err = error instanceof Error ? error : new Error(String(error));
        for (const reviewView of referenceRenderer.reviewViews) {
          process.stderr.write(
            `\n${docLabel} [${reviewView}]: FAILED — ${err.name}: ${err.message}\n`,
          );
          failures.push({ file: doc, reviewView, error: err });
        }
      }
    }
  } finally {
    if (extractor) {
      await extractor.close();
    }
  }

  return { results, paragraphsByDoc, assets, failures };
};

/** Report/CLI-summary divergence ordering, per the fixed contract. */
const DIVERGENCE_KIND_ORDER: DivergenceKind[] = [
  "page-count",
  "pagination",
  "missing-line",
  "extra-line",
  "line-break",
  "text-mismatch",
  "y-drift",
  "x-drift",
  "width-drift",
];

const compactDivergenceCounts = (divergences: Divergence[]): string => {
  const counts = new Map<DivergenceKind, number>();
  for (const divergence of divergences) {
    counts.set(divergence.kind, (counts.get(divergence.kind) ?? 0) + 1);
  }
  return DIVERGENCE_KIND_ORDER.filter((kind) => (counts.get(kind) ?? 0) > 0)
    .map((kind) => `${counts.get(kind)} ${kind}`)
    .join(", ");
};

const printHumanSummary = (
  report: CorpusReport,
  failures: DocFailure[],
): void => {
  const docCount = new Set([
    ...report.results.map((result) => result.file),
    ...failures.map((failure) => failure.file),
  ]).size;
  const comparisonCount = report.results.length + failures.length;
  const version = report.reference.version ?? "unknown version";
  console.log(
    `\nDOCX interoperability report — ${docCount} document${docCount === 1 ? "" : "s"}, ${comparisonCount} view comparison${comparisonCount === 1 ? "" : "s"}, Folio vs ${report.reference.displayName} ${version}\n`,
  );

  for (const result of report.results) {
    const pct = isGeometryScoreReliable(result.fontEnvironment)
      ? `${(result.score * 100).toFixed(1)}%`
      : "unscored";
    const pages = `pages ${result.referencePages}/${result.folioPages}`;
    const counts =
      compactDivergenceCounts(result.divergences) || "no divergences";
    console.log(
      `  ${path.basename(result.file).padEnd(32)} ${result.reviewView.padEnd(10)} ${pct.padStart(6)}  ${pages}  ${counts}`,
    );
  }

  console.log(`\nTop ${TOP_CLUSTER_LIMIT} clusters:`);
  const topClusters = report.clusters.slice(0, TOP_CLUSTER_LIMIT);
  if (topClusters.length === 0) {
    console.log("  (none)");
  } else {
    for (const cluster of topClusters) {
      console.log(
        `  ${cluster.kind.padEnd(14)} ${cluster.feature.padEnd(24)} count=${cluster.count} lift=${cluster.lift.toFixed(2)}`,
      );
    }
  }

  if (failures.length > 0) {
    console.log("\nFailed docs:");
    for (const failure of failures) {
      console.log(
        `  ${path.basename(failure.file)} [${failure.reviewView}]: ${failure.error.name}: ${failure.error.message}`,
      );
    }
  }
};

/** Return whether a report is clean, including every available raster check. */
export const isFullyClean = (
  report: CorpusReport,
  failures: DocFailure[],
): boolean =>
  failures.length === 0 &&
  report.results.every(
    (result) =>
      result.score === PERFECT_SCORE &&
      result.divergences.length === 0 &&
      (result.rasterComparison === undefined ||
        (result.rasterComparison.status === "compared" &&
          result.rasterComparison.score === PERFECT_SCORE)),
  );

const writeJsonReport = async (
  report: CorpusReport,
  outputPath: string,
): Promise<string> => {
  const resolved = path.resolve(outputPath);
  await mkdir(path.dirname(resolved), { recursive: true });
  const json = JSON.stringify(versionedReport(report), null, 2);
  await Bun.write(resolved, `${json}\n`);
  return resolved;
};

const main = async (argv: string[]): Promise<number> => {
  const flags = parseArgs(argv);

  if (flags.help) {
    console.log(HELP_TEXT);
    return EXIT_OK;
  }

  const referenceRenderer = getReferenceRenderer(flags.referenceId);
  if (!(await referenceRenderer.isAvailable())) {
    console.error(
      `${referenceRenderer.displayName} comparison requires the renderer and \`mutool\`.\n` +
        `  - ${referenceRenderer.installHint}\n` +
        "  - Install mutool: brew install mupdf-tools\n" +
        "This is a local, on-demand interoperability comparison; no renderer is treated as specification ground truth.",
    );
    return EXIT_INFRA_FAILURE;
  }

  const docs = await resolveCorpus(flags.paths);
  if (docs.length === 0) {
    console.error(
      "No .docx files found in the given paths (or the default corpus dirs).",
    );
    return EXIT_OK;
  }

  const { results, paragraphsByDoc, assets, failures } = await runPipeline(
    docs,
    flags,
    referenceRenderer,
  );
  const clusters = clusterCorpus(results, paragraphsByDoc);
  const referenceVersion = (await referenceRenderer.getVersion()) ?? undefined;

  const report: CorpusReport = {
    generatedAt: new Date().toISOString(),
    reference: {
      id: referenceRenderer.id,
      displayName: referenceRenderer.displayName,
      ...(referenceVersion !== undefined ? { version: referenceVersion } : {}),
    },
    results,
    clusters,
    failures: failures.map(({ file, reviewView, error }) => ({
      file,
      reviewView,
      errorName: error.name,
      errorMessage: error.message,
    })),
  };

  if (flags.outputPath) {
    const outputPath = await writeJsonReport(report, flags.outputPath);
    console.error(`JSON: ${outputPath}`);
  }

  if (flags.json && !flags.outputPath) {
    console.log(JSON.stringify(versionedReport(report), null, 2));
  } else if (!flags.json) {
    printHumanSummary(report, failures);
  }

  if (!flags.noReport) {
    const indexPath = await writeHtmlReport(report, assets);
    if (flags.json) {
      console.error(`Report: ${indexPath}`);
    } else {
      console.log(`\nReport: ${indexPath}`);
    }
  }

  return isFullyClean(report, failures) ? EXIT_OK : EXIT_DIVERGENT;
};

if (import.meta.main) {
  try {
    process.exitCode = await main(process.argv.slice(2));
  } catch (error) {
    const err = error instanceof Error ? error : new Error(String(error));
    console.error(
      `DOCX interoperability comparison failed: ${err.name}: ${err.message}`,
    );
    process.exitCode = EXIT_INFRA_FAILURE;
  }
}
