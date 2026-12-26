/**
 * Run only the PDF export audit over one shard of the tier-1 corpus.
 *
 * Usage:
 *   bun scripts/corpus-pdf-export.ts --shard k/n --out FILE [--only ID[,ID...]]
 *
 * The full census runs `pdf-export` with every other invariant; the nightly
 * job wants only this one, so it skips the parse the other invariants share
 * and exports each package directly. The artifact lists every silent drop by
 * document, page, kind and item, which the census cannot: its signatures erase
 * per-file values so that files group. The run fails when any document drops
 * something silently, has a layout the audit cannot enumerate, fails to
 * export, or cannot be read, and when it audits no document at all. A drop
 * `corpus/expected-pdf-drops.json` gives a reason for is listed, not failed;
 * once it is gone the run fails until its entry is removed. A package
 * `corpus/expected-refusals.json` says folio declines is listed, not failed:
 * the corpus gate ratchets those.
 */

import { panic, Result, TaggedError } from "better-result";
import { createHash } from "node:crypto";
import { mkdir } from "node:fs/promises";
import path from "node:path";

import { buildFileList, loadExpectedRefusals } from "./corpus-gate";
import { classifyCorpusFile } from "./lib/corpus-classify";
import {
  loadExpectedPdfDrops,
  partitionPdfDrops,
} from "./lib/corpus-expected-pdf-drops";
import {
  type AuditGap,
  auditPdfExport,
  describeAuditGap,
  type PdfAuditLayer,
  type PdfExportAudit,
  type PdfItemKind,
} from "./lib/corpus-invariants/pdf-export";
import { CORPUS_TIERS } from "./lib/corpus-manifest";
import { isExpectedRefusal } from "./lib/corpus-refusals";
import {
  corpusFileId,
  parseOnlySelection,
  selectOnly,
} from "./lib/corpus-selection";
import { describeError } from "./lib/corpus-signature";

const PROGRESS_INTERVAL = 100;
const REPORTED_DROPS = 50;

class PdfExportCensusError extends TaggedError("PdfExportCensusError")<{
  message: string;
}> {}

type Shard = { index: number; total: number };

type RunOptions = {
  shard: Shard;
  outPath: string;
  only: readonly string[] | undefined;
};

const USAGE =
  "Usage: bun scripts/corpus-pdf-export.ts --shard k/n --out FILE [--only ID[,ID...]]";

const parseShard = (value: string): Shard => {
  const match = /^(\d+)\/(\d+)$/u.exec(value);
  const index = Number(match?.[1]);
  const total = Number(match?.[2]);
  if (
    !Number.isInteger(index) ||
    !Number.isInteger(total) ||
    total < 1 ||
    index < 1 ||
    index > total
  ) {
    throw new PdfExportCensusError({
      message: `--shard expects k/n with 1 <= k <= n, got ${value}`,
    });
  }
  return { index, total };
};

const parseOptions = (args: readonly string[]): RunOptions => {
  let shard: string | undefined;
  let outPath: string | undefined;
  const only: string[] = [];
  for (let index = 0; index < args.length; index += 2) {
    const flag = args.at(index);
    const value = args.at(index + 1);
    if (value === undefined || value.length === 0 || value.startsWith("--")) {
      throw new PdfExportCensusError({
        message: `${flag ?? "<missing>"} needs a value. ${USAGE}`,
      });
    }
    switch (flag) {
      case "--shard":
        if (shard !== undefined) {
          throw new PdfExportCensusError({
            message: "--shard may appear once",
          });
        }
        shard = value;
        break;
      case "--out":
        if (outPath !== undefined) {
          throw new PdfExportCensusError({ message: "--out may appear once" });
        }
        outPath = value;
        break;
      case "--only":
        only.push(value);
        break;
      default:
        throw new PdfExportCensusError({
          message: `Unexpected argument: ${flag ?? "<missing>"}. ${USAGE}`,
        });
    }
  }
  if (outPath === undefined) {
    throw new PdfExportCensusError({ message: USAGE });
  }
  return {
    shard: parseShard(shard ?? "1/1"),
    outPath,
    only: parseOnlySelection(only),
  };
};

type DocumentRef = { document: string; sha256: string };

/** One silent drop, as the artifact lists it. Pages are 1-based. */
type DropRow = DocumentRef & {
  page: number;
  kind: PdfItemKind;
  layer: PdfAuditLayer;
  item: string;
};

type CorpusEntryOutcome =
  | { readonly kind: "unreadable"; readonly reason: string }
  | { readonly kind: "not-a-docx"; readonly reason: string }
  | { readonly kind: "export-threw"; readonly reason: string }
  | { readonly kind: "audited"; readonly audit: PdfExportAudit };

/**
 * One corpus file, read, checked against its lock and audited. A file that
 * cannot be read is unreadable, not an export failure: the export never ran.
 */
export const auditCorpusEntry = async ({
  absolutePath,
  sha256,
}: {
  readonly absolutePath: string;
  readonly sha256: string;
}): Promise<CorpusEntryOutcome> => {
  const read = await Result.tryPromise({
    try: () => Bun.file(absolutePath).arrayBuffer(),
    catch: (cause: unknown) => cause,
  });
  if (read.isErr()) {
    return {
      kind: "unreadable",
      reason: `read failed: ${describeError(read.error)}`,
    };
  }
  const buffer = read.value;
  const bytes = new Uint8Array(buffer);
  const actual = createHash("sha256").update(bytes).digest("hex");
  if (actual !== sha256) {
    return {
      kind: "unreadable",
      reason: `SHA-256 mismatch: locked ${sha256}, read ${actual}`,
    };
  }
  const audited = await Result.tryPromise({
    try: async () => {
      const classification = await classifyCorpusFile(bytes);
      if (classification.kind === "not-a-docx") {
        return {
          kind: "not-a-docx",
          reason: classification.reason,
        } as const;
      }
      return {
        kind: "audited",
        audit: await auditPdfExport(buffer),
      } as const;
    },
    catch: (cause: unknown) => cause,
  });
  return audited.isErr()
    ? {
        kind: "export-threw",
        reason: `export threw: ${describeError(audited.error)}`,
      }
    : audited.value;
};

const run = async ({ shard, outPath, only }: RunOptions): Promise<void> => {
  const started = Bun.nanoseconds();
  const tiers = [CORPUS_TIERS.permissive];
  const { entries, lockDigest } = await buildFileList(tiers);
  const assigned =
    only === undefined
      ? entries.filter(
          (_, position) => position % shard.total === shard.index - 1,
        )
      : selectOnly({ entries, patterns: only, idOf: corpusFileId });
  if (assigned.length === 0) {
    throw new PdfExportCensusError({
      message:
        "The selected corpus files are missing. Run `bun run corpus:fetch` first.",
    });
  }

  const expectedRefusals = await loadExpectedRefusals();
  const drops: DropRow[] = [];
  const gaps: (DocumentRef & { kind: AuditGap["kind"]; reason: string })[] = [];
  const exportFailures: (DocumentRef & { reason: string })[] = [];
  const refusals: (DocumentRef & { reason: string })[] = [];
  const unreadable: (DocumentRef & { reason: string })[] = [];
  const notADocx: (DocumentRef & { reason: string })[] = [];
  /** The files exported, or declined as expected. */
  const checked = new Set<string>();
  let duplicates = 0;
  let audited = 0;
  let pages = 0;

  for (const entry of assigned) {
    // A duplicate's bytes are audited under the path that owns them, which
    // a whole-corpus shard always includes; a selection audits what it names.
    if (only === undefined && entry.duplicateOf !== null) {
      duplicates += 1;
      continue;
    }
    const ref = { document: corpusFileId(entry), sha256: entry.sha256 };
    // oxlint-disable-next-line no-await-in-loop -- one export at a time: the
    // measure provider is process-wide, and the audit installs its own.
    const value = await auditCorpusEntry(entry);
    switch (value.kind) {
      case "unreadable":
        unreadable.push({ ...ref, reason: value.reason });
        continue;
      case "not-a-docx":
        notADocx.push({ ...ref, reason: value.reason });
        continue;
      case "export-threw":
        exportFailures.push({ ...ref, reason: value.reason });
        continue;
      case "audited":
        break;
      default: {
        const unreachable: never = value;
        panic(`unhandled outcome ${JSON.stringify(unreachable)}`);
      }
    }
    audited += 1;
    if (audited % PROGRESS_INTERVAL === 0) {
      process.stderr.write(`  ${String(audited)} documents audited\n`);
    }
    const { audit } = value;
    if (audit.status === "export-failed") {
      const { cause } = audit;
      const reason =
        cause === undefined
          ? audit.reason
          : `${audit.reason} ${describeError(cause)}`;
      if (isExpectedRefusal(expectedRefusals, cause)) {
        refusals.push({ ...ref, reason });
        checked.add(entry.sha256);
      } else exportFailures.push({ ...ref, reason });
      continue;
    }
    checked.add(entry.sha256);
    pages += audit.pageCount;
    for (const { pageIndex, kind, layer, item } of audit.drops) {
      drops.push({ ...ref, page: pageIndex + 1, kind, layer, item });
    }
    for (const gap of audit.gaps) {
      gaps.push({ ...ref, kind: gap.kind, reason: describeAuditGap(gap) });
    }
  }

  const { unexpected, expected, gone } = partitionPdfDrops({
    drops,
    expected: await loadExpectedPdfDrops(),
    checked,
  });
  const failing = new Set([
    ...unexpected.map(({ document }) => document),
    ...gone.map(({ document }) => document),
    ...gaps.map(({ document }) => document),
    ...exportFailures.map(({ document }) => document),
    ...unreadable.map(({ document }) => document),
  ]);
  const artifact = {
    schemaVersion: 1,
    scope: "pdf-export",
    lockDigest,
    shard: only === undefined ? shard : null,
    only: only ?? null,
    assignedFiles: assigned.length,
    auditedFiles: audited,
    auditedPages: pages,
    duplicates,
    failingFiles: failing.size,
    drops: unexpected,
    expectedDrops: expected,
    goneDrops: gone,
    gaps,
    exportFailures,
    refusals,
    unreadable,
    notADocx,
  };
  await mkdir(path.dirname(path.resolve(outPath)), { recursive: true });
  await Bun.write(outPath, `${JSON.stringify(artifact, null, 2)}\n`);

  const seconds = ((Bun.nanoseconds() - started) / 1e9).toFixed(1);
  const scope =
    only === undefined
      ? `shard ${String(shard.index)}/${String(shard.total)}`
      : `--only, ${String(assigned.length)} file(s)`;
  const lines = [
    `PDF export audit, ${scope}, in ${seconds}s -> ${outPath}`,
    `  ${String(audited)} documents, ${String(pages)} pages audited; ${String(duplicates)} duplicates, ${String(notADocx.length)} not a DOCX`,
    `  ${String(unexpected.length)} silent drops in ${String(new Set(unexpected.map(({ document }) => document)).size)} documents; ${String(expected.length)} expected drops; ${String(gaps.length)} unenumerable layouts; ${String(exportFailures.length)} export failures; ${String(refusals.length)} expected refusals; ${String(unreadable.length)} unreadable`,
    ...unexpected
      .slice(0, REPORTED_DROPS)
      .map(
        ({ document, page, kind, layer, item }) =>
          `  DROP ${document} page ${String(page)} ${kind} (${layer}): ${item}`,
      ),
    ...(unexpected.length > REPORTED_DROPS
      ? [
          `  … ${String(unexpected.length - REPORTED_DROPS)} more in the artifact`,
        ]
      : []),
    ...gone.map(
      ({ document, page, item }) =>
        `  GONE ${document} page ${String(page)}: ${item}; remove it from corpus/expected-pdf-drops.json`,
    ),
    ...[...gaps, ...exportFailures, ...unreadable].map(
      ({ document, reason }) => `  FAILED ${document}: ${reason}`,
    ),
    ...(audited === 0
      ? ["  FAILED: no document in the selection was audited"]
      : []),
  ];
  process.stdout.write(`${lines.join("\n")}\n`);
  if (failing.size > 0 || audited === 0) {
    process.exitCode = 1;
  }
};

if (import.meta.main) {
  const outcome = await Result.tryPromise({
    try: () => run(parseOptions(process.argv.slice(2))),
    catch: (cause: unknown) => cause,
  });
  if (outcome.isErr()) {
    process.stderr.write(`${describeError(outcome.error)}\n`);
    process.exitCode = 1;
  }
}
