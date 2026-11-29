/**
 * A triage differential for resolving tracked changes: folio's accept-all
 * and reject-all next to a reference resolver's (any external command that
 * speaks the manifest protocol below), both read with the raw-XML structure
 * reader and set against the reader's own view of the input.
 *
 * The reference is a second implementation, not the truth: a disagreement is
 * flagged with which side stands apart, so a campaign can look at the cases
 * where folio alone differs first. A curated outcome (a resolved package
 * someone checked, stored by the input's digest) is the truth where one
 * exists, and folio disagreeing with it is a finding.
 */

import { spawn } from "node:child_process";
import { createHash } from "node:crypto";
import { existsSync } from "node:fs";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";

import {
  hasTrackedMarkup,
  readStories,
  signatureOfPackage,
} from "../../test/consumer-scenarios/support/structure-package.ts";
import {
  describeMismatches,
  diffStructure,
  structureOf,
  type StructureSignature,
  type StructureView,
} from "../../test/consumer-scenarios/support/structure-signature.ts";
import { cliResolve } from "./structure-oracle-cli";

// ------------------------------------------------------------ verdicts ----

export type DifferentialVerdict =
  /** folio, the reference and the reader's view of the input agree. */
  | "agree"
  /** The reference agrees with the reader and folio does not: look at folio. */
  | "folio-differs"
  /** folio agrees with the reader and the reference does not. */
  | "reference-differs"
  /** folio and the reference agree and the reader does not: look at its rule. */
  | "reader-differs"
  /** No two agree. */
  | "all-differ"
  /** A side refused or failed, so there is nothing to compare. */
  | "unverifiable";

/**
 * The verdict of three readings by which pairs match; a null pair was not
 * compared (a side refused, failed or did not run). Without a reference the
 * verdict is the reader's alone: `agree` or `folio-differs`.
 */
export const classify = ({
  folioReader,
  referenceReader,
  folioReference,
}: {
  folioReader: boolean | null;
  referenceReader: boolean | null;
  folioReference: boolean | null;
}): DifferentialVerdict => {
  if (folioReader === null) return "unverifiable";
  if (referenceReader === null || folioReference === null)
    return folioReader ? "agree" : "folio-differs";
  if (folioReader && referenceReader) return "agree";
  if (folioReader) return "reference-differs";
  if (referenceReader) return "folio-differs";
  return folioReference ? "reader-differs" : "all-differ";
};

// ----------------------------------------------------- curated outcomes ----

/**
 * Curated outcomes: `<dir>/<input sha256>.<view>.docx` is the input resolved
 * the `view` way by a reference someone trusts; `<dir>/<input sha256>.json`
 * may name it (`{ "source": "..." }`).
 */
export type CuratedOutcome = { source: string; bytes: Uint8Array };

export const sha256Of = (bytes: Uint8Array): string =>
  createHash("sha256").update(bytes).digest("hex");

export const readCuratedOutcome = async (
  dir: string,
  sha256: string,
  view: StructureView,
): Promise<CuratedOutcome | null> => {
  const file = path.join(dir, `${sha256}.${view}.docx`);
  if (!existsSync(file)) return null;
  let source = "curated";
  const meta = path.join(dir, `${sha256}.json`);
  if (existsSync(meta)) {
    const parsed: unknown = JSON.parse(await readFile(meta, "utf8"));
    if (
      typeof parsed === "object" &&
      parsed !== null &&
      "source" in parsed &&
      typeof parsed.source === "string"
    )
      source = parsed.source;
  }
  return { source, bytes: new Uint8Array(await readFile(file)) };
};

// ------------------------------------------------- reference resolver ----

/**
 * A reference resolver is any command that resolves packages in batch:
 * it is run as `<command...> <manifest.json>`, where the manifest is
 * `{ mode: "accept" | "reject", files: [{ source, target }], status }`, and
 * it writes each resolved package to its `target` and one JSON line per
 * package to `status`: `{ index, ok, remaining?, error? }` (`remaining`:
 * tracked changes it left).
 */
export type ReferenceManifest = {
  mode: StructureView;
  files: { source: string; target: string }[];
  status: string;
};

export type ReferenceResult =
  | { ok: true; bytes: Uint8Array; remaining: boolean }
  | { ok: false; error: string };

export type ReferenceResolver = (
  inputs: readonly Uint8Array[],
  view: StructureView,
) => Promise<ReferenceResult[]>;

/** A command line from a JSON array of words, or words split on spaces. */
export const parseCommand = (value: string): string[] => {
  const trimmed = value.trim();
  if (trimmed.startsWith("[")) {
    const parsed: unknown = JSON.parse(trimmed);
    if (
      !Array.isArray(parsed) ||
      parsed.length === 0 ||
      !parsed.every((word) => typeof word === "string")
    )
      throw new Error("a reference command wants a JSON array of strings");
    return parsed;
  }
  const words = trimmed.split(/\s+/).filter(Boolean);
  if (words.length === 0) throw new Error("an empty reference command");
  return words;
};

const BASE_TIMEOUT_MS = 120_000;
const PER_FILE_TIMEOUT_MS = 20_000;

const runCommand = (
  [command = "", ...args]: readonly string[],
  timeoutMs: number,
): Promise<{ code: number | null; timedOut: boolean }> =>
  new Promise((resolve, reject) => {
    // A resolver may hand off to a child that keeps inherited pipes open,
    // so its output goes nowhere rather than into a pipe nobody closes.
    const child = spawn(command, args, { stdio: "ignore" });
    let timedOut = false;
    const timer = setTimeout(() => {
      timedOut = true;
      child.kill();
    }, timeoutMs);
    child.on("error", (error) => {
      clearTimeout(timer);
      reject(error);
    });
    child.on("exit", (code) => {
      clearTimeout(timer);
      resolve({ code, timedOut });
    });
  });

const statusLines = async (
  file: string,
): Promise<Map<number, Record<string, unknown>>> => {
  const byIndex = new Map<number, Record<string, unknown>>();
  if (!existsSync(file)) return byIndex;
  for (const line of (await readFile(file, "utf8")).split("\n")) {
    if (line.trim() === "") continue;
    try {
      const parsed: unknown = JSON.parse(line);
      if (
        typeof parsed === "object" &&
        parsed !== null &&
        "index" in parsed &&
        typeof parsed.index === "number"
      )
        byIndex.set(parsed.index, parsed as Record<string, unknown>);
    } catch {
      // A torn last line: that package reads as missing.
    }
  }
  return byIndex;
};

/** Resolve every package the `view` way with one run of `command`. */
export const commandResolver =
  (command: readonly string[]): ReferenceResolver =>
  async (inputs, view) => {
    if (inputs.length === 0) return [];
    const work = await mkdtemp(path.join(tmpdir(), "folio-review-reference-"));
    try {
      const files = await Promise.all(
        inputs.map(async (bytes, index) => {
          const source = path.join(work, `in-${index}.docx`);
          await writeFile(source, bytes);
          return { source, target: path.join(work, `out-${index}.docx`) };
        }),
      );
      const manifest: ReferenceManifest = {
        mode: view,
        files,
        status: path.join(work, "status.jsonl"),
      };
      const manifestFile = path.join(work, "manifest.json");
      await writeFile(manifestFile, JSON.stringify(manifest, null, 2));
      const run = await runCommand(
        [...command, manifestFile],
        BASE_TIMEOUT_MS + PER_FILE_TIMEOUT_MS * inputs.length,
      );
      const byIndex = await statusLines(manifest.status);
      const missing = run.timedOut
        ? "the reference timed out before this package"
        : `the reference exited (${String(run.code)}) before this package`;
      return await Promise.all(
        files.map(async ({ target }, index): Promise<ReferenceResult> => {
          const line = byIndex.get(index);
          if (line === undefined) return { ok: false, error: missing };
          if (line["ok"] !== true || !existsSync(target))
            return {
              ok: false,
              error: String(line["error"] ?? "no output written"),
            };
          return {
            ok: true,
            bytes: new Uint8Array(await readFile(target)),
            remaining: line["remaining"] === true,
          };
        }),
      );
    } finally {
      await rm(work, { recursive: true, force: true });
    }
  };

// --------------------------------------------------------- differential ----

export type DifferentialInput = {
  /** A label for the report (a file name, a seed). */
  label: string;
  bytes: Uint8Array;
};

export type DifferentialRow = {
  label: string;
  sha256: string;
  view: StructureView;
  verdict: DifferentialVerdict;
  folio: "written" | "refused" | "unreadable";
  reference: "written" | "failed" | "unreadable" | "skipped";
  /** The side's output still carries tracked changes. */
  pending: { folio: boolean | null; reference: boolean | null };
  /** The differences of each compared pair, empty when they agree. */
  differences: {
    folioReader?: string;
    referenceReader?: string;
    folioReference?: string;
  };
  /** Present when a curated outcome exists for the input and view. */
  curated?: { source: string; folio: "match" | "mismatch"; detail: string };
  /** Why a side refused, failed or could not be read. */
  notes: string[];
  /** The outputs, when asked for (to keep disagreeing cases). */
  outputs?: { folio?: Uint8Array; reference?: Uint8Array };
};

export type FolioResolver = (
  input: Uint8Array,
  view: StructureView,
) => Promise<{ ok: true; bytes: Uint8Array } | { ok: false; error: string }>;

export const folioCliResolver: FolioResolver = async (input, view) => {
  const output = await cliResolve(input, view);
  return output.kind === "written"
    ? { ok: true, bytes: output.bytes }
    : { ok: false, error: output.run.stdout.slice(0, 400) };
};

export type DifferentialOptions = {
  views?: readonly StructureView[];
  folio?: FolioResolver;
  /** Null: compare folio with the reader (and curated outcomes) alone. */
  reference: ReferenceResolver | null;
  curatedDir?: string | null;
  keepOutputs?: boolean;
};

const errorText = (error: unknown): string =>
  error instanceof Error ? error.message : String(error);

type Reading =
  | { ok: true; signature: StructureSignature; pending: boolean }
  | { ok: false; error: string };

const readResolved = async (
  bytes: Uint8Array,
  view: StructureView,
): Promise<Reading> => {
  try {
    const stories = await readStories(bytes);
    return {
      ok: true,
      signature: structureOf(stories, view),
      pending: hasTrackedMarkup(stories.document),
    };
  } catch (error) {
    return { ok: false, error: errorText(error) };
  }
};

const compare = (
  left: Reading | null,
  right: Reading | null,
): string | null => {
  if (left === null || right === null || !left.ok || !right.ok) return null;
  return describeMismatches(diffStructure(left.signature, right.signature));
};

/**
 * Resolve every input each view's way with folio and the reference and
 * classify each (input, view). Nothing throws for a disagreement.
 */
export const runDifferential = async (
  inputs: readonly DifferentialInput[],
  options: DifferentialOptions,
): Promise<DifferentialRow[]> => {
  const folio = options.folio ?? folioCliResolver;
  const rows: DifferentialRow[] = [];
  for (const view of options.views ?? (["accept", "reject"] as const)) {
    // oxlint-disable-next-line no-await-in-loop -- one reference run per view
    const fromReference = await (options.reference?.(
      inputs.map(({ bytes }) => bytes),
      view,
    ) ?? Promise.resolve(null));
    for (const [index, input] of inputs.entries()) {
      const notes: string[] = [];
      const sha256 = sha256Of(input.bytes);
      let reader: Reading;
      try {
        // oxlint-disable-next-line no-await-in-loop -- inputs in turn
        reader = {
          ok: true,
          signature: await signatureOfPackage(input.bytes, view),
          pending: false,
        };
      } catch (error) {
        reader = { ok: false, error: errorText(error) };
        notes.push(`reader: ${reader.error}`);
      }
      // oxlint-disable-next-line no-await-in-loop -- one folio run at a time
      const folioOut = await folio(input.bytes, view);
      let folioReading: Reading | null = null;
      let folioState: DifferentialRow["folio"] = "refused";
      if (folioOut.ok) {
        // oxlint-disable-next-line no-await-in-loop -- inputs in turn
        folioReading = await readResolved(folioOut.bytes, view);
        folioState = folioReading.ok ? "written" : "unreadable";
        if (!folioReading.ok) notes.push(`folio output: ${folioReading.error}`);
      } else notes.push(`folio refused: ${folioOut.error}`);
      const referenceOut = fromReference?.[index] ?? null;
      let referenceReading: Reading | null = null;
      let referenceState: DifferentialRow["reference"] = "skipped";
      if (referenceOut !== null) {
        if (referenceOut.ok) {
          // oxlint-disable-next-line no-await-in-loop -- inputs in turn
          referenceReading = await readResolved(referenceOut.bytes, view);
          referenceState = referenceReading.ok ? "written" : "unreadable";
          if (!referenceReading.ok)
            notes.push(`reference output: ${referenceReading.error}`);
        } else {
          referenceState = "failed";
          notes.push(`reference: ${referenceOut.error}`);
        }
      }
      const readerReading = reader.ok ? reader : null;
      const folioReader = compare(readerReading, folioReading);
      const referenceReader = compare(readerReading, referenceReading);
      const folioReference = compare(folioReading, referenceReading);
      const row: DifferentialRow = {
        label: input.label,
        sha256,
        view,
        verdict: classify({
          folioReader: folioReader === null ? null : folioReader === "",
          referenceReader:
            referenceReader === null ? null : referenceReader === "",
          folioReference:
            folioReference === null ? null : folioReference === "",
        }),
        folio: folioState,
        reference: referenceState,
        pending: {
          folio: folioReading?.ok === true ? folioReading.pending : null,
          reference:
            referenceOut !== null && referenceOut.ok
              ? referenceOut.remaining ||
                (referenceReading?.ok === true && referenceReading.pending)
              : null,
        },
        differences: {
          ...(folioReader ? { folioReader } : {}),
          ...(referenceReader ? { referenceReader } : {}),
          ...(folioReference ? { folioReference } : {}),
        },
        notes,
      };
      const curatedDir = options.curatedDir ?? null;
      if (curatedDir !== null && folioReading?.ok === true) {
        // oxlint-disable-next-line no-await-in-loop -- inputs in turn
        const curated = await readCuratedOutcome(curatedDir, sha256, view);
        if (curated !== null) {
          // oxlint-disable-next-line no-await-in-loop -- inputs in turn
          const truth = await readResolved(curated.bytes, view);
          const detail = truth.ok
            ? (compare(truth, folioReading) ?? "")
            : `curated outcome unreadable: ${truth.error}`;
          row.curated = {
            source: curated.source,
            folio: detail === "" ? "match" : "mismatch",
            detail,
          };
        }
      }
      if (options.keepOutputs === true)
        row.outputs = {
          ...(folioOut.ok ? { folio: folioOut.bytes } : {}),
          ...(referenceOut?.ok === true
            ? { reference: referenceOut.bytes }
            : {}),
        };
      rows.push(row);
    }
  }
  return rows;
};

/** How many rows each verdict has, and how many curated outcomes folio missed. */
export const summarizeDifferential = (
  rows: readonly DifferentialRow[],
): {
  rows: number;
  verdicts: Partial<Record<DifferentialVerdict, number>>;
  curated: { checked: number; mismatches: number };
} => {
  const verdicts: Partial<Record<DifferentialVerdict, number>> = {};
  let checked = 0;
  let mismatches = 0;
  for (const row of rows) {
    verdicts[row.verdict] = (verdicts[row.verdict] ?? 0) + 1;
    if (row.curated !== undefined) {
      checked += 1;
      if (row.curated.folio === "mismatch") mismatches += 1;
    }
  }
  return { rows: rows.length, verdicts, curated: { checked, mismatches } };
};
