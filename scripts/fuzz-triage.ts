#!/usr/bin/env bun
/**
 * Local fuzz triage: one JSON line per finding, whatever ran it.
 *
 *   bun scripts/fuzz-triage.ts collect --records <dir> [--log <file>] [--corpus <hash> | --corpus-dir <dir>] [--commit <sha>] --out findings.jsonl
 *   bun scripts/fuzz-triage.ts replay findings.jsonl [--times 3]
 *   bun scripts/fuzz-triage.ts bucket findings.jsonl --html triage.html [--json buckets.json] [--confirm 2]
 *
 * `collect` turns the failure records fuzz runs write (FOLIO_PROPERTY_FAILURES_DIR,
 * consumer flow findings) and FOLIO_FAILURE log lines into triage records: the
 * commit, the toolchain, the corpus hash, the seed, the minimized repro by
 * value with its digest, the root-cause signature and a replay count.
 * `replay` reruns each record's repro and counts the runs that fail with the
 * same root cause. `bucket` groups records by root-cause signature and writes
 * a static HTML page (and JSON) for review; a bucket is confirmed once one of
 * its records reproduced `--confirm` times. Nothing here talks to GitHub:
 * scripts/fuzz-file-buckets.ts files confirmed buckets.
 */
import { createHash } from "node:crypto";
import {
  appendFileSync,
  existsSync,
  readdirSync,
  readFileSync,
  statSync,
  writeFileSync,
} from "node:fs";
import path from "node:path";

import type {
  FailureMarker,
  FailureRecord,
} from "../test/consumer-scenarios/support/failure-fingerprints";
import {
  type RootCauseSignature,
  stableJson,
} from "../test/consumer-scenarios/support/root-cause";
import { extractFailureMarkers } from "./failure-fingerprints";
import { parseFailureRecord } from "./fuzz-failure-issues";
import { causeOfRecord } from "./fuzz-issue-classes";

export const TRIAGE_RECORD_VERSION = 1;

export type Toolchain = {
  bun: string;
  node: string;
  platform: string;
  arch: string;
};

const failureFields = (record: FailureRecord) => ({
  test: record.marker.test,
  seed: record.marker.seed,
  path: record.marker.path,
  assertion: record.marker.assertion,
  error: record.error,
});

export type TriageRecord = ReturnType<typeof failureFields> & {
  version: typeof TRIAGE_RECORD_VERSION;
  commit: string;
  toolchain: Toolchain;
  /** A digest of the inputs the run drew documents from; "" when it drew none. */
  corpus: string;
  /** The minimized repro, by value: the replay command and the case it reaches. */
  repro: {
    command: string;
    counterexample: unknown;
    digest: string;
  };
  cause: RootCauseSignature;
  /** The exact case; the same case seen twice is one record's replays, not two records. */
  exact: string;
  replays: { attempts: number; reproduced: number };
  /** The marker and record as the run wrote them, so a bucket can be filed. */
  record: FailureRecord;
  observedAt: string;
};

const sha256 = (text: string): string =>
  createHash("sha256").update(text).digest("hex");

export const toolchainOf = (): Toolchain => ({
  bun: Bun.version,
  node: process.versions.node ?? "",
  platform: process.platform,
  arch: process.arch,
});

/** A digest of every file under `dir`: names and contents, in a stable order. */
export const corpusDigest = (dir: string): string => {
  const files = readdirSync(dir, { recursive: true })
    .map(String)
    .filter((file) => statSync(path.join(dir, file)).isFile())
    .toSorted();
  const hash = createHash("sha256");
  for (const file of files) {
    hash.update(`${file}\0`);
    hash.update(readFileSync(path.join(dir, file)));
    hash.update("\0");
  }
  return hash.digest("hex").slice(0, 16);
};

/** The minimized case by value: the flow, else the counterexample, else nothing. */
const counterexampleOf = (record: FailureRecord): unknown =>
  record.flow ?? null;

export const toTriageRecord = (
  record: FailureRecord,
  context: {
    commit: string;
    corpus: string;
    toolchain?: Toolchain;
    observedAt?: string;
  },
): TriageRecord => {
  const { marker } = record;
  const counterexample = counterexampleOf(record);
  const cause = causeOfRecord(record);
  return {
    version: TRIAGE_RECORD_VERSION,
    commit: context.commit,
    toolchain: context.toolchain ?? toolchainOf(),
    corpus: context.corpus,
    ...failureFields(record),
    repro: {
      command: record.replays.at(0) ?? marker.repro,
      counterexample,
      digest: sha256(stableJson(counterexample)).slice(0, 16),
    },
    cause,
    exact:
      marker.exact ??
      sha256(
        [
          marker.test,
          marker.seed,
          marker.path ?? "",
          stableJson(counterexample),
        ].join("\0"),
      ).slice(0, 16),
    replays: { attempts: 0, reproduced: 0 },
    record,
    observedAt: context.observedAt ?? new Date().toISOString(),
  };
};

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const parseToolchain = (value: unknown): Toolchain | null => {
  if (!isRecord(value)) return null;
  const { bun, node, platform, arch } = value;
  if (
    typeof bun !== "string" ||
    typeof node !== "string" ||
    typeof platform !== "string" ||
    typeof arch !== "string"
  )
    return null;
  return { bun, node, platform, arch };
};

const isCount = (value: unknown): value is number =>
  typeof value === "number" && Number.isSafeInteger(value) && value >= 0;

/** A triage line read back, or null when it is not one. */
export const parseTriageRecord = (value: unknown): TriageRecord | null => {
  if (!isRecord(value) || value["version"] !== TRIAGE_RECORD_VERSION)
    return null;
  const record = parseFailureRecord(value["record"]);
  const toolchain = parseToolchain(value["toolchain"]);
  const { commit, corpus, exact, observedAt, replays, repro } = value;
  if (
    record === null ||
    toolchain === null ||
    typeof commit !== "string" ||
    typeof corpus !== "string" ||
    typeof exact !== "string" ||
    typeof observedAt !== "string" ||
    !isRecord(replays) ||
    !isRecord(repro)
  )
    return null;

  const fields = failureFields(record);
  const { attempts, reproduced } = replays;
  const { command, digest, counterexample } = repro;
  if (
    Object.entries(fields).some(([key, field]) => value[key] !== field) ||
    !isCount(attempts) ||
    !isCount(reproduced) ||
    reproduced > attempts ||
    typeof command !== "string" ||
    typeof digest !== "string" ||
    counterexample === undefined
  )
    return null;

  return {
    version: TRIAGE_RECORD_VERSION,
    commit,
    toolchain,
    corpus,
    ...fields,
    repro: { command, digest, counterexample },
    cause: causeOfRecord(record),
    exact,
    replays: { attempts, reproduced },
    record,
    observedAt,
  };
};

export const readTriageRecords = (file: string): TriageRecord[] =>
  readFileSync(file, "utf8")
    .split("\n")
    .filter((line) => line.trim() !== "")
    .flatMap((line) => {
      const record = parseTriageRecord(JSON.parse(line));
      return record === null ? [] : [record];
    });

/** Records keyed by exact case: replays of one case merge into one record. */
export const mergeTriageRecords = (
  records: readonly TriageRecord[],
): TriageRecord[] => {
  const byExact = new Map<string, TriageRecord>();
  for (const record of records) {
    const known = byExact.get(record.exact);
    if (known === undefined) {
      byExact.set(record.exact, { ...record, replays: { ...record.replays } });
      continue;
    }
    known.replays.attempts += record.replays.attempts;
    known.replays.reproduced += record.replays.reproduced;
  }
  return [...byExact.values()];
};

export type Bucket = {
  signature: string;
  cause: RootCauseSignature;
  records: TriageRecord[];
  tests: string[];
  commits: string[];
  /** The record with the smallest minimized case: the one to read first. */
  smallest: TriageRecord;
  reproduced: number;
  confirmed: boolean;
};

const sizeOf = (record: TriageRecord): number =>
  stableJson(record.repro.counterexample).length;

export const bucketRecords = (
  records: readonly TriageRecord[],
  confirmAfter = 2,
): Bucket[] => {
  const groups = new Map<string, TriageRecord[]>();
  for (const record of mergeTriageRecords(records)) {
    const group = groups.get(record.cause.signature) ?? [];
    group.push(record);
    groups.set(record.cause.signature, group);
  }
  return [...groups.entries()]
    .map(([signature, members]) => {
      const [first, ...others] = members;
      if (first === undefined) throw new Error("A bucket has no records");
      let smallest = first;
      for (const record of others)
        if (sizeOf(record) < sizeOf(smallest)) smallest = record;
      const reproduced = Math.max(
        ...members.map(({ replays }) => replays.reproduced),
      );
      return {
        signature,
        cause: smallest.cause,
        records: members,
        tests: [...new Set(members.map(({ test }) => test))].toSorted(),
        commits: [...new Set(members.map(({ commit }) => commit))].toSorted(),
        smallest,
        reproduced,
        confirmed: reproduced >= confirmAfter,
      };
    })
    .toSorted(
      (a, b) =>
        Number(b.confirmed) - Number(a.confirmed) ||
        b.records.length - a.records.length ||
        (a.signature < b.signature ? -1 : 1),
    );
};

const escapeHtml = (text: string): string =>
  text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");

const MAX_SHOWN_CASE = 6_000;

/** A static page: one row per bucket, its records and repros in a disclosure. */
export const renderTriageHtml = (
  buckets: readonly Bucket[],
  generatedAt = new Date().toISOString(),
): string => {
  const rows = buckets.map((bucket) => {
    const { cause } = bucket;
    const records = bucket.records
      .map(
        (record) =>
          `<li><code>${escapeHtml(record.test)}</code> seed ${record.seed}${record.path === null ? "" : ` path <code>${escapeHtml(record.path)}</code>`} · commit <code>${escapeHtml(record.commit.slice(0, 12))}</code> · replays ${record.replays.reproduced}/${record.replays.attempts}<pre>${escapeHtml(record.repro.command)}</pre></li>`,
      )
      .join("\n");
    const smallest = stableJson(bucket.smallest.repro.counterexample);
    return [
      `<tr class="${bucket.confirmed ? "confirmed" : "candidate"}">`,
      `<td><code>${bucket.signature}</code></td>`,
      `<td>${bucket.confirmed ? "confirmed" : "candidate"}</td>`,
      `<td>${bucket.records.length}</td>`,
      `<td><code>${escapeHtml(cause.invariant)}</code></td>`,
      `<td><code>${escapeHtml(cause.subsystem)}</code></td>`,
      `<td><code>${escapeHtml(cause.ops)}</code></td>`,
      `<td><code>${escapeHtml(cause.delta)}</code></td>`,
      `<td><details><summary>${bucket.tests.length} tests, ${bucket.commits.length} commits</summary>`,
      `<p>Smallest case (digest <code>${bucket.smallest.repro.digest}</code>):</p>`,
      `<pre>${escapeHtml(smallest.length > MAX_SHOWN_CASE ? `${smallest.slice(0, MAX_SHOWN_CASE)}…` : smallest)}</pre>`,
      `<p>First failure:</p><pre>${escapeHtml(bucket.smallest.error)}</pre>`,
      `<ul>${records}</ul></details></td>`,
      "</tr>",
    ].join("");
  });
  const confirmed = buckets.filter(({ confirmed: yes }) => yes).length;
  let cases = 0;
  for (const { records } of buckets) cases += records.length;
  return `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Fuzz triage</title>
<style>
body { font: 14px/1.4 system-ui, sans-serif; margin: 1.5rem; }
table { border-collapse: collapse; width: 100%; }
th, td { border-bottom: 1px solid #ddd; padding: 0.35rem 0.5rem; text-align: left; vertical-align: top; }
tr.confirmed td:nth-child(2) { color: #b60205; font-weight: 600; }
pre { white-space: pre-wrap; max-height: 24rem; overflow: auto; background: #f6f8fa; padding: 0.5rem; }
code { font-size: 12px; }
</style>
</head>
<body>
<h1>Fuzz triage</h1>
<p>${buckets.length} buckets, ${confirmed} confirmed, ${cases} distinct cases. Generated ${escapeHtml(generatedAt)}.</p>
<table>
<thead><tr><th>Signature</th><th>Status</th><th>Cases</th><th>Invariant</th><th>Subsystem</th><th>Operations</th><th>Delta</th><th>Evidence</th></tr></thead>
<tbody>
${rows.join("\n")}
</tbody>
</table>
</body>
</html>
`;
};

/** The failure records under `dirs` and the bare markers in `logs`. */
export const collectFailureRecords = (
  dirs: readonly string[],
  logs: readonly string[],
): FailureRecord[] => {
  const records: FailureRecord[] = [];
  for (const dir of dirs) {
    if (!existsSync(dir)) continue;
    for (const file of readdirSync(dir, { recursive: true }).map(String)) {
      if (!file.endsWith(".json") || file.endsWith(".flow.json")) continue;
      try {
        const record = parseFailureRecord(
          JSON.parse(readFileSync(path.join(dir, file), "utf8")),
        );
        if (record !== null) records.push(record);
      } catch {
        // Not a failure record.
      }
    }
  }
  const markers: FailureMarker[] = logs
    .filter((log) => existsSync(log))
    .flatMap((log) => extractFailureMarkers(readFileSync(log, "utf8")));
  const seen = new Set(
    records.map(({ marker }) => `${marker.fingerprint}\0${marker.seed}`),
  );
  for (const marker of markers) {
    if (seen.has(`${marker.fingerprint}\0${marker.seed}`)) continue;
    records.push({
      version: 1,
      marker,
      replays: [marker.repro],
      error: marker.assertion,
    });
  }
  return records;
};

/**
 * Run `record`'s repro `times` times; a run reproduces it when it fails and
 * logs a marker with the same root cause.
 */
export const replayRecord = (
  record: TriageRecord,
  times: number,
  run: (command: string) => { exitCode: number; output: string } = (
    command,
  ) => {
    const result = Bun.spawnSync(["sh", "-c", command], {
      stdout: "pipe",
      stderr: "pipe",
      env: { ...process.env, CI: "true" },
    });
    return {
      exitCode: result.exitCode,
      output: `${result.stdout.toString()}\n${result.stderr.toString()}`,
    };
  },
): TriageRecord => {
  let reproduced = 0;
  for (let attempt = 0; attempt < times; attempt += 1) {
    const { exitCode, output } = run(record.repro.command);
    if (exitCode === 0) continue;
    let markers: FailureMarker[] = [];
    try {
      markers = extractFailureMarkers(output);
    } catch {
      markers = [];
    }
    const same = markers.some(
      (marker) =>
        causeOfRecord({
          version: 1,
          marker,
          replays: [marker.repro],
          error: marker.assertion,
        }).signature === record.cause.signature,
    );
    if (same) reproduced += 1;
  }
  return {
    ...record,
    replays: {
      attempts: record.replays.attempts + times,
      reproduced: record.replays.reproduced + reproduced,
    },
  };
};

type Options = Record<string, string[]>;
const parseOptions = (
  argv: readonly string[],
): {
  positional: string[];
  options: Options;
} => {
  const positional: string[] = [];
  const options: Options = {};
  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index] ?? "";
    if (arg.startsWith("--")) {
      const value = argv[index + 1] ?? "";
      index += 1;
      (options[arg.slice(2)] ??= []).push(value);
    } else positional.push(arg);
  }
  return { positional, options };
};
const one = (options: Options, name: string): string | undefined =>
  options[name]?.at(-1);

const gitHead = (): string => {
  const result = Bun.spawnSync(["git", "rev-parse", "HEAD"], {
    stdout: "pipe",
  });
  return result.stdout.toString().trim();
};

const main = (): void => {
  const [command, ...rest] = process.argv.slice(2);
  const { positional, options } = parseOptions(rest);
  if (command === "collect") {
    const out = one(options, "out");
    if (out === undefined) throw new Error("collect needs --out");
    const corpusDir = one(options, "corpus-dir");
    const corpus =
      one(options, "corpus") ??
      (corpusDir === undefined ? "" : corpusDigest(corpusDir));
    const commit = one(options, "commit") ?? gitHead();
    const records = collectFailureRecords(
      options["records"] ?? [],
      options["log"] ?? [],
    ).map((record) => toTriageRecord(record, { commit, corpus }));
    for (const record of records)
      appendFileSync(out, `${JSON.stringify(record)}\n`);
    console.log(`Collected ${records.length} findings into ${out}.`);
    return;
  }
  if (command === "replay") {
    const [file] = positional;
    if (file === undefined) throw new Error("replay needs a findings file");
    const times = Number(one(options, "times") ?? "3");
    const replayed = mergeTriageRecords(readTriageRecords(file)).map((record) =>
      replayRecord(record, times),
    );
    writeFileSync(
      file,
      replayed.map((record) => `${JSON.stringify(record)}\n`).join(""),
    );
    console.log(`Replayed ${replayed.length} findings ${times} times each.`);
    return;
  }
  if (command === "bucket") {
    const [file] = positional;
    if (file === undefined) throw new Error("bucket needs a findings file");
    const buckets = bucketRecords(
      readTriageRecords(file),
      Number(one(options, "confirm") ?? "2"),
    );
    const html = one(options, "html");
    if (html !== undefined) writeFileSync(html, renderTriageHtml(buckets));
    const json = one(options, "json");
    if (json !== undefined)
      writeFileSync(
        json,
        `${JSON.stringify(
          buckets.map(({ smallest, records, ...bucket }) => ({
            ...bucket,
            cases: records.length,
            smallest: smallest.repro,
          })),
          null,
          2,
        )}\n`,
      );
    for (const bucket of buckets)
      console.log(
        `${bucket.signature} ${bucket.confirmed ? "confirmed" : "candidate"} ${bucket.records.length} cases: ${bucket.cause.invariant} in ${bucket.cause.subsystem}`,
      );
    return;
  }
  throw new Error(
    "Usage: bun scripts/fuzz-triage.ts collect|replay|bucket … (see the header)",
  );
};

if (import.meta.main) main();
