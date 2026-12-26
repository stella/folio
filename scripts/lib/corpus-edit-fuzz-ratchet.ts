/** What a pinned corpus edit-fuzz run may find, and what it may no longer. */
import { z } from "zod";

import { editFailure } from "../../test/corpus-edit-fuzz-contract";

const count = z.int().nonnegative();
const sha256 = z.string();
const documentFields = {
  document: z.string(),
  sha256,
  seed: z.uint32(),
};
const editCase = editFailure.extend(documentFields);
export type EditCase = z.output<typeof editCase>;
const incompleteSchema = z.object({
  ...documentFields,
  reason: z.enum(["timeout", "worker"]),
  detail: z.string(),
  durationMs: count,
});
export type Incomplete = z.output<typeof incompleteSchema>;
export const editReport = z.object({
  schemaVersion: z.literal(3),
  lockDigest: z.string(),
  shard: z.string().nullable(),
  sample: z.int().positive().nullable(),
  documents: count,
  parsed: count,
  attempts: count,
  counts: z.record(z.string(), count),
  cases: z.array(editCase),
  incomplete: z.array(incompleteSchema),
});
export type EditReport = z.output<typeof editReport>;

const finding = z.strictObject({
  document: z.string(),
  sha256,
  signature: z.string(),
  /** Why it is there, which a person writes: no entry stands without one. */
  cause: z.string().trim().min(1, "a finding needs a cause"),
  /** An unjudged finding is recorded, not accepted: no one has said yet whether folio or the check is wrong. */
  verdict: z.enum(["defect", "check", "unjudged"]),
  /** One diagnostic, to read; it is no part of the identity. */
  observed: z.string(),
});
export type BaselineFinding = z.output<typeof finding>;

/**
 * The findings a pinned corpus run is expected to have, by file and signature.
 * The edit is no part of that: block ids folio mints change it for a finding
 * that did not change.
 *
 * What the check cannot model is no finding. It is counted by kind, over the
 * whole run, and may not grow. Neither may the number of files past the
 * deadline: which ones they are drifts with the machine's load, so a file that
 * timed out has none of its findings counted missing.
 */
export const editBaseline = z.strictObject({
  schemaVersion: z.literal(4),
  lockDigest: z.string(),
  timeouts: count,
  gaps: z.record(z.string(), count),
  findings: z.array(finding),
});
export type EditBaseline = z.output<typeof editBaseline>;

export const GAP_CLASS = "oracle-gap";
const OBSERVED_LIMIT = 400;

/** Pinned file hash and failure category. */
export const caseIdentity = ({
  sha256: hash,
  signature,
}: Pick<EditCase, "sha256" | "signature">): string => `${hash}::${signature}`;

/** A gap without the operation that met it and the block it met it at. */
export const gapKind = (gap: string): string =>
  gap
    .replace(/^[a-zA-Z]+: /u, "")
    .replaceAll(/\bblock [0-9A-F]{8}\b/gu, "block");

const byIdentity = <Case extends Pick<EditCase, "sha256" | "signature">>(
  cases: readonly Case[],
): Map<string, Case> => {
  const found = new Map<string, Case>();
  for (const each of cases) {
    const identity = caseIdentity(each);
    if (!found.has(identity)) found.set(identity, each);
  }
  return found;
};

const findingsOf = (reports: readonly EditReport[]): Map<string, EditCase> =>
  byIdentity(
    reports
      .flatMap(({ cases }) => cases)
      .filter(({ class: kind }) => kind !== GAP_CLASS),
  );

/** How many cases meet each kind of gap. */
export const gapCounts = (
  reports: readonly EditReport[],
): Record<string, number> => {
  const counts = new Map<string, number>();
  for (const { gaps } of reports.flatMap(({ cases }) => cases))
    for (const kind of new Set(gaps.map(gapKind)))
      counts.set(kind, (counts.get(kind) ?? 0) + 1);
  return Object.fromEntries(
    [...counts].toSorted(([left], [right]) => (left < right ? -1 : 1)),
  );
};

const incompleteOf = (
  reports: readonly EditReport[],
  wanted: Incomplete["reason"],
): Incomplete[] =>
  reports
    .flatMap(({ incomplete }) => incomplete)
    .filter(({ reason }) => reason === wanted);

export type CountChange = { name: string; was: number; now: number };
export type EditComparison = {
  introduced: EditCase[];
  missing: BaselineFinding[];
  crashed: Incomplete[];
  /** Counts above the recorded ones. */
  grown: CountChange[];
  /** Counts below the recorded ones: no failure, but worth recording. */
  shrunk: CountChange[];
};

/** A sampled run may find nothing new; a full run must match in both directions. */
export const compareBaseline = (
  reports: readonly EditReport[],
  baseline: EditBaseline,
): EditComparison => {
  if (reports.some(({ lockDigest }) => lockDigest !== baseline.lockDigest)) {
    throw new Error(
      "edit fuzz report and baseline name different corpus locks",
    );
  }
  const fullRun =
    reports.length === 1 &&
    reports[0]?.shard === null &&
    reports[0]?.sample === null;
  const allShards =
    reports.length > 1 &&
    reports.every(({ sample }) => sample === null) &&
    Array.from(
      { length: reports.length },
      (_, index) => `${index + 1}/${reports.length}`,
    ).every((shard) => reports.some((report) => report.shard === shard));
  if (!fullRun && !allShards && reports.length > 1) {
    throw new Error("edit fuzz check needs every shard exactly once");
  }
  const observed = findingsOf(reports);
  const recorded = byIdentity(baseline.findings);
  if (recorded.size !== baseline.findings.length) {
    throw new Error("edit fuzz baseline names a finding twice");
  }
  const timeouts = incompleteOf(reports, "timeout");
  const timedOut = new Set(timeouts.map(({ sha256: hash }) => hash));
  const gaps = gapCounts(reports);
  const changes = [
    { name: "timeouts", was: baseline.timeouts, now: timeouts.length },
    ...[...new Set([...Object.keys(baseline.gaps), ...Object.keys(gaps)])]
      .toSorted()
      .map((kind) => ({
        name: `gap: ${kind}`,
        was: baseline.gaps[kind] ?? 0,
        now: gaps[kind] ?? 0,
      })),
  ];
  const isWhole = fullRun || allShards;
  return {
    introduced: [...observed]
      .filter(([identity]) => !recorded.has(identity))
      .map(([, found]) => found),
    missing: isWhole
      ? [...recorded]
          .filter(
            ([identity, { sha256: hash }]) =>
              !observed.has(identity) && !timedOut.has(hash),
          )
          .map(([, found]) => found)
      : [],
    crashed: incompleteOf(reports, "worker"),
    grown: changes.filter(({ was, now }) => now > was),
    shrunk: isWhole ? changes.filter(({ was, now }) => now < was) : [],
  };
};

export const isMatch = ({
  introduced,
  missing,
  crashed,
  grown,
}: EditComparison): boolean =>
  [introduced, missing, crashed, grown].every(({ length }) => length === 0);

const shortened = (text: string): string => {
  const line = text.replaceAll(/\s+/gu, " ").trim();
  return line.length > OBSERVED_LIMIT
    ? `${line.slice(0, OBSERVED_LIMIT - 1)}…`
    : line;
};

/**
 * The baseline a complete run records. A finding already known keeps the cause
 * and verdict a person gave it; a new one gets none, which {@link editBaseline}
 * refuses until one is written.
 */
export const baselineOf = (
  reports: readonly EditReport[],
  known: readonly BaselineFinding[],
): EditBaseline => {
  const lockDigest = reports.at(0)?.lockDigest;
  if (
    lockDigest === undefined ||
    reports.some((report) => report.lockDigest !== lockDigest)
  )
    throw new Error("edit fuzz reports name different corpus locks");
  const recorded = byIdentity(known);
  return {
    schemaVersion: 4,
    lockDigest,
    timeouts: incompleteOf(reports, "timeout").length,
    gaps: gapCounts(reports),
    findings: [...findingsOf(reports)]
      .map(([identity, { document, sha256: hash, signature, observed }]) => ({
        document,
        sha256: hash,
        signature,
        cause: recorded.get(identity)?.cause ?? "",
        verdict: recorded.get(identity)?.verdict ?? ("unjudged" as const),
        observed: shortened(observed),
      }))
      .toSorted((left, right) =>
        `${left.document} ${left.signature}` <
        `${right.document} ${right.signature}`
          ? -1
          : 1,
      ),
  };
};
