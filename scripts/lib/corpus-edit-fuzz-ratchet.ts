/** Stable identities for the failures in a pinned corpus edit-fuzz run. */
import { createHash } from "node:crypto";
import { z } from "zod";

import { editFailure } from "../../test/corpus-edit-fuzz-contract";

const count = z.int().nonnegative();
const documentFields = {
  document: z.string(),
  sha256: z.string(),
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
  schemaVersion: z.literal(2),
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

/**
 * The failure identities a pinned corpus run is expected to find.
 *
 * A timeout is no identity: a wall-clock limit drifts with machine load, so a
 * document near the deadline would pass one run and fail the next for nothing
 * the code did. Timeouts are listed in the run summary instead, and a timed
 * out document's own identities are not counted missing. A worker that
 * crashes always fails the ratchet.
 */
export const editBaseline = z.object({
  schemaVersion: z.literal(3),
  lockDigest: z.string(),
  identities: z.array(z.string()),
});
export type EditBaseline = z.output<typeof editBaseline>;

const stableOperation = (
  operation: EditCase["operations"][number]["operation"],
): Record<string, unknown> => {
  const result: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(operation)) {
    if (key === "blockId" || key === "precondition") continue;
    if (key === "range" && typeof value === "object" && value !== null) {
      const range: Record<string, unknown> = {};
      for (const [rangeKey, rangeValue] of Object.entries(value)) {
        if (rangeKey === "blockId" || rangeKey === "selectedTextHash") continue;
        range[rangeKey] = rangeValue;
      }
      result[key] = range;
      continue;
    }
    result[key] = value;
  }
  return result;
};

/**
 * Pinned document hash, failure category and reduced request without
 * generated block ids or content hashes; diagnostics may contain volatile SDK ids.
 */
export const caseIdentity = ({
  sha256,
  seed,
  signature,
  expected,
  operations,
}: EditCase): string => {
  const stableOperations = operations.map(({ mode, operation }) => ({
    mode,
    operation: stableOperation(operation),
  }));
  const detail = createHash("sha256")
    .update(JSON.stringify({ seed, expected, operations: stableOperations }))
    .digest("hex");
  return `${sha256}::${signature}::${detail}`;
};

const duplicateIds = (ids: readonly string[]): string[] => {
  const seen = new Set<string>();
  const duplicates = new Set<string>();
  for (const id of ids) {
    if (seen.has(id)) duplicates.add(id);
    seen.add(id);
  }
  return [...duplicates].toSorted();
};

const documentOf = (identity: string): string =>
  identity.slice(0, identity.indexOf("::"));

/** A sampled run may find no new case; a full run must match in both directions. */
export const compareBaseline = (
  reports: readonly EditReport[],
  baseline: EditBaseline,
): {
  introduced: string[];
  missing: string[];
  duplicates: string[];
  crashed: Incomplete[];
} => {
  if (
    baseline.schemaVersion !== 3 ||
    reports.some(
      ({ schemaVersion, lockDigest }) =>
        schemaVersion !== 2 || lockDigest !== baseline.lockDigest,
    )
  ) {
    throw new Error(
      "edit fuzz report and baseline versions or lock digests differ",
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
  const observed = reports.flatMap(({ cases }) => cases.map(caseIdentity));
  const incomplete = reports.flatMap(({ incomplete: cases }) => cases);
  const timedOut = new Set(
    incomplete
      .filter(({ reason }) => reason === "timeout")
      .map(({ sha256 }) => sha256),
  );
  const baselineIds = new Set(baseline.identities);
  const observedIds = new Set(observed);
  const baselineDuplicates = duplicateIds(baseline.identities);
  if (baselineDuplicates.length > 0) {
    throw new Error(
      `edit fuzz baseline contains duplicate identities: ${baselineDuplicates.length}`,
    );
  }
  return {
    introduced: [...observedIds]
      .filter((id) => !baselineIds.has(id))
      .toSorted(),
    missing:
      fullRun || allShards
        ? [...baselineIds]
            .filter(
              (id) => !observedIds.has(id) && !timedOut.has(documentOf(id)),
            )
            .toSorted()
        : [],
    duplicates: duplicateIds(observed),
    crashed: incomplete.filter(({ reason }) => reason === "worker"),
  };
};

/** The baseline a complete run records: its identities, once each, sorted. */
export const baselineOf = (reports: readonly EditReport[]): EditBaseline => {
  const lockDigest = reports.at(0)?.lockDigest;
  if (
    lockDigest === undefined ||
    reports.some((report) => report.lockDigest !== lockDigest)
  )
    throw new Error("edit fuzz reports name different corpus locks");
  return {
    schemaVersion: 3,
    lockDigest,
    identities: [
      ...new Set(reports.flatMap(({ cases }) => cases.map(caseIdentity))),
    ].toSorted(),
  };
};
