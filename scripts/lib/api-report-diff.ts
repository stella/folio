// Rendering for the public-API snapshot gate's two failure modes.
//
// `api:check` used to name the entries that drifted and stop there, which reads
// as "the snapshot is stale" even when the generator was fed a stale build. Both
// failures now say what actually differs, so a red CI run can be read without
// reproducing the environment locally.

export type RenderReportDiffOptions = {
  /** The side taken as given: the `api-reports/` snapshot, or the first build. */
  baseline: string;
  /** The side under test: what API Extractor or a repeated build just produced. */
  candidate: string;
  /** Lines to print before truncating; the count of dropped lines is reported. */
  maxLines: number;
};

/**
 * A unified-style diff with `-` for the baseline and `+` for the candidate.
 * Deliberately not a real unified diff: no hunk headers and no context, because
 * the only question a reader has is which lines moved.
 */
export const renderReportDiff = ({
  baseline,
  candidate,
  maxLines,
}: RenderReportDiffOptions): string => {
  const left = baseline.split("\n");
  const right = candidate.split("\n");
  const lines: string[] = [];
  for (const change of Bun.diff.arrays(left, right)) {
    if (!change.added && !change.removed) continue;
    const prefix = change.removed ? "-" : "+";
    for (const line of change.value) lines.push(prefix + line);
  }

  if (lines.length <= maxLines) return lines.join("\n");
  const dropped = lines.length - maxLines;
  return [
    ...lines.slice(0, maxLines),
    `… ${dropped} more diff line(s) truncated`,
  ].join("\n");
};

export type StaleBuildInput = {
  /** Modification time of the built declaration the report was extracted from. */
  declarationModifiedMs: number;
  /** Modification time of the newest source file in the same package. */
  newestSourceModifiedMs: number;
};

/**
 * Whether a declaration predates the sources it claims to describe.
 *
 * A stale `dist` makes the gate compare a snapshot of the branch against a
 * report of some earlier tree, which surfaces as drift that no `api:update` can
 * settle. Equal timestamps pass: a build that finished in the same millisecond
 * as the last source write is not evidence of staleness.
 */
export const isStaleDeclaration = ({
  declarationModifiedMs,
  newestSourceModifiedMs,
}: StaleBuildInput): boolean => declarationModifiedMs < newestSourceModifiedMs;
