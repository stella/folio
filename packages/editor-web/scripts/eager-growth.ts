// How much one change may grow the eager editor bundle, and the reasons a
// change declares for growing it further.

import { Result, TaggedError } from "better-result";

export const EAGER_ADAPTERS = ["react", "vue"] as const;
export type EagerAdapter = (typeof EAGER_ADAPTERS)[number];
export type EagerMetrics = { minified: number; gzip: number; docxOps: number };
export const EAGER_METRIC_NAMES = [
  "minified",
  "gzip",
  "docxOps",
] as const satisfies readonly (keyof EagerMetrics)[];
type EagerMetric = (typeof EAGER_METRIC_NAMES)[number];

/**
 * Growth one change may add over its base without a reason file, in bytes.
 * Over 59 merge-queue runs from 2026-12-20 to 2026-12-21, a change that grew
 * the bundle added 1.6 kB minified, 0.6 kB gzip and 1.2 kB of ops on
 * average; 7 grew past these numbers (at most 8.1 kB, 3.3 kB and 4.0 kB).
 */
export const EAGER_GROWTH_ALLOWANCE = {
  minified: 4_000,
  gzip: 1_500,
  docxOps: 2_000,
} as const satisfies EagerMetrics;

export const EAGER_GROWTH_REASONS_DIRECTORY = "scripts/eager-growth-reasons";
export const EAGER_BUNDLE_CEILINGS_FILE =
  "packages/editor-web/scripts/eager-bundle-ceilings.ts";

export class EagerGrowthReasonError extends TaggedError(
  "EagerGrowthReasonError",
)<{ message: string }> {}

/** One reason file: why a change grows the eager bundle, and by how much. */
export type EagerGrowthReason = {
  reason: string;
  growth: ReadonlyMap<EagerAdapter, Partial<EagerMetrics>>;
};

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const isAdapter = (value: string): value is EagerAdapter =>
  EAGER_ADAPTERS.some((adapter) => adapter === value);

const isMetric = (value: string): value is EagerMetric =>
  EAGER_METRIC_NAMES.some((metric) => metric === value);

const isGrowth = (value: unknown): value is number =>
  typeof value === "number" && Number.isSafeInteger(value) && value > 0;

/**
 * Parse a reason file: `{ "reason": "…", "react": { "minified": 10240 } }`,
 * with a positive byte delta for each adapter metric the change grows.
 */
export const parseEagerGrowthReason = (
  value: unknown,
  file: string,
): Result<EagerGrowthReason, EagerGrowthReasonError> => {
  const invalid = (detail: string) =>
    Result.err(
      new EagerGrowthReasonError({ message: `Invalid ${file}: ${detail}` }),
    );
  if (!isRecord(value)) return invalid("expected an object");
  const { reason, ...adapters } = value;
  if (typeof reason !== "string" || reason.trim() === "")
    return invalid("`reason` must say why the eager bundle grows");
  const growth = new Map<EagerAdapter, Partial<EagerMetrics>>();
  for (const [adapter, entry] of Object.entries(adapters)) {
    if (!isAdapter(adapter))
      return invalid(`${adapter} is not one of ${EAGER_ADAPTERS.join(", ")}`);
    if (!isRecord(entry))
      return invalid(`${adapter} must map metrics to byte growth`);
    const deltas: Partial<EagerMetrics> = {};
    for (const [metric, delta] of Object.entries(entry)) {
      if (!isMetric(metric)) return invalid(`${adapter}.${metric} is unknown`);
      if (!isGrowth(delta))
        return invalid(`${adapter}.${metric} must be a positive integer`);
      deltas[metric] = delta;
    }
    if (Object.keys(deltas).length === 0)
      return invalid(`${adapter} declares no growth`);
    growth.set(adapter, deltas);
  }
  if (growth.size === 0) return invalid("declares no growth");
  return Result.ok({ reason, growth });
};

export type EvaluateEagerGrowthOptions = {
  base: ReadonlyMap<EagerAdapter, EagerMetrics>;
  head: ReadonlyMap<EagerAdapter, EagerMetrics>;
  /** The reason files this change adds; those already on the base are spent. */
  reasons: readonly EagerGrowthReason[];
};

/**
 * Failures for each adapter metric this change grows past the allowance
 * without a reason declaring that growth. A declared delta must also stay
 * within the allowance of the measured growth, so it states the real number.
 */
export const evaluateEagerGrowth = ({
  base,
  head,
  reasons,
}: EvaluateEagerGrowthOptions): string[] => {
  const failures: string[] = [];
  for (const adapter of EAGER_ADAPTERS) {
    const before = base.get(adapter);
    const after = head.get(adapter);
    if (before === undefined || after === undefined) {
      failures.push(`${adapter}: missing a measurement`);
      continue;
    }
    for (const metric of EAGER_METRIC_NAMES) {
      const growth = after[metric] - before[metric];
      const allowance = EAGER_GROWTH_ALLOWANCE[metric];
      const declared = reasons.reduce(
        (sum, { growth: deltas }) => sum + (deltas.get(adapter)?.[metric] ?? 0),
        0,
      );
      const label = `${adapter}.${metric}: base ${before[metric]}, new ${after[metric]}, growth ${growth}`;
      if (growth > Math.max(allowance, declared))
        failures.push(
          `${label} over the ${allowance}-byte allowance; move the addition out of the eager graph, or add ${EAGER_GROWTH_REASONS_DIRECTORY}/<branch>.json with a reason and "${adapter}": { "${metric}": ${growth} }`,
        );
      else if (declared > Math.max(growth, 0) + allowance)
        failures.push(
          growth > 0
            ? `${label}, declared ${declared}; set the declared growth to ${growth}`
            : `${label}, declared ${declared}; remove the declared growth`,
        );
    }
  }
  return failures;
};

/**
 * The backstop ceilings move only in a release or a dedicated pull request,
 * so a change to package source never raises them.
 */
export const ceilingEditFailure = (
  changedFiles: readonly string[],
): string | undefined => {
  if (!changedFiles.includes(EAGER_BUNDLE_CEILINGS_FILE)) return undefined;
  const sources = changedFiles.filter((file) =>
    /^packages\/[^/]+\/src\//u.test(file),
  );
  if (sources.length === 0) return undefined;
  return `${EAGER_BUNDLE_CEILINGS_FILE} changes together with package source (${sources.join(", ")}); raise the backstop ceilings only in a release or a dedicated chore pull request, and declare this change's growth in ${EAGER_GROWTH_REASONS_DIRECTORY}/ instead`;
};
