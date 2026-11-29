/**
 * A preview of how the open fuzz issues regroup under root-cause signatures
 * (test/consumer-scenarios/support/root-cause.ts). Read-only: it never edits,
 * closes or comments on an issue; the plan it renders is for a person to
 * approve before anything changes.
 */
import {
  type RootCause,
  rootCauseOf,
  withSignature,
} from "../test/consumer-scenarios/support/root-cause";
import { parseSignatureState } from "./fuzz-failure-issues";
import { type Issue, type SeedRow, stateOfIssue } from "./fuzz-issue-classes";

export type IssueCauses = {
  issue: Issue;
  /** Root-cause signature → the rows (or legacy evidence) behind it. */
  causes: Map<string, { cause: RootCause; rows: number }>;
};

export type RootCauseConsolidation = {
  open: number;
  parsed: IssueCauses[];
  unparsed: Issue[];
  /** Root causes several issues share: candidates to merge into the lowest. */
  merges: {
    signature: string;
    cause: RootCause;
    keep: number;
    merge: number[];
  }[];
  /** Issues that hold several root causes: candidates to split. */
  splits: {
    issue: number;
    causes: { signature: string; cause: RootCause; rows: number }[];
  }[];
};

/** The test a stored row was seen in, from its issue's class key. */
const testOfRow = (key: string, row: SeedRow): string => {
  let parts: unknown;
  try {
    parts = JSON.parse(key);
  } catch {
    parts = [];
  }
  const kind = Array.isArray(parts) ? parts[0] : undefined;
  if (
    kind === "fuzz-check" &&
    Array.isArray(parts) &&
    typeof parts[1] === "string"
  )
    return parts[1];
  return `consumer flow ${row.fixture ?? ""} / ${row.mode}`;
};

/** A fuzz check's row stores its test where a consumer row stores its flow. */
const TEST_NAME = /::|\.(?:test|spec|fuzz|property)\.|^consumer flow /u;

const causeOfRow = (key: string, row: SeedRow): RootCause => {
  const named = TEST_NAME.test(row.flow);
  const test = named ? row.flow : testOfRow(key, row);
  const flow = !named && row.flow !== "" ? row.flow : undefined;
  return rootCauseOf({
    test,
    failure: new Error(row.evidence),
    ...(flow === undefined ? {} : { flow }),
  });
};

const add = (
  causes: IssueCauses["causes"],
  cause: RootCause,
  rows = 1,
  signature = withSignature(cause).signature,
): void => {
  const known = causes.get(signature);
  if (known === undefined) causes.set(signature, { cause, rows });
  else known.rows += rows;
};

/** The root causes an open issue holds, or null when its body says nothing parseable. */
export const causesOfIssue = (issue: Issue): IssueCauses | null => {
  const causes: IssueCauses["causes"] = new Map();
  const state = stateOfIssue(issue);
  if (state !== null) {
    if (state.cause !== undefined && state.seeds.length === 0)
      add(causes, state.cause);
    for (const row of state.seeds) {
      // A row the reporter filed under a root cause keeps that signature.
      const alias = state.aliases[row.fingerprint];
      const cause =
        alias !== undefined && state.cause?.signature === alias
          ? state.cause
          : causeOfRow(state.key, row);
      add(causes, cause, 1, alias);
    }
    return causes.size === 0 ? null : { issue, causes };
  }
  let signature = null;
  try {
    signature = parseSignatureState(issue);
  } catch {
    signature = null;
  }
  if (signature === null) return null;
  add(
    causes,
    rootCauseOf({
      test: signature.signature.test,
      failure: new Error(signature.assertion),
    }),
    signature.seeds.length || 1,
  );
  return { issue, causes };
};

export const planRootCauseConsolidation = (
  issues: readonly Issue[],
): RootCauseConsolidation => {
  const open = issues.filter(({ state }) => state === "open");
  const parsed: IssueCauses[] = [];
  const unparsed: Issue[] = [];
  for (const issue of open) {
    const causes = causesOfIssue(issue);
    if (causes === null) unparsed.push(issue);
    else parsed.push(causes);
  }
  const holders = new Map<string, { cause: RootCause; issues: number[] }>();
  for (const { issue, causes } of parsed) {
    for (const [signature, { cause }] of causes) {
      const holder = holders.get(signature) ?? { cause, issues: [] };
      holder.issues.push(issue.number);
      holders.set(signature, holder);
    }
  }
  const merges = [...holders.entries()]
    .filter(([, { issues: numbers }]) => numbers.length > 1)
    .map(([signature, { cause, issues: numbers }]) => {
      const sorted = numbers.toSorted((a, b) => a - b);
      return {
        signature,
        cause,
        keep: sorted[0] ?? 0,
        merge: sorted.slice(1),
      };
    })
    .toSorted((a, b) => b.merge.length - a.merge.length || a.keep - b.keep);
  const splits = parsed
    .filter(({ causes }) => causes.size > 1)
    .map(({ issue, causes }) => ({
      issue: issue.number,
      causes: [...causes.entries()]
        .map(([signature, { cause, rows }]) => ({ signature, cause, rows }))
        .toSorted((a, b) => b.rows - a.rows),
    }))
    .toSorted((a, b) => b.causes.length - a.causes.length || a.issue - b.issue);
  return { open: open.length, parsed, unparsed, merges, splits };
};

const describeCause = (cause: RootCause): string =>
  [
    `\`${cause.invariant}\` in \`${cause.subsystem}\``,
    cause.ops === "" ? "" : `ops \`${cause.ops}\``,
    cause.delta === "" ? "" : `delta \`${cause.delta}\``,
  ]
    .filter(Boolean)
    .join(", ");

/** The plan as Markdown, for approval; it lists, it does not act. */
export const renderRootCausePlan = (
  plan: RootCauseConsolidation,
  generatedAt = new Date().toISOString(),
): string => {
  const causes = new Set(
    plan.parsed.flatMap(({ causes: held }) => [...held.keys()]),
  );
  let merged = 0;
  for (const { merge } of plan.merges) merged += merge.length;
  return [
    "# Fuzz issue consolidation preview (root-cause signatures)",
    "",
    `Generated ${generatedAt}. Preview only: no issue was edited, closed, relabelled or commented on.`,
    "",
    `- Open fuzz issues: ${plan.open} (${plan.parsed.length} parsed, ${plan.unparsed.length} unparsed)`,
    `- Distinct root causes in them: ${causes.size}`,
    `- Root causes held by more than one issue (merge candidates): ${plan.merges.length}, covering ${merged} issues that would merge into a lower one`,
    `- Issues holding more than one root cause (split candidates): ${plan.splits.length}`,
    "",
    "## Merge candidates",
    "",
    ...(plan.merges.length === 0
      ? ["None."]
      : plan.merges.map(
          ({ signature, cause, keep, merge }) =>
            `- \`${signature}\` ${describeCause(cause)}: keep #${keep}, merge ${merge.map((number) => `#${number}`).join(", ")}`,
        )),
    "",
    "## Split candidates",
    "",
    ...(plan.splits.length === 0
      ? ["None."]
      : plan.splits.flatMap(({ issue, causes: held }) => [
          `- #${issue}: ${held.length} root causes`,
          ...held.map(
            ({ signature, cause, rows }) =>
              `  - \`${signature}\` (${rows} rows) ${describeCause(cause)}`,
          ),
        ])),
    "",
    "## Unparsed (left as they are)",
    "",
    plan.unparsed.length === 0
      ? "None."
      : plan.unparsed.map(({ number }) => `#${number}`).join(", "),
    "",
  ].join("\n");
};
