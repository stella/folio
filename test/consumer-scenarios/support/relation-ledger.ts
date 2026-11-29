/**
 * The relation ledger: for each metamorphic relation (support/metamorphic.ts),
 * how often it was eligible and how each eligible comparison ended.
 *
 * - `checked`: compared and equal.
 * - `tolerated`: equal only once a stated tolerance was applied (keyed by it).
 * - `refused`: an engine refusal ended the comparison (keyed by what refused).
 * - `skipped`: a precondition of the relation was not met (keyed by which).
 * - `failed`: compared and different (keyed by the relation's check).
 *
 * `eligible` is their sum. A scenario process writes its ledger to
 * FOLIO_SCENARIO_COVERAGE_DIR when it exits; the runner
 * (scripts/consumer-scenarios.ts) merges them, prints the table and writes
 * the merged JSON where FOLIO_SCENARIO_RELATIONS_OUT (or `--relations-out`)
 * names. Imports nothing from folio: the runner reads it from the monorepo.
 */

import { mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";

import { type Relation, RELATIONS } from "./relation-contract.ts";

export const OUTCOMES = [
  "checked",
  "tolerated",
  "refused",
  "skipped",
  "failed",
] as const;
export type Outcome = (typeof OUTCOMES)[number];

export type RelationTally = {
  /** Whether the relation ran in any merged process. */
  enabled: boolean;
  /** Whether a failure was thrown (else recorded and printed only). */
  enforced: boolean;
} & Record<Outcome, Record<string, number>>;

export type RelationLedger = {
  version: 1;
  /** `full`, `sampled`, or `mixed` once processes of both depths merge. */
  depth: "full" | "sampled" | "mixed";
  relations: Record<Relation, RelationTally>;
  /** The first few failures each relation recorded, for triage. */
  examples: Partial<Record<Relation, string[]>>;
};

/** Failures kept per relation in `examples`. */
const EXAMPLES = 5;

const emptyTally = (): RelationTally => ({
  enabled: false,
  enforced: false,
  checked: {},
  tolerated: {},
  refused: {},
  skipped: {},
  failed: {},
});

export const emptyRelationLedger = (
  depth: RelationLedger["depth"] = "sampled",
): RelationLedger => ({
  version: 1,
  depth,
  relations: Object.fromEntries(
    RELATIONS.map((relation) => [relation, emptyTally()]),
  ) as Record<Relation, RelationTally>,
  examples: {},
});

const sum = (counts: Record<string, number>): number =>
  Object.values(counts).reduce((total, count) => total + count, 0);

/** How many comparisons `tally` saw, whatever their outcome. */
export const eligibleOf = (tally: RelationTally): number =>
  OUTCOMES.reduce((total, outcome) => total + sum(tally[outcome]), 0);

/** How many times `outcome` happened, over all its reasons. */
export const outcomeCount = (tally: RelationTally, outcome: Outcome): number =>
  sum(tally[outcome]);

export const recordOutcome = (
  ledger: RelationLedger,
  relation: Relation,
  outcome: Outcome,
  reason: string,
): void => {
  const counts = ledger.relations[relation][outcome];
  counts[reason] = (counts[reason] ?? 0) + 1;
};

export const recordExample = (
  ledger: RelationLedger,
  relation: Relation,
  message: string,
): void => {
  const list = (ledger.examples[relation] ??= []);
  if (list.length < EXAMPLES) list.push(message.slice(0, 4000));
};

const addCounts = (
  into: Record<string, number>,
  from: Record<string, number>,
): void => {
  for (const [reason, count] of Object.entries(from))
    into[reason] = (into[reason] ?? 0) + count;
};

export const mergeRelationLedgers = (
  ledgers: readonly RelationLedger[],
): RelationLedger => {
  const depths = new Set(ledgers.map(({ depth }) => depth));
  const merged = emptyRelationLedger(
    depths.size > 1 ? "mixed" : (ledgers[0]?.depth ?? "sampled"),
  );
  for (const ledger of ledgers) {
    for (const relation of RELATIONS) {
      const from = ledger.relations[relation];
      if (from === undefined) continue;
      const into = merged.relations[relation];
      into.enabled ||= from.enabled;
      into.enforced ||= from.enforced;
      for (const outcome of OUTCOMES) addCounts(into[outcome], from[outcome]);
    }
    for (const [relation, messages] of Object.entries(ledger.examples)) {
      for (const message of messages ?? [])
        recordExample(merged, relation as Relation, message);
    }
  }
  return merged;
};

/** Every relation ledger a scenario process wrote into `dir`, merged. */
export const mergeRelationFiles = (dir: string): RelationLedger => {
  let files: string[] = [];
  try {
    files = readdirSync(dir).filter(
      (file) => file.startsWith("relations-") && file.endsWith(".json"),
    );
  } catch {
    return emptyRelationLedger();
  }
  return mergeRelationLedgers(
    files.map(
      (file) =>
        JSON.parse(
          readFileSync(path.join(dir, file), "utf8"),
        ) as RelationLedger,
    ),
  );
};

const reasons = (counts: Record<string, number>): string =>
  Object.entries(counts)
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([reason, count]) => `${reason} ×${String(count)}`)
    .join("; ");

/** The ledger as a table: one line per relation, then the reasons per outcome. */
export const formatRelationLedger = (ledger: RelationLedger): string =>
  [
    `metamorphic relations (${ledger.depth}): eligible / checked / tolerated / refused / skipped / failed`,
    ...RELATIONS.flatMap((relation) => {
      const tally = ledger.relations[relation];
      if (!tally.enabled) return [`  ${relation}: off`];
      const counts = [
        eligibleOf(tally),
        ...OUTCOMES.map((outcome) => outcomeCount(tally, outcome)),
      ].join(" / ");
      return [
        `  ${relation}${tally.enforced ? "" : " (report-only)"}: ${counts}`,
        ...OUTCOMES.filter(
          (outcome) =>
            outcomeCount(tally, outcome) > 0 && outcome !== "checked",
        ).map((outcome) => `    ${outcome}: ${reasons(tally[outcome])}`),
      ];
    }),
  ].join("\n");

/** This process's ledger, written on exit when the runner gave a directory. */
export const PROCESS_RELATION_LEDGER = emptyRelationLedger(
  process.env["FOLIO_SCENARIO_RELATIONS_DEPTH"] === "full" ? "full" : "sampled",
);

const outputDir = process.env["FOLIO_SCENARIO_COVERAGE_DIR"];
if (outputDir) {
  process.on("exit", () => {
    const any = RELATIONS.some(
      (relation) => eligibleOf(PROCESS_RELATION_LEDGER.relations[relation]) > 0,
    );
    if (!any) return;
    mkdirSync(outputDir, { recursive: true });
    writeFileSync(
      path.join(outputDir, `relations-${process.pid}-${Date.now()}.json`),
      JSON.stringify(PROCESS_RELATION_LEDGER),
    );
  });
}
