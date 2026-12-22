#!/usr/bin/env bun

/**
 * Shrink-only guard for unproven wire checks.
 *
 * A sequenced operation's records are checked on the wire by tables of
 * checks. A table typed `ModelFields<T>` proves each field's model type to
 * its leaves; `boundedJson` and the untyped tables prove nothing, so a
 * malformed nested value passes the wire and fails later, when it is applied
 * or saved. This guard holds both counts per module against a committed
 * baseline: a change may not add either, and a change that removes some
 * lowers the baseline in the same commit, so the room cannot be spent again.
 *
 *   bun scripts/wire-check-baseline.ts                   report
 *   bun scripts/wire-check-baseline.ts --check           CI gate
 *   bun scripts/wire-check-baseline.ts --write-baseline  lower the baseline
 */

import { execFileSync } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import { z } from "zod";

import { UNNAMED_BASE } from "./lib/comparison-base";
import {
  WIRE_CHECK_FILES,
  type WireCheckCounts,
  wireCheckCounts,
} from "./lib/wire-check-count";

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const BASELINE_RELATIVE_PATH = "scripts/wire-check-baseline.json";
const WRITE_COMMAND = "bun scripts/wire-check-baseline.ts --write-baseline";

const countsSchema = z.strictObject({
  boundedJson: z.number().int().nonnegative(),
  untypedTables: z.number().int().nonnegative(),
});
const baselineSchema = z.record(z.enum(WIRE_CHECK_FILES), countsSchema);

const COUNT_NAMES = [
  "boundedJson",
  "untypedTables",
] as const satisfies readonly (keyof WireCheckCounts)[];

/** What each count names, for the failure message. */
const COUNT_LABELS = {
  boundedJson: "boundedJson fields",
  untypedTables: "tables not typed as ModelFields",
} as const satisfies Record<keyof WireCheckCounts, string>;

type Comparison = { readonly raised: string[]; readonly lowered: string[] };

type CountsByFile = Readonly<Record<string, WireCheckCounts | undefined>>;
type CompareWireChecksOptions = {
  baseline: CountsByFile;
  current: Readonly<Record<string, WireCheckCounts>>;
  mergeBase: CountsByFile;
};

export const compareWireChecks = ({
  baseline,
  current,
  mergeBase,
}: CompareWireChecksOptions): Comparison => {
  const raised: string[] = [];
  const lowered: string[] = [];
  for (const [file, counts] of Object.entries(current)) {
    const allowed = baseline[file];
    for (const name of COUNT_NAMES) {
      const recorded = allowed?.[name] ?? 0;
      const limit = Math.min(recorded, mergeBase[file]?.[name] ?? 0);
      const now = counts[name];
      const label = `${file}: ${COUNT_LABELS[name]}`;
      if (now > limit) raised.push(`${label} ${limit} -> ${now}`);
      else if (now < recorded) lowered.push(`${label} ${recorded} -> ${now}`);
    }
  }
  return { raised, lowered };
};

const git = (...args: string[]) =>
  execFileSync("git", args, { cwd: REPO_ROOT, encoding: "utf8" });

// Measure both trees with the same counter, including on the first rollout
// when the merge base has no committed baseline.
const measureBase = () => {
  const requested = process.env["TOOLCHAIN_BASE"];
  const ref =
    requested && requested !== UNNAMED_BASE ? requested : "origin/main";
  const base = git("merge-base", "HEAD", ref).trim();
  return measure((file) => git("show", `${base}:${file}`));
};

const measure = (
  read: (file: string) => string,
): Record<string, WireCheckCounts> =>
  Object.fromEntries(
    WIRE_CHECK_FILES.map((file) => [file, wireCheckCounts(file, read(file))]),
  );

const readBaseline = (): Record<string, WireCheckCounts | undefined> =>
  baselineSchema.parse(
    JSON.parse(
      readFileSync(path.join(REPO_ROOT, BASELINE_RELATIVE_PATH), "utf8"),
    ),
  );

if (import.meta.main) {
  const current = measure((file) =>
    readFileSync(path.join(REPO_ROOT, file), "utf8"),
  );
  if (
    process.argv.includes("--check") ||
    process.argv.includes("--write-baseline")
  ) {
    const { raised, lowered } = compareWireChecks({
      baseline: readBaseline(),
      current,
      mergeBase: measureBase(),
    });
    if (raised.length > 0) {
      console.error(
        `Unproven wire checks rose; type the table as ModelFields<T> with a check for each field:\n${raised
          .map((line) => `  ${line}`)
          .join("\n")}`,
      );
      process.exit(1);
    }
    if (process.argv.includes("--write-baseline")) {
      writeFileSync(
        path.join(REPO_ROOT, BASELINE_RELATIVE_PATH),
        `${JSON.stringify(current, null, 2)}\n`,
      );
      console.log(`Wrote ${BASELINE_RELATIVE_PATH}`);
      process.exit(0);
    }
    if (lowered.length > 0) {
      console.error(
        `Unproven wire checks fell; lower the baseline with \`${WRITE_COMMAND}\`:\n${lowered
          .map((line) => `  ${line}`)
          .join("\n")}`,
      );
      process.exit(1);
    }
  } else {
    for (const [file, counts] of Object.entries(current))
      console.log(
        `${file}: ${counts.boundedJson} boundedJson, ${counts.untypedTables} untyped tables`,
      );
  }
}
