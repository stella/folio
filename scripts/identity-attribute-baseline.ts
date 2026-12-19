#!/usr/bin/env bun

/**
 * Shrink-only guard for prefix-resolved reads of an identity-bearing attribute.
 *
 * `folio-identity-attributes/no-prefix-resolved-identity-read` says where such
 * a read belongs, but the repository predates the derived identity set and
 * still carries the reads the rule rejects. Turning it on repo-wide would only
 * produce a file of suppressions, so `bun run lint` leaves it off and this
 * guard holds the count per file against a committed baseline that may only go
 * down: new code cannot add one, and a file that loses its last prefix-resolved
 * read leaves the baseline for good.
 *
 * Modes:
 *   bun scripts/identity-attribute-baseline.ts                  report per file
 *   bun scripts/identity-attribute-baseline.ts --write-baseline regenerate baseline
 *   bun scripts/identity-attribute-baseline.ts --check          CI gate
 *   ... --check --files <path>...                               only these files
 */

import { existsSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";

import { lintBaselineCounts } from "./lib/lint-baseline";

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const BASELINE_PATH = path.join(
  REPO_ROOT,
  "scripts/identity-attribute-baseline.json",
);
const BASELINE_RELATIVE_PATH = "scripts/identity-attribute-baseline.json";
const WRITE_COMMAND =
  "bun scripts/identity-attribute-baseline.ts --write-baseline";

const total = (counts: Record<string, number>): number =>
  Object.values(counts).reduce((sum, count) => sum + count, 0);

const modeFromArgv = (): "check" | "report" | "write" => {
  if (process.argv.includes("--write-baseline")) {
    return "write";
  }
  return process.argv.includes("--check") ? "check" : "report";
};

const mode = modeFromArgv();

/**
 * `--files <path>...` checks only these repository files against their own
 * baseline entries, for a run over the files a change touches. A listed file
 * that no longer exists holds none.
 */
const scopeFromArgv = (): readonly string[] | undefined => {
  const index = process.argv.indexOf("--files");
  if (index === -1) {
    return undefined;
  }
  return process.argv
    .slice(index + 1)
    .map((file) => file.replaceAll("\\", "/"));
};

const scope = scopeFromArgv();

if (scope !== undefined && mode === "write") {
  console.error("--files checks part of the baseline; it cannot write it.");
  process.exit(2);
}

const LINTED_SOURCE = /\.(?:[cm]?[jt]sx?)$/u;

const lintTargets =
  scope === undefined
    ? ["packages"]
    : scope.filter(
        (file) =>
          file.startsWith("packages/") &&
          LINTED_SOURCE.test(file) &&
          existsSync(path.join(REPO_ROOT, file)),
      );

const current =
  lintTargets.length === 0
    ? {}
    : lintBaselineCounts("identity-attributes", lintTargets);

if (mode === "write") {
  writeFileSync(BASELINE_PATH, `${JSON.stringify(current, null, 2)}\n`);
  console.log(
    `Wrote ${total(current)} prefix-resolved identity reads across ${Object.keys(current).length} files to ${BASELINE_RELATIVE_PATH}`,
  );
  process.exit(0);
}

if (mode === "report") {
  for (const [file, count] of Object.entries(current)) {
    console.log(`${count}\t${file}`);
  }
  console.log(
    `\n${total(current)} prefix-resolved identity reads across ${Object.keys(current).length} files`,
  );
  process.exit(0);
}

const fullBaseline = JSON.parse(readFileSync(BASELINE_PATH, "utf8")) as Record<
  string,
  number
>;
const baseline =
  scope === undefined
    ? fullBaseline
    : Object.fromEntries(
        Object.entries(fullBaseline).filter(([file]) => scope.includes(file)),
      );
const failures: string[] = [];

for (const [file, count] of Object.entries(current)) {
  const allowed = baseline[file];
  if (allowed === undefined) {
    failures.push(
      `${file}: ${count} new prefix-resolved identity read(s) in a clean file`,
    );
    continue;
  }
  if (count > allowed) {
    failures.push(
      `${file}: prefix-resolved identity reads rose from ${allowed} to ${count}`,
    );
  }
}

if (failures.length > 0) {
  console.error("Prefix-resolved identity reads increased:");
  for (const failure of failures) {
    console.error(`  ${failure}`);
  }
  console.error(
    "\nResolve the attribute with `getAttributeByNamespaceUri`, or, if you removed reads " +
      `elsewhere, regenerate the baseline with \`${WRITE_COMMAND}\`.`,
  );
  process.exit(1);
}

const removed = total(baseline) - total(current);
if (removed > 0) {
  console.error(
    `Prefix-resolved identity reads dropped by ${removed}. ` +
      `Lock the win in with \`${WRITE_COMMAND}\`.`,
  );
  process.exit(1);
}

console.log(
  `Identity-attribute guard: ${total(current)} prefix-resolved reads across ${Object.keys(current).length} files, none added.`,
);
