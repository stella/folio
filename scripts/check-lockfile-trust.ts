#!/usr/bin/env bun
// CI gate: each bun.lock records the `trustedDependencies` its package.json
// declares.
//
// An empty list is the repository's stance that no dependency may run an
// install script. Some lockfile writers (Dependabot's among them) omit an
// empty list, and Bun then falls back to its built-in trusted packages, so
// the lock no longer states the policy the manifest does. Only an omitted
// empty list is safe to restore without reviewing a changed policy.

import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { isDeepStrictEqual } from "node:util";

export type LockTrust = { trustedDependencies?: unknown };

/** Where a manifest and its lock live, relative to the repository root. */
export const LOCK_PROJECTS = [".", "plugins/vscode"] as const;

const canonical = (value: unknown): string =>
  JSON.stringify(Array.isArray(value) ? [...value].toSorted() : value);

const missingEmptyList = (manifest: LockTrust, lock: LockTrust) =>
  Array.isArray(manifest.trustedDependencies) &&
  manifest.trustedDependencies.length === 0 &&
  !Object.hasOwn(lock, "trustedDependencies");

/** Preserve the dependency graph and Bun's original JSONC formatting. */
export const restoreEmptyTrust = (
  manifest: LockTrust,
  source: string,
): string => {
  const lock: LockTrust = Bun.JSONC.parse(source);
  if (!missingEmptyList(manifest, lock)) return source;
  const repaired = source.replace(
    /(\r?\n)(?=  "(?:patchedDependencies|overrides|packages)": \{)/,
    '$1  "trustedDependencies": [],$1',
  );
  if (
    !isDeepStrictEqual(Bun.JSONC.parse(repaired), {
      ...lock,
      trustedDependencies: [],
    })
  ) {
    throw new TypeError(
      "Cannot restore an empty trust list in this lockfile format.",
    );
  }
  return repaired;
};

/** Why a lock does not record its manifest's trusted dependencies, or nothing. */
export const trustViolation = (
  project: string,
  manifest: LockTrust,
  lock: LockTrust,
): string | undefined => {
  if (
    canonical(manifest.trustedDependencies) ===
    canonical(lock.trustedDependencies)
  )
    return undefined;
  const action = missingEmptyList(manifest, lock)
    ? "Run `bun scripts/check-lockfile-trust.ts --write` and commit the lockfile."
    : "Review the trust policy and update the lockfile with the pinned Bun.";
  return `${join(project, "bun.lock")} records trustedDependencies ${canonical(lock.trustedDependencies)} but ${join(project, "package.json")} declares ${canonical(manifest.trustedDependencies)}. ${action}`;
};

if (import.meta.main) {
  const args = process.argv.slice(2);
  if (args.length > 1 || (args.length === 1 && args[0] !== "--write")) {
    throw new TypeError("Usage: bun scripts/check-lockfile-trust.ts [--write]");
  }
  const root = join(import.meta.dir, "..");
  const repairs = new Map<string, string>();
  const violations = LOCK_PROJECTS.flatMap((project) => {
    const manifest: LockTrust = JSON.parse(
      readFileSync(join(root, project, "package.json"), "utf8"),
    );
    const path = join(root, project, "bun.lock");
    const source = readFileSync(path, "utf8");
    const text =
      args[0] === "--write" ? restoreEmptyTrust(manifest, source) : source;
    if (text !== source) repairs.set(path, text);
    const violation = trustViolation(project, manifest, Bun.JSONC.parse(text));
    return violation === undefined ? [] : [violation];
  });
  if (violations.length > 0) {
    console.error(violations.join("\n"));
    process.exit(1);
  }
  for (const [path, text] of repairs) writeFileSync(path, text);
}
