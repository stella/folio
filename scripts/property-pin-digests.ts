#!/usr/bin/env bun
/**
 * Counterexample digests for test/property-seeds/.
 *
 *   bun scripts/property-pin-digests.ts audit
 *   bun scripts/property-pin-digests.ts apply <digests.jsonl>
 *
 * `audit` counts the pins with and without a digest and the pins without a
 * path, and fails when a pin with a path has no digest. `apply` writes the
 * digests a recording run reached (`PROPERTY_PIN_DIGESTS`, see
 * test/property-testing.ts) into the registry, and gives every pin without a
 * path a removal note: such a pin replays a whole run, not one case.
 */
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";

import type { PinnedSeed } from "../test/property-testing";
import {
  parseSeedTitles,
  PROPERTY_SEEDS_FILE,
  testFileForSeedFile,
} from "../test/seed-registry";

const ROOT = path.resolve(import.meta.dir, "..");

export const PATHLESS_REMOVAL =
  "No counterexample path was recorded, so this pin replays its seed's whole run and has no case to digest: re-record it from a failing run (seed, path and digest) or remove it.";

type Registry = Record<string, readonly PinnedSeed[]>;
export type RecordedDigest = {
  key: string;
  seed: number;
  path: string;
  digest: string;
};

const pinKey = (key: string, seed: number, pinPath: string): string =>
  JSON.stringify([key, seed, pinPath]);

/** Recorded digests by pin; a pin that reached two cases is left out. */
export const parseRecordedDigests = (
  jsonl: string,
): { digests: Map<string, string>; conflicts: string[] } => {
  const digests = new Map<string, string>();
  const conflicts = new Set<string>();
  for (const line of jsonl.split("\n")) {
    if (line.trim() === "") continue;
    const value = JSON.parse(line) as Partial<RecordedDigest>;
    if (
      typeof value.key !== "string" ||
      typeof value.seed !== "number" ||
      typeof value.path !== "string" ||
      typeof value.digest !== "string" ||
      !/^[0-9a-f]{8}$/u.test(value.digest)
    )
      throw new Error(`Invalid recorded digest line: ${line}`);
    const id = pinKey(value.key, value.seed, value.path);
    const known = digests.get(id);
    if (known !== undefined && known !== value.digest) conflicts.add(id);
    digests.set(id, value.digest);
  }
  for (const id of conflicts) digests.delete(id);
  return { digests, conflicts: [...conflicts] };
};

/** A pin with its fields in the registry's order. */
const ordered = (pin: PinnedSeed): PinnedSeed => ({
  seed: pin.seed,
  ...(pin.path === undefined ? {} : { path: pin.path }),
  ...(pin.digest === undefined ? {} : { digest: pin.digest }),
  ...(pin.counterexample === undefined
    ? {}
    : { counterexample: pin.counterexample }),
  ...(pin.removal === undefined ? {} : { removal: pin.removal }),
  note: pin.note,
  date: pin.date,
  ...(pin.expectedFailure === undefined
    ? {}
    : { expectedFailure: pin.expectedFailure }),
});

const hasPath = (pin: PinnedSeed): boolean =>
  pin.path !== undefined && pin.path !== "";

/** `titles` (one registry file) with recorded digests and removal notes applied. */
export const applyDigests = (
  testFile: string,
  titles: Registry,
  digests: ReadonlyMap<string, string>,
): { titles: Registry; changed: number } => {
  let changed = 0;
  const next = Object.fromEntries(
    Object.entries(titles).map(([title, pins]) => [
      title,
      pins.map((pin) => {
        if (!hasPath(pin)) {
          if (pin.removal !== undefined) return ordered(pin);
          changed += 1;
          return ordered({ ...pin, removal: PATHLESS_REMOVAL });
        }
        const digest = digests.get(
          pinKey(`${testFile}::${title}`, pin.seed, pin.path ?? ""),
        );
        if (digest === undefined || digest === pin.digest) return ordered(pin);
        changed += 1;
        return ordered({ ...pin, digest });
      }),
    ]),
  );
  return { titles: next, changed };
};

export type Audit = {
  pins: number;
  digested: number;
  undigested: string[];
  pathless: number;
  pathlessWithoutRemoval: string[];
};

export const auditRegistry = (files: Record<string, Registry>): Audit => {
  const audit: Audit = {
    pins: 0,
    digested: 0,
    undigested: [],
    pathless: 0,
    pathlessWithoutRemoval: [],
  };
  for (const [testFile, titles] of Object.entries(files)) {
    for (const [title, pins] of Object.entries(titles)) {
      for (const pin of pins) {
        audit.pins += 1;
        const where = `${testFile}::${title} seed ${String(pin.seed)}`;
        if (!hasPath(pin)) {
          audit.pathless += 1;
          if (pin.removal === undefined)
            audit.pathlessWithoutRemoval.push(where);
        } else if (pin.digest === undefined) {
          audit.undigested.push(`${where} path ${String(pin.path)}`);
        } else {
          audit.digested += 1;
        }
      }
    }
  }
  return audit;
};

const registryFiles = (root: string): string[] =>
  readdirSync(path.join(root, PROPERTY_SEEDS_FILE))
    .filter((name) => name.endsWith(".json"))
    .toSorted()
    .map((name) => `${PROPERTY_SEEDS_FILE}/${name}`);

const readFiles = (root: string): Record<string, Registry> =>
  Object.fromEntries(
    registryFiles(root).map((file) => [
      testFileForSeedFile(file),
      parseSeedTitles(readFileSync(path.join(root, file), "utf8"), file),
    ]),
  );

const main = (): void => {
  const [command, input] = process.argv.slice(2);
  if (command === "audit") {
    const audit = auditRegistry(readFiles(ROOT));
    console.log(
      `${audit.pins} pins: ${audit.digested} with a digest, ${audit.undigested.length} with a path but no digest, ${audit.pathless} without a path (${audit.pathlessWithoutRemoval.length} without a removal note).`,
    );
    for (const line of [...audit.undigested, ...audit.pathlessWithoutRemoval])
      console.log(`  ${line}`);
    if (audit.undigested.length > 0 || audit.pathlessWithoutRemoval.length > 0)
      process.exitCode = 1;
    return;
  }
  if (command === "apply" && input !== undefined) {
    const { digests, conflicts } = parseRecordedDigests(
      readFileSync(input, "utf8"),
    );
    for (const conflict of conflicts)
      console.log(`Reached two cases, left as is: ${conflict}`);
    let changed = 0;
    for (const file of registryFiles(ROOT)) {
      const testFile = testFileForSeedFile(file);
      const absolute = path.join(ROOT, file);
      const titles = parseSeedTitles(readFileSync(absolute, "utf8"), file);
      const result = applyDigests(testFile, titles, digests);
      if (result.changed === 0) continue;
      changed += result.changed;
      writeFileSync(absolute, `${JSON.stringify(result.titles, null, 2)}\n`);
    }
    console.log(`Updated ${changed} pins.`);
    return;
  }
  throw new Error(
    "Usage: bun scripts/property-pin-digests.ts audit | apply <digests.jsonl>",
  );
};

if (import.meta.main) main();
