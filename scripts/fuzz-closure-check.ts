#!/usr/bin/env bun
/**
 * What a pull request must carry to close a fuzz-failure issue.
 *
 *   bun scripts/fuzz-closure-check.ts --pr <number> [--fresh 10] [--plan-only]
 *
 * For every fuzz-failure issue the pull request closes (`Fixes #N`, `Closes #N`,
 * `Resolves #N`), it must store the minimized counterexample by value with its
 * digest, and the property must pass fresh seeds:
 *
 * - a pin it adds to test/property-seeds/ whose note names `#N` and that has a
 *   path, a `digest` and its `counterexample` by value (the digest must be the
 *   counterexample's), after which the pin's test runs under `--fresh`
 *   seeds derived from the head commit (each run replays the pin first); or
 * - a minimized consumer flow it adds under test/consumer-scenarios/flows/
 *   whose `title` names `#N`, which must replay; its digest is printed.
 *
 * A family issue lists several fingerprints: the evidence must cover each one
 * an earlier fix has not, a pin or flow whose note or title names it or a pin
 * that replays one of its seeds.
 *
 * Nothing else counts as a fix: a pull request without such evidence fails.
 */
import { $ } from "bun";
import { createHash } from "node:crypto";
import { existsSync, readFileSync } from "node:fs";
import path from "node:path";

import { hash32 } from "../test/commit-seed";
import { consumerFlowReplay } from "../test/consumer-scenarios/support/replay-inputs";
import type { PinnedSeed } from "../test/property-testing";
import { formatReplayCommand } from "../test/replay-command";
import { parseSeedTitles, testFileForSeedFile } from "../test/seed-registry";
import { LABEL } from "./fuzz-failure-issues";
import {
  type ClassState,
  listedFingerprints,
  stateOfIssue,
} from "./fuzz-issue-classes";
import { gh } from "./lib/gh";

const ROOT = path.resolve(import.meta.dir, "..");
const SEEDS_DIR = "test/property-seeds/";
const FLOWS_DIR = "test/consumer-scenarios/flows/";
export const DEFAULT_FRESH_SEEDS = 10;

/** The issues a pull request body closes. */
export const closedIssues = (body: string): number[] => [
  ...new Set(
    [
      ...body.matchAll(
        /\b(?:close[sd]?|fix(?:e[sd])?|resolve[sd]?)\b:?\s+(?:[\w.-]+\/[\w.-]+)?#(\d+)\b/giu,
      ),
    ].map(([, number]) => Number(number)),
  ),
];

const mentions = (text: string | undefined, issue: number): boolean =>
  text !== undefined && new RegExp(`#${issue}(?!\\d)`, "u").test(text);

/** The digest a pin records for its counterexample, as test/replay-command.ts computes it. */
export const digestOfStringified = (stringified: string): string =>
  (hash32(stringified) >>> 0).toString(16).padStart(8, "0");

export type PinEvidence = {
  kind: "pin";
  issue: number;
  testFile: string;
  property: string;
  pin: PinnedSeed;
};
export type FlowEvidence = {
  kind: "flow";
  issue: number;
  file: string;
  title: string;
  digest: string;
};
export type Evidence = PinEvidence | FlowEvidence;

export type ChangedFiles = {
  /** Registry files the pull request changed: before (null when added) and after. */
  seeds: { file: string; before: string | null; after: string }[];
  /** Flow files the pull request added, with their contents. */
  flows: { file: string; contents: string }[];
};

const pinIdentity = (pin: PinnedSeed): string =>
  JSON.stringify([pin.seed, pin.path ?? ""]);

/** The evidence a pull request carries for `issue`, and why each candidate falls short. */
export const evidenceFor = (
  issue: number,
  changed: ChangedFiles,
): { evidence: Evidence[]; problems: string[] } => {
  const evidence: Evidence[] = [];
  const problems: string[] = [];
  for (const { file, before, after } of changed.seeds) {
    const testFile = testFileForSeedFile(file);
    const previous =
      before === null ? {} : parseSeedTitles(before, `${file} (base)`);
    const titles = parseSeedTitles(after, file);
    for (const [property, pins] of Object.entries(titles)) {
      const known = new Set((previous[property] ?? []).map(pinIdentity));
      for (const pin of pins) {
        if (known.has(pinIdentity(pin)) || !mentions(pin.note, issue)) continue;
        const where = `${file} "${property}" seed ${String(pin.seed)}`;
        if (pin.path === undefined || pin.path === "")
          problems.push(
            `${where}: a pin for #${issue} needs the path of its counterexample`,
          );
        else if (pin.digest === undefined || pin.counterexample === undefined)
          problems.push(
            `${where}: a pin for #${issue} needs its digest and its counterexample by value`,
          );
        else if (digestOfStringified(pin.counterexample) !== pin.digest)
          problems.push(
            `${where}: digest ${pin.digest} is not its counterexample's (${digestOfStringified(pin.counterexample)})`,
          );
        else evidence.push({ kind: "pin", issue, testFile, property, pin });
      }
    }
  }
  for (const { file, contents } of changed.flows) {
    let flow: unknown;
    try {
      flow = JSON.parse(contents);
    } catch {
      problems.push(`${file}: not JSON`);
      continue;
    }
    const title =
      typeof flow === "object" && flow !== null
        ? (flow as { title?: unknown }).title
        : undefined;
    if (typeof title !== "string" || !mentions(title, issue)) continue;
    evidence.push({
      kind: "flow",
      issue,
      file,
      title,
      digest: createHash("sha256")
        .update(JSON.stringify(flow))
        .digest("hex")
        .slice(0, 16),
    });
  }
  return { evidence, problems };
};

const names = (text: string, fingerprint: string): boolean =>
  new RegExp(`(?<![0-9a-f])${fingerprint}(?![0-9a-f])`, "u").test(text);

/**
 * The fingerprints of a family issue that `evidence` leaves uncovered. Each
 * one an earlier fix has not closed needs a pin or flow naming it, or a pin
 * replaying one of its seeds.
 */
export const uncoveredFingerprints = (
  state: Pick<ClassState, "seeds" | "signatures" | "fixed">,
  evidence: readonly Evidence[],
): string[] => {
  const fixed = new Set(state.fixed);
  return listedFingerprints(state).filter((fingerprint) => {
    if (fixed.has(fingerprint)) return false;
    const seeds = new Set(
      state.seeds
        .filter((row) => row.fingerprint === fingerprint)
        .map(({ seed }) => seed),
    );
    return !evidence.some((item) =>
      item.kind === "pin"
        ? names(item.pin.note, fingerprint) || seeds.has(item.pin.seed)
        : names(item.title, fingerprint),
    );
  });
};

/** Fresh seeds for a closure: from the head commit and the issue, never a pinned one. */
export const freshSeeds = (
  head: string,
  issue: number,
  count: number,
): number[] =>
  Array.from(
    { length: count },
    (_, index) => hash32(`${head}:${issue}:${index}`) | 0,
  );

const packageOf = (testFile: string): { dir: string; file: string } => {
  const match = /^(packages\/[^/]+)\/(.+)$/u.exec(testFile);
  return match === null
    ? { dir: "", file: testFile }
    : { dir: match[1] ?? "", file: match[2] ?? testFile };
};

const propertyKey = ({ testFile, property }: PinEvidence): string =>
  `${testFile}::${property}`;

/** Read each pinned source once. An unrecognized test registration uses the whole file. */
export const closureTargets = async (
  evidence: readonly Evidence[],
  readSource = (file: string) => readFileSync(path.join(ROOT, file), "utf8"),
): Promise<ReadonlyMap<string, string>> => {
  const pins = evidence.filter((item) => item.kind === "pin");
  const targets = new Map<string, string>();
  if (pins.length === 0) return targets;
  const { closePropertyDriverAnalysis, propertyDriverAnalyses } =
    await import("../test/property-driver-ids");
  const { titlePattern } = await import("../test/property-testing");
  const inputs = [...new Set(pins.map(({ testFile }) => testFile))].map(
    (file) => ({
      file,
      text: readSource(file),
    }),
  );
  try {
    const analyses = await propertyDriverAnalyses(inputs);
    const callsByFile = new Map(
      inputs.map(({ file }, index) => [file, analyses.at(index)?.calls]),
    );
    for (const item of pins) {
      const key = propertyKey(item);
      const matches = callsByFile
        .get(item.testFile)
        ?.filter(
          ({ id, argumentCount }) =>
            id === item.property && argumentCount === 2,
        );
      const driver = matches?.length === 1 ? matches.at(0) : undefined;
      // A fixed-seed companion relies on the file's generated properties to
      // exercise the fresh seeds, as it does in an unfiltered file run.
      if (driver?.driver !== "assertPinnedProperty" && driver?.testTitle)
        targets.set(key, `${titlePattern(driver.testTitle)}$`);
    }
    return targets;
  } finally {
    await closePropertyDriverAnalysis();
  }
};

const fileKey = ({ issue, testFile }: PinEvidence): string =>
  `${issue}\0${testFile}`;

/** The commands that prove a closure: fresh runs of pinned tests and flow replays. */
export const closureCommands = (
  evidence: readonly Evidence[],
  head: string,
  fresh: number,
  targets: ReadonlyMap<string, string>,
): string[] => {
  const commands: string[] = [];
  const planned = new Set<string>();
  // One whole-file run already covers every property claimed in that file.
  const wholeFiles = new Set(
    evidence.flatMap((item) =>
      item.kind === "pin" && !targets.has(propertyKey(item))
        ? [fileKey(item)]
        : [],
    ),
  );
  for (const item of evidence) {
    if (item.kind === "flow") {
      commands.push(consumerFlowReplay({ flow: item.file }));
      continue;
    }
    const key = fileKey(item);
    const pattern = wholeFiles.has(key)
      ? undefined
      : targets.get(propertyKey(item));
    const run = JSON.stringify([key, pattern]);
    if (planned.has(run)) continue;
    planned.add(run);
    const { dir, file } = packageOf(item.testFile);
    for (const seed of freshSeeds(head, item.issue, fresh))
      commands.push(
        formatReplayCommand({
          dir,
          file,
          ...(pattern === undefined ? {} : { pattern }),
          seed,
          path: null,
          factor: 1,
        }),
      );
  }
  return commands;
};

type PullRequest = {
  body: string;
  head: string;
  base: string;
  files: { filename: string; status: string }[];
};

const readPullRequest = async (number: number): Promise<PullRequest> => {
  const pull = JSON.parse(
    await gh(["api", `repos/{owner}/{repo}/pulls/${number}`]),
  ) as { body: string | null; head: { sha: string }; base: { sha: string } };
  const files = (
    await gh([
      "api",
      "--paginate",
      `repos/{owner}/{repo}/pulls/${number}/files?per_page=100`,
      "--jq",
      ".[] | {filename, status}",
    ])
  )
    .split("\n")
    .filter((line) => line.trim() !== "")
    .map((line) => JSON.parse(line) as { filename: string; status: string });
  return {
    body: pull.body ?? "",
    head: pull.head.sha,
    base: pull.base.sha,
    files,
  };
};

type ClaimedIssue = { number: number; state: ClassState | null };

/** The fuzz-failure issue `number` with its class state, or null for another issue. */
const readFuzzIssue = async (number: number): Promise<ClaimedIssue | null> => {
  const issue = JSON.parse(
    await gh([
      "api",
      `repos/{owner}/{repo}/issues/${number}`,
      "--jq",
      "{body, labels: [.labels[].name]}",
    ]),
  ) as { body: string | null; labels: string[] };
  if (!issue.labels.includes(LABEL.name)) return null;
  return { number, state: stateOfIssue({ number, body: issue.body }) };
};

const fileAt = async (
  revision: string,
  file: string,
): Promise<string | null> => {
  const result = await $`git show ${`${revision}:${file}`}`.quiet().nothrow();
  return result.exitCode === 0 ? result.stdout.toString() : null;
};

const main = async (): Promise<void> => {
  const args = process.argv.slice(2);
  const value = (name: string): string | undefined => {
    const index = args.indexOf(name);
    return index < 0 ? undefined : args[index + 1];
  };
  const number = Number(value("--pr"));
  if (!Number.isSafeInteger(number) || number <= 0)
    throw new Error(
      "Usage: bun scripts/fuzz-closure-check.ts --pr <number> [--fresh 10] [--plan-only]",
    );
  const fresh = Number(value("--fresh") ?? DEFAULT_FRESH_SEEDS);
  const pull = await readPullRequest(number);
  const claimed: ClaimedIssue[] = [];
  for (const closed of closedIssues(pull.body)) {
    const issue = await readFuzzIssue(closed);
    if (issue !== null) claimed.push(issue);
  }
  if (claimed.length === 0) {
    console.log("This pull request closes no fuzz-failure issue.");
    return;
  }
  const changed: ChangedFiles = { seeds: [], flows: [] };
  for (const { filename, status } of pull.files) {
    if (status === "removed") continue;
    const after = existsSync(path.join(ROOT, filename))
      ? readFileSync(path.join(ROOT, filename), "utf8")
      : await fileAt(pull.head, filename);
    if (after === null) continue;
    if (filename.startsWith(SEEDS_DIR) && filename.endsWith(".json"))
      changed.seeds.push({
        file: filename,
        before: status === "added" ? null : await fileAt(pull.base, filename),
        after,
      });
    else if (
      filename.startsWith(FLOWS_DIR) &&
      filename.endsWith(".json") &&
      status === "added"
    )
      changed.flows.push({ file: filename, contents: after });
  }
  let failed = false;
  const evidence: Evidence[] = [];
  for (const { number: issue, state } of claimed) {
    const found = evidenceFor(issue, changed);
    for (const problem of found.problems) console.log(`#${issue}: ${problem}`);
    if (found.evidence.length === 0) {
      failed = true;
      console.log(
        `::error::#${issue} is a ${LABEL.name} issue: closing it needs a pin whose note names #${issue}, with its path, digest and counterexample by value, or a minimized flow whose title names #${issue} (see scripts/fuzz-closure-check.ts).`,
      );
    }
    for (const item of found.evidence)
      console.log(
        item.kind === "pin"
          ? `#${issue}: pin ${item.testFile} "${item.property}" seed ${String(item.pin.seed)} path ${String(item.pin.path)} digest ${String(item.pin.digest)}`
          : `#${issue}: flow ${item.file} digest ${item.digest}`,
      );
    const uncovered =
      state === null || found.evidence.length === 0
        ? []
        : uncoveredFingerprints(state, found.evidence);
    if (uncovered.length > 0) {
      failed = true;
      console.log(
        `::error::#${issue} lists ${uncovered.length} fingerprints no evidence here covers: ${uncovered.join(", ")}. Add a pin or flow naming each, or a pin replaying one of its seeds (see scripts/fuzz-closure-check.ts).`,
      );
    }
    evidence.push(...found.evidence);
  }
  if (failed) {
    process.exitCode = 1;
    return;
  }
  const targets = await closureTargets(evidence);
  const commands = closureCommands(evidence, pull.head, fresh, targets);
  if (args.includes("--plan-only")) {
    for (const command of commands) console.log(command);
    return;
  }
  for (const command of commands) {
    console.log(`→ ${command}`);
    const result = await $`sh -c ${command}`.cwd(ROOT).nothrow();
    if (result.exitCode !== 0) {
      console.log(`::error::${command} failed`);
      process.exitCode = 1;
      return;
    }
  }
  console.log(
    `Closure evidence holds for ${claimed.map(({ number: issue }) => `#${issue}`).join(", ")}.`,
  );
};

if (import.meta.main) await main();
