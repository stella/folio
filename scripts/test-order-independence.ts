#!/usr/bin/env bun
/**
 * Run a directory's test files in one process twice, in path order and in
 * reverse, and fail when any test ends differently. A test whose outcome
 * follows the files that ran before it shares process state with them: a
 * module mock, a global, a cache. Usage:
 *
 *   bun scripts/test-order-independence.ts packages/docx-core/src/ops/sequencing
 */
import { panic } from "better-result";
import { existsSync, mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const TEST_FILE = /\.test\.[cm]?tsx?$/u;
const OUTCOMES = { PASS: "pass", FAIL: "fail", SKIP: "skip" } as const;

type Outcome = (typeof OUTCOMES)[keyof typeof OUTCOMES];

const ENTITIES = new Map([
  ["amp", "&"],
  ["apos", "'"],
  ["gt", ">"],
  ["lt", "<"],
  ["quot", '"'],
]);

const decodeXml = (value: string): string =>
  value.replaceAll(
    /&(#\d+|[a-z]+);/gu,
    (entity: string, name: string) =>
      (name.startsWith("#")
        ? String.fromCodePoint(Number(name.slice(1)))
        : ENTITIES.get(name)) ?? entity,
  );

const attribute = (tag: string, name: string): string =>
  decodeXml(new RegExp(`\\s${name}="([^"]*)"`, "u").exec(tag)?.[1] ?? "");

const outcomeOf = (body: string): Outcome => {
  if (body.includes("<failure") || body.includes("<error"))
    return OUTCOMES.FAIL;
  if (body.includes("<skipped")) return OUTCOMES.SKIP;
  return OUTCOMES.PASS;
};

/** Each test of a `bun test` JUnit report, by file, line and title, with how it ended. */
export const junitOutcomes = (xml: string): Map<string, Outcome> => {
  const outcomes = new Map<string, Outcome>();
  for (const match of xml.matchAll(
    /<testcase\b([^>]*?)(\/>|>([\s\S]*?)<\/testcase>)/gu,
  )) {
    const tag = match[1] ?? "";
    const key = [
      `${attribute(tag, "file")}:${attribute(tag, "line")}`,
      attribute(tag, "classname"),
      attribute(tag, "name"),
    ]
      .filter((part) => part !== "")
      .join(" > ");
    outcomes.set(key, outcomeOf(match[3] ?? ""));
  }
  return outcomes;
};

type OrderDifferencesOptions = {
  forward: ReadonlyMap<string, Outcome>;
  reverse: ReadonlyMap<string, Outcome>;
};

/** The tests that end differently, or run in one order only. */
export const orderDifferences = ({
  forward,
  reverse,
}: OrderDifferencesOptions): string[] =>
  [...new Set([...forward.keys(), ...reverse.keys()])]
    .filter((key) => forward.get(key) !== reverse.get(key))
    .toSorted()
    .map(
      (key) =>
        `${key}: ${forward.get(key) ?? "absent"} in path order, ${reverse.get(key) ?? "absent"} in reverse`,
    );

const packageRoot = (directory: string): string => {
  let current = directory;
  while (!existsSync(path.join(current, "package.json"))) {
    const parent = path.dirname(current);
    if (parent === current) panic(`No package.json above ${directory}`);
    current = parent;
  }
  return current;
};

const testFiles = (directory: string): string[] => {
  const listed = Bun.spawnSync(
    [
      "git",
      "ls-files",
      "-z",
      "--cached",
      "--others",
      "--exclude-standard",
      "--",
      directory,
    ],
    { cwd: REPO_ROOT },
  );
  if (listed.exitCode !== 0) panic(`git ls-files ${directory} failed`);
  return listed.stdout
    .toString()
    .split("\0")
    .filter((file) => TEST_FILE.test(file))
    .filter((file) => existsSync(path.join(REPO_ROOT, file)))
    .toSorted();
};

type RunOptions = { cwd: string; files: readonly string[]; report: string };
type RunResult = { outcomes: Map<string, Outcome>; exitCode: number | null };

const run = ({ cwd, files, report }: RunOptions): RunResult => {
  const { exitCode } = Bun.spawnSync(
    [
      process.execPath,
      "test",
      "--reporter=junit",
      `--reporter-outfile=${report}`,
      ...files.map(
        (file) => `./${path.relative(cwd, path.join(REPO_ROOT, file))}`,
      ),
    ],
    { cwd, stdout: "inherit", stderr: "inherit" },
  );
  if (!existsSync(report)) panic(`bun test wrote no report to ${report}`);
  const outcomes = junitOutcomes(readFileSync(report, "utf8"));
  if (outcomes.size === 0) panic(`No tests ran from ${cwd}`);
  return { outcomes, exitCode };
};

if (import.meta.main) {
  const [target] = process.argv.slice(2);
  if (target === undefined)
    panic("Usage: bun scripts/test-order-independence.ts <directory>");
  const directory = path.resolve(REPO_ROOT, target);
  const files = testFiles(path.relative(REPO_ROOT, directory));
  if (files.length < 2) panic(`Fewer than two test files in ${target}`);
  const cwd = packageRoot(directory);
  const reports = mkdtempSync(path.join(tmpdir(), "test-order-"));
  const [forward, reverse] = (() => {
    try {
      return [
        run({ cwd, files, report: path.join(reports, "forward.xml") }),
        run({
          cwd,
          files: files.toReversed(),
          report: path.join(reports, "reverse.xml"),
        }),
      ];
    } finally {
      rmSync(reports, { recursive: true, force: true });
    }
  })();
  const differences = orderDifferences({
    forward: forward.outcomes,
    reverse: reverse.outcomes,
  });
  if (differences.length > 0) {
    console.error(
      `${String(differences.length)} tests end differently by file order:\n${differences.join("\n")}`,
    );
    process.exit(1);
  }
  // Same outcomes, but a failing test or a file that failed to load still
  // fails the check.
  if (forward.exitCode !== 0 || reverse.exitCode !== 0) {
    console.error("bun test failed in both orders.");
    process.exit(1);
  }
  console.log(
    `${String(forward.outcomes.size)} tests in ${String(files.length)} files end the same in both orders.`,
  );
}
