import { expect, setDefaultTimeout, test } from "bun:test";
import { spawnSync } from "node:child_process";
import path from "node:path";

import baseline from "../.oxlint-plugins/folio-shared-id-space.baseline.json";
import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";
import { resolveComparisonBase } from "./lib/comparison-base";

setDefaultTimeout(subprocessTestTimeout(3));
const REPO_ROOT = path.resolve(import.meta.dir, "..");
const MARKER = "folio-shared-id-space(no-process-mint)";
const BASELINE_PATH = ".oxlint-plugins/folio-shared-id-space.baseline.json";

const lintFixture = (fixture: string): number => {
  const result = runLintFixtures(
    path.join("test/__fixtures__/shared-id-space", fixture),
  );
  const output = `${result.stdout}${result.stderr}`;
  expect(output).not.toContain("Failed to load");
  expect(output).not.toContain("Failed to parse");
  return output.split(MARKER).length - 1;
};

test("a process-wide mint or module-scope allocator is reported, a document's own is not", () => {
  expect(
    lintFixture("invalid/packages/core/src/prosemirror/processMints.ts"),
  ).toBe(4);
  expect(
    lintFixture("valid/packages/core/src/prosemirror/documentIds.ts"),
  ).toBe(0);
});

test.each([
  "aliasedFactory.ts",
  "namespaceFactory.ts",
  "lazyBeforeBinding.ts",
  "memberBinding.ts",
])(
  "an allocator at module scope is reported however it is reached: %s",
  (fixture) => {
    expect(
      lintFixture(`invalid/packages/core/src/prosemirror/${fixture}`),
    ).toBe(1);
  },
);

type Allowance = Readonly<Record<string, number>>;

/** The files whose allowance is new or larger than the base's. */
const grownAllowances = (current: Allowance, base: Allowance): string[] =>
  Object.entries(current)
    .filter(([file, count]) => count > (base[file] ?? 0))
    .map(([file]) => file);

test("the process mint allowance never grows past the base's", () => {
  const baseSha = resolveComparisonBase({
    root: REPO_ROOT,
    requested: process.env["TOOLCHAIN_BASE"],
  });
  const listed = spawnSync(
    "git",
    ["ls-tree", "--name-only", baseSha, "--", BASELINE_PATH],
    { cwd: REPO_ROOT, encoding: "utf8" },
  );
  expect(listed.status).toBe(0);
  // The change that introduces the allowance has no base to compare with;
  // the lint rule holds every count to the sites that remain.
  if (listed.stdout.trim() === "") return;
  const shown = spawnSync("git", ["show", `${baseSha}:${BASELINE_PATH}`], {
    cwd: REPO_ROOT,
    encoding: "utf8",
  });
  expect(shown.status).toBe(0);
  const parsed: unknown = JSON.parse(shown.stdout);
  if (typeof parsed !== "object" || parsed === null)
    throw new TypeError("The base allowance must be a JSON object.");
  const base: Record<string, number> = {};
  for (const [file, count] of Object.entries(parsed))
    if (typeof count === "number") base[file] = count;
  expect(grownAllowances(baseline, base)).toEqual([]);
});

test("an allowance grows only by a new file or a larger count", () => {
  const base = { "packages/core/src/a.ts": 2 };
  expect(grownAllowances({ "packages/core/src/a.ts": 1 }, base)).toEqual([]);
  expect(grownAllowances({}, base)).toEqual([]);
  expect(grownAllowances({ "packages/core/src/a.ts": 3 }, base)).toEqual([
    "packages/core/src/a.ts",
  ]);
});
