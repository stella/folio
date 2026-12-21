/**
 * Every tsconfig in the repository is read by a CI typecheck, or names the
 * check that reads its files instead. A project no check reads collects type
 * errors unseen; this keeps a new one from joining them.
 */
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import { readFileSync } from "node:fs";
import path from "node:path";

import { scanTestTimeout } from "../test/scan-timeout";
import { rootProjects } from "./ci-plan";
import { TEST_PROJECTS } from "./test-typecheck-baseline";

setDefaultTimeout(scanTestTimeout(30_000));

const REPO_ROOT = path.resolve(import.meta.dir, "..");

const EDITOR_BASE =
  "Editor config; the package's tsconfig.build.json and tsconfig.test.json extend it and are checked.";

/** Configs no typecheck step reads directly, and the check that covers them. */
const CHECKED_ELSEWHERE: Readonly<Record<string, string>> = {
  "tsconfig.base.json":
    "Shared options every project extends; holds no inputs of its own.",
  "tsconfig.depcruise.json":
    "Module resolution for dependency-cruiser (check:dependencies), not a typecheck.",
  "packages/agents/tsconfig.json": EDITOR_BASE,
  "packages/cli/tsconfig.json": EDITOR_BASE,
  "packages/core/tsconfig.json": EDITOR_BASE,
  "packages/docx-core/tsconfig.json": EDITOR_BASE,
  "packages/editor-web/tsconfig.json": EDITOR_BASE,
  "packages/react/tsconfig.json": EDITOR_BASE,
  "packages/utf8-boundaries/tsconfig.json": EDITOR_BASE,
  "packages/vue/tsconfig.json": EDITOR_BASE,
  "packages/vue/test/tsconfig.json":
    "Editor config for packages/vue/test, which packages/vue/tsconfig.test.json checks with vue-tsc.",
  "plugins/vscode/tsconfig.json":
    "Checked by the VS Code extension workflow (vscode-extension.yml).",
  "test/consumer-scenarios/tsconfig.json":
    "Checked against the packed packages' declarations in the staged consumer (consumer-scenarios.ts --typecheck).",
};

type Manifest = { scripts?: Record<string, string> };

/** The config a package's `typecheck` script reads, as the CI planner runs it. */
const packageTypecheckConfigs = (): string[] =>
  [
    ...new Bun.Glob("packages/*/package.json").scanSync({ cwd: REPO_ROOT }),
  ].flatMap((manifestPath) => {
    const manifest: Manifest = JSON.parse(
      readFileSync(path.join(REPO_ROOT, manifestPath), "utf8"),
    );
    const command = manifest.scripts?.["typecheck"];
    if (command === undefined) return [];
    const named = /(?:--project=|-p\s+)(\S+)/u.exec(command)?.[1];
    return [
      path.posix.join(
        path.posix.dirname(manifestPath),
        named ?? "tsconfig.json",
      ),
    ];
  });

const tsconfigs = (): string[] =>
  [...new Bun.Glob("**/tsconfig*.json").scanSync({ cwd: REPO_ROOT })].filter(
    (file) => !file.split("/").includes("node_modules"),
  );

const checkedByCi = (): Set<string> =>
  new Set([
    ...rootProjects.map(({ tsconfig }) => tsconfig),
    ...TEST_PROJECTS.map(({ config }) => config),
    ...packageTypecheckConfigs(),
  ]);

describe("tsconfig coverage", () => {
  test("every tsconfig is typechecked in CI or names the check that covers it", () => {
    const checked = checkedByCi();
    expect(
      tsconfigs()
        .filter((file) => !checked.has(file) && !(file in CHECKED_ELSEWHERE))
        .toSorted(),
    ).toEqual([]);
  });

  test("each listed config exists and no typecheck step reads it", () => {
    const existing = new Set(tsconfigs());
    const checked = checkedByCi();
    expect(
      Object.keys(CHECKED_ELSEWHERE).filter(
        (file) => !existing.has(file) || checked.has(file),
      ),
    ).toEqual([]);
  });
});
