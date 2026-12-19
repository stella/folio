/**
 * A test replaces a workspace module through a parameter of the code under
 * test, never through `mock.module`. Bun keeps one module registry for every
 * test file of a process: mocking a loaded module rewrites the bindings its
 * importers read, and putting the original back in a `finally` does not undo
 * it (Bun 1.5 also drops the importers from the registry, so a later mock of
 * one of them misses the instance a test holds). Whether such a test passes
 * then depends on which files ran before it. Mocks of npm packages and
 * runtime builtins stay allowed: they stand in for external boundaries.
 *
 * The files that still mock a workspace module are listed in the baseline
 * with their counts, which only shrink.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import path from "node:path";

import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";
import { resolveWorkspaceTarget } from "./ci-test-shards";
import { resolveComparisonBase } from "./lib/comparison-base";
import {
  type Node,
  parseSourceModule,
  staticMemberName,
  staticStringValue,
  walkAst,
} from "./lib/oxc-ast";

// The slowest test runs three git children and parses every source that
// imports bun:test and names `module`.
setDefaultTimeout(subprocessTestTimeout(3, 30_000));

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const BASELINE_PATH = "scripts/workspace-module-mocks.baseline.json";
const TEST_MODULE = "bun:test";
const MOCK_EXPORT = "mock";
const MODULE_METHOD = "module";
const MODULE_WORD = new RegExp(`\\b${MODULE_METHOD}\\b`, "u");
const SOURCE_EXTENSIONS = ["ts", "tsx", "mts", "cts", "js", "mjs"];
const PATH_PREFIXES = [".", "/"];

type Counts = Readonly<Record<string, number>>;

const workspacePackages = (): ReadonlySet<string> =>
  new Set(
    readdirSync(path.join(REPO_ROOT, "packages")).flatMap((directory) => {
      const manifest = path.join(
        REPO_ROOT,
        "packages",
        directory,
        "package.json",
      );
      if (!existsSync(manifest)) return [];
      const name: unknown = Reflect.get(
        JSON.parse(readFileSync(manifest, "utf8")),
        "name",
      );
      return typeof name === "string" ? [name] : [];
    }),
  );

/** Whether a `mock.module` specifier names a module of this repository; an unknown one counts. */
export const namesWorkspaceModule = (
  specifier: string | undefined,
  { file: importer, packages }: Pick<MockCountOptions, "file" | "packages">,
): boolean =>
  specifier === undefined ||
  (specifier.startsWith("#") &&
    resolveWorkspaceTarget({ specifier, importer, repoRoot: REPO_ROOT }) !==
      null) ||
  PATH_PREFIXES.some((prefix) => specifier.startsWith(prefix)) ||
  [...packages].some(
    (name) => specifier === name || specifier.startsWith(`${name}/`),
  );

type MockCountOptions = {
  file: string;
  text: string;
  packages: ReadonlySet<string>;
};

/** How many `mock.module` calls of `bun:test` in a source replace a workspace module. */
export const workspaceModuleMocks = ({
  file,
  text,
  packages,
}: MockCountOptions): number => {
  const { program } = parseSourceModule(file, text);
  const mocks = new Set<string>();
  const namespaces = new Set<string>();
  for (const statement of program.body) {
    if (
      statement.type !== "ImportDeclaration" ||
      statement.source.value !== TEST_MODULE
    )
      continue;
    for (const specifier of statement.specifiers) {
      if (specifier.type === "ImportNamespaceSpecifier")
        namespaces.add(specifier.local.name);
      else if (
        specifier.type === "ImportSpecifier" &&
        (specifier.imported.type === "Identifier"
          ? specifier.imported.name
          : specifier.imported.value) === MOCK_EXPORT
      )
        mocks.add(specifier.local.name);
    }
  }
  const isMock = (node: Node): boolean =>
    (node.type === "Identifier" && mocks.has(node.name)) ||
    (node.type === "MemberExpression" &&
      staticMemberName(node) === MOCK_EXPORT &&
      node.object.type === "Identifier" &&
      namespaces.has(node.object.name));
  let count = 0;
  walkAst(program, (node) => {
    if (
      node.type !== "CallExpression" ||
      node.callee.type !== "MemberExpression" ||
      staticMemberName(node.callee) !== MODULE_METHOD ||
      !isMock(node.callee.object)
    )
      return;
    const first = node.arguments.at(0);
    const specifier =
      first === undefined || first.type === "SpreadElement"
        ? undefined
        : staticStringValue(first);
    if (namesWorkspaceModule(specifier, { file, packages })) count += 1;
  });
  return count;
};

const git = (args: readonly string[]): string => {
  const result = expectExited(runChild(["git", ...args], { cwd: REPO_ROOT }));
  if (result.exitCode !== 0)
    throw new Error(`git ${args.join(" ")} failed: ${result.stderr}`);
  return result.stdout;
};

const currentCounts = (): Counts => {
  const packages = workspacePackages();
  const listed = git([
    "ls-files",
    "-z",
    "--cached",
    "--others",
    "--exclude-standard",
    "--",
    ...SOURCE_EXTENSIONS.map((extension) => `*.${extension}`),
  ]);
  const counts: Record<string, number> = {};
  for (const file of listed.split("\0")) {
    const absolute = path.join(REPO_ROOT, file);
    if (file === "" || !existsSync(absolute)) continue;
    const text = readFileSync(absolute, "utf8");
    // A counted call imports `mock` from bun:test and names `module`, in any
    // member form (`.module(`, `["module"]`, `.module?.(`).
    if (!text.includes(TEST_MODULE) || !MODULE_WORD.test(text)) continue;
    const count = workspaceModuleMocks({ file, text, packages });
    if (count > 0) counts[file] = count;
  }
  return counts;
};

const readBaseline = (source: string): Counts => {
  const parsed: unknown = JSON.parse(source);
  if (typeof parsed !== "object" || parsed === null || Array.isArray(parsed))
    throw new Error(`${BASELINE_PATH} must be a JSON object`);
  const counts: Record<string, number> = {};
  for (const [file, count] of Object.entries(parsed)) {
    if (typeof count !== "number" || !Number.isSafeInteger(count) || count <= 0)
      throw new Error(`${BASELINE_PATH}: ${file} needs a positive count`);
    counts[file] = count;
  }
  return counts;
};

const baseline = readBaseline(
  readFileSync(path.join(REPO_ROOT, BASELINE_PATH), "utf8"),
);

test("the files that mock a workspace module are the baseline's, at its counts", () => {
  // Lower or drop an entry once its file injects the module instead.
  expect(currentCounts()).toEqual(baseline);
});

test("no baseline count grew from the comparison base", () => {
  const base = resolveComparisonBase({
    root: REPO_ROOT,
    requested: process.env["TOOLCHAIN_BASE"],
  });
  const committed =
    git(["ls-tree", "--name-only", base, "--", BASELINE_PATH]).trim() ===
    BASELINE_PATH
      ? readBaseline(git(["show", `${base}:${BASELINE_PATH}`]))
      : undefined;
  if (committed === undefined) {
    // Before the baseline is committed, it lists files unchanged since the
    // base, so its counts are the base's own.
    const listed = Object.keys(baseline);
    expect(
      listed.length === 0
        ? ""
        : git(["diff", "--name-only", base, "--", ...listed]),
    ).toBe("");
    return;
  }
  const grown = Object.entries(baseline).filter(
    ([file, count]) => count > (committed[file] ?? 0),
  );
  expect(grown).toEqual([]);
});

const PACKAGES = new Set(["@stll/docx-core"]);
const count = (text: string) =>
  workspaceModuleMocks({ file: "probe.test.ts", text, packages: PACKAGES });

test("relative, absolute, workspace and unnamed specifiers count", () => {
  expect(
    count(`import { mock } from "bun:test";
mock.module("./transform", () => ({}));
mock.module("/abs/path", () => ({}));
mock.module("@stll/docx-core/ops", () => ({}));
mock.module(\`../\${name}\`, () => ({}));`),
  ).toBe(4);
});

test.each([
  ["docx-core", "#generated/docx_kernel.js", 1],
  ["core", "#generated/text_shaper.js", 1],
  ["core", "#hyphen", 0],
])(
  "classifies %s package import %s by its resolved target",
  (pkg, specifier, expected) => {
    expect(
      workspaceModuleMocks({
        file: `packages/${pkg}/src/probe.test.ts`,
        text: `import { mock } from "bun:test";
mock.module("${specifier}", () => ({}));`,
        packages: PACKAGES,
      }),
    ).toBe(expected);
  },
);

test("aliased, namespace, computed and optional mocks count", () => {
  expect(
    count(`import { mock as replace } from "bun:test";
import * as bun from "bun:test";
replace.module("../envelope", () => ({}));
bun.mock.module("../client", () => ({}));
replace["module"]("../sequencer", () => ({}));
replace.module?.("../scope", () => ({}));`),
  ).toBe(4);
});

test("npm packages, builtins and lookalike calls do not count", () => {
  expect(
    count(`import { mock } from "bun:test";
import { other } from "./other";
mock.module("vscode", () => ({}));
mock.module("node:fs/promises", () => ({}));
mock.module("@stll/docx-core-extras", () => ({}));
other.module("./transform", () => ({}));
mock.fn("./transform");`),
  ).toBe(0);
});
