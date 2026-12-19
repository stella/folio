/**
 * The measure provider test preload imports `bun:test` and registers an
 * `afterEach` reset for the whole process, so only the preload itself and test
 * code may reach it: a product module that imported it, however indirectly,
 * would load `bun:test` outside a test run.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import { existsSync, readFileSync } from "node:fs";
import path from "node:path";

import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";
import { moduleReferences, parseSourceModule } from "./lib/oxc-ast";

setDefaultTimeout(subprocessTestTimeout());

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const MEASURE_TESTS = "packages/core/src/layout-engine/measure/__tests__";
const PRELOAD_MODULE = `${MEASURE_TESTS}/testMeasurePreload.ts`;
const PRELOAD_ENTRY = "test/installMeasureProvider.preload.ts";
/** Known importers: a closure without them means resolution broke, not that all is well. */
const EXPECTED_IMPORTERS = [
  PRELOAD_ENTRY,
  `${MEASURE_TESTS}/fixedWidthProvider.ts`,
];
const CORE_SPECIFIER = "@stll/folio-core/";
const CORE_SOURCE = "packages/core/src/";
const SOURCE_EXTENSIONS = [".ts", ".tsx", ".mts", ".cts"];

/** Whether test code may import the preload: a test file, or support under `__tests__`. */
export const mayImportPreload = (file: string): boolean =>
  file === PRELOAD_ENTRY ||
  (/\.test\.tsx?$/u.test(file) && !file.startsWith("tests/visual/")) ||
  file.split("/").includes("__tests__");

const trackedSources = (): string[] => {
  const listed = expectExited(
    runChild(
      [
        "git",
        "ls-files",
        "-z",
        "--",
        ...SOURCE_EXTENSIONS.map((ext) => `*${ext}`),
      ],
      {
        cwd: REPO_ROOT,
      },
    ),
  );
  if (listed.exitCode !== 0) {
    throw new Error(`git ls-files failed: ${listed.stderr}`);
  }
  return listed.stdout
    .split("\0")
    .filter((file) => file !== "" && existsSync(path.join(REPO_ROOT, file)));
};

/** The tracked file a specifier names, if it names one in this repository. */
const resolveSpecifier = (
  from: string,
  specifier: string,
  tracked: ReadonlySet<string>,
): string | undefined => {
  let base: string;
  if (specifier.startsWith(".")) {
    base = path.posix.join(path.posix.dirname(from), specifier);
  } else if (specifier.startsWith(CORE_SPECIFIER)) {
    base = CORE_SOURCE + specifier.slice(CORE_SPECIFIER.length);
  } else {
    return undefined;
  }
  const stem = base.replace(/\.(?:js|mjs|cjs)$/u, "");
  return [
    base,
    ...SOURCE_EXTENSIONS.map((ext) => stem + ext),
    ...SOURCE_EXTENSIONS.map((ext) => `${base}/index${ext}`),
  ].find((candidate) => tracked.has(candidate));
};

/** The name a specifier must spell to reach a file: its stem, or its folder for an index. */
const reachableName = (file: string): string => {
  const stem = path.posix.basename(file).replace(/\.[cm]?tsx?$/u, "");
  return stem === "index"
    ? path.posix.basename(path.posix.dirname(file))
    : stem;
};

/** Every tracked file that imports the preload module, directly or through others. */
const preloadImporters = (): Set<string> => {
  const files = trackedSources();
  const tracked = new Set(files);
  const texts = new Map(
    files.map((file) => [
      file,
      readFileSync(path.join(REPO_ROOT, file), "utf8"),
    ]),
  );
  const targetsOf = new Map<string, ReadonlySet<string>>();
  const targets = (file: string): ReadonlySet<string> => {
    let resolved = targetsOf.get(file);
    if (resolved === undefined) {
      const { program } = parseSourceModule(file, texts.get(file) ?? "");
      resolved = new Set(
        moduleReferences(program).flatMap(({ specifier }) => {
          const target = resolveSpecifier(file, specifier, tracked);
          return target === undefined ? [] : [target];
        }),
      );
      targetsOf.set(file, resolved);
    }
    return resolved;
  };
  const closure = new Set<string>();
  const pending = [PRELOAD_MODULE];
  for (let next = pending.pop(); next !== undefined; next = pending.pop()) {
    const name = reachableName(next);
    for (const [file, text] of texts) {
      // Only a file that spells the target's name can import it.
      if (closure.has(file) || !text.includes(name)) continue;
      if (targets(file).has(next)) {
        closure.add(file);
        pending.push(file);
      }
    }
  }
  return closure;
};

test("only the preload and test code reach the measure provider preload", () => {
  const closure = preloadImporters();
  for (const expected of EXPECTED_IMPORTERS) {
    expect(closure).toContain(expected);
  }
  expect(
    [...closure].filter((file) => !mayImportPreload(file)).toSorted(),
  ).toEqual([]);
});

test("the guard tells test code from product code", () => {
  expect(mayImportPreload(PRELOAD_ENTRY)).toBe(true);
  expect(mayImportPreload(`${MEASURE_TESTS}/fakeTextMeasure.ts`)).toBe(true);
  expect(
    mayImportPreload("packages/core/src/layout-engine/measure/cache.test.ts"),
  ).toBe(true);
  expect(
    mayImportPreload("packages/react/src/paged/PagedEditor.test.tsx"),
  ).toBe(true);
  expect(
    mayImportPreload("packages/core/src/layout-engine/measure/cache.ts"),
  ).toBe(false);
  expect(mayImportPreload("tests/visual/specs/paging.test.ts")).toBe(false);
  expect(mayImportPreload("test/subprocess.ts")).toBe(false);
});
