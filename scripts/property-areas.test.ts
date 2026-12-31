import { beforeAll, describe, expect, test } from "bun:test";
import * as fc from "fast-check";
import {
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  realpathSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { assertProperty, propertyTestTimeout } from "../test/property-testing";
import { seedFileFor } from "../test/seed-registry";
import { subprocessBudgetBaseMs } from "../test/subprocess";
import { parseSourceModule, walkAst } from "./lib/oxc-ast";
import {
  activePropertyModes,
  areaOf,
  EXTENDED_PROPERTY_SHARD_BUDGET_MS,
  measuredForModes,
  planPropertyShards,
  propertyBatches,
  propertyFileProfile,
  propertyFiles,
  propertyShardTimings,
  ROOT_TEST_DIRS,
  runPropertyBatches,
  selectPropertyFiles,
  shardPropertyFiles,
  touchedAreas,
  unrunnablePropertyImports,
} from "./property-areas";

const PROPERTY_INVENTORY_TEST_TIMEOUT_MS = 60_000;

let cachedPropertyFiles:
  readonly ReturnType<typeof propertyFiles>[number][] | undefined;
beforeAll(() => {
  cachedPropertyFiles = Object.freeze(propertyFiles());
}, PROPERTY_INVENTORY_TEST_TIMEOUT_MS);
const scannedPropertyFiles = () => [
  ...(cachedPropertyFiles ??= Object.freeze(propertyFiles())),
];

const makePropertyFile = (repoPath: string, weightMs = 5_000) => ({
  area: areaOf(repoPath) as string,
  packageDir: repoPath.split("/").slice(0, 2).join("/"),
  file: repoPath,
  weightMs,
});

const ALL = [
  makePropertyFile("packages/core/src/ai-edits/batchOverlap.test.ts"),
  makePropertyFile("packages/core/src/compare/compare.property.test.ts"),
  makePropertyFile("packages/core/src/docx/xmlSerialize.property.test.ts"),
  makePropertyFile("packages/docx-core/src/markdown/markdown.test.ts"),
];

/** Independently inventory actual calls, excluding matches in comments and strings. */
const actualPropertyDrivers = (
  roots: readonly string[] = ["packages", ...ROOT_TEST_DIRS],
): string[] => {
  const root = path.resolve(import.meta.dir, "..");
  const files = roots.flatMap((dir) =>
    [
      ...new Bun.Glob("**/*.test.{ts,tsx}").scanSync({
        cwd: path.join(root, dir),
        absolute: true,
      }),
    ].filter(
      (file) =>
        !path.relative(root, file).split(path.sep).includes("node_modules"),
    ),
  );
  return files
    .filter((file) => {
      const { program } = parseSourceModule(file, readFileSync(file, "utf8"));
      let drives = false;
      walkAst(program, (node) => {
        if (drives) return false;
        if (node.type === "CallExpression") {
          const { callee } = node;
          drives =
            (callee.type === "Identifier" &&
              (callee.name === "assertProperty" ||
                callee.name === "assertKnownProperty" ||
                callee.name === "runDetails")) ||
            (callee.type === "MemberExpression" &&
              !callee.computed &&
              callee.object.type === "Identifier" &&
              callee.object.name === "fc" &&
              callee.property.type === "Identifier" &&
              callee.property.name === "assert");
        }
        return !drives;
      });
      return drives;
    })
    .map((file) => path.relative(root, file).replaceAll("\\", "/"))
    .toSorted((a, b) => a.localeCompare(b));
};

describe("property areas", () => {
  test("every root with a property driver is declared", () => {
    const root = path.resolve(import.meta.dir, "..");
    const directories = readdirSync(root, { withFileTypes: true })
      .filter(
        (entry) =>
          entry.isDirectory() &&
          !entry.name.startsWith(".") &&
          entry.name !== "node_modules" &&
          entry.name !== "packages",
      )
      .map(({ name }) => name);
    const rootsWithDrivers = directories.filter(
      (directory) => actualPropertyDrivers([directory]).length > 0,
    );
    expect(rootsWithDrivers.toSorted()).toEqual([...ROOT_TEST_DIRS].toSorted());
  });

  test("the workflow matrix exercises every selected file and collects every failure", () => {
    const directory = path.resolve(import.meta.dir, "../.github/workflows");
    const workflows = readdirSync(directory)
      .filter((file) => /\.ya?ml$/u.test(file))
      .map((file) =>
        Bun.YAML.parse(readFileSync(path.join(directory, file), "utf8")),
      )
      .filter((workflow) => workflow.jobs?.["property-areas"]);
    expect(workflows).toHaveLength(1);
    const workflow = workflows.at(0);
    expect(Object.keys(workflow.on)).toEqual(["workflow_dispatch"]);
    const job = workflow.jobs["property-areas"];
    const files = scannedPropertyFiles();
    const exercised = [...job.strategy.matrix.shard].flatMap((index: number) =>
      shardPropertyFiles(files, {
        index,
        total: job.strategy.matrix.shard.length,
      }),
    );
    expect(exercised.length).toBe(files.length);
    expect(new Set(exercised).size).toBe(files.length);
    expect(exercised.toSorted((a, b) => a.file.localeCompare(b.file))).toEqual(
      files,
    );
    expect(job.strategy["fail-fast"]).toBe(false);
    const step = job.steps.find(
      (entry: { name?: string }) =>
        entry.name === "Changed areas' properties at 5x numRuns",
    );
    expect(step.run).toContain(
      '--factor 5 --shard "${PROPERTY_SHARD}/${PROPERTY_SHARD_COUNT}"',
    );
    expect(step.env.PROPERTY_SHARD).toBe("${{ matrix.shard }}");
  });

  test("shards cover every selected file exactly once regardless of input order", () => {
    const fullInventory = scannedPropertyFiles();
    const smallInventory = fullInventory.slice(0, 4);
    const plans = [
      ...[1, 2, 4].map((total) => ({ inventory: fullInventory, total })),
      // Empty shards need more shards than files. A small inventory exercises
      // that case without rebuilding a full assignment for every possible index.
      { inventory: smallInventory, total: smallInventory.length + 1 },
    ];
    for (const { inventory, total } of plans) {
      const exercised: string[] = [];
      const reversed = inventory.toReversed();
      // The planner's weights: measured where recorded, else budgets.
      const { timings } = propertyShardTimings(inventory, 1);
      const weights = Object.values(timings);
      const totalWeight = weights.reduce((sum, weight) => sum + weight, 0);
      const heaviest = Math.max(...weights);
      for (let index = 1; index <= total; index += 1) {
        const shard = { index, total };
        const files = shardPropertyFiles(inventory, shard);
        expect(shardPropertyFiles(reversed, shard)).toEqual(files);
        expect(
          files.reduce((sum, { file }) => sum + (timings[file] ?? 0), 0),
        ).toBeLessThanOrEqual(Math.ceil(totalWeight / total) + heaviest);
        for (const { file } of files) exercised.push(file);
      }
      expect(exercised.toSorted()).toEqual(
        inventory.map(({ file }) => file).toSorted(),
      );
      expect(new Set(exercised).size).toBe(exercised.length);
    }
    expect(shardPropertyFiles([], { index: 1, total: 4 })).toEqual([]);
  });

  test("weighted shards spread heavy files with stable filename and shard ties", () => {
    const files = [
      makePropertyFile(
        "packages/docx-core/src/ops/apply.property.test.ts",
        2_400_000,
      ),
      makePropertyFile(
        "packages/docx-core/src/ops/trackedTables.property.test.ts",
        2_400_000,
      ),
      ...Array.from({ length: 20 }, (_, index) =>
        makePropertyFile(
          `packages/core/src/docx/light-${String(index).padStart(2, "0")}.test.ts`,
          30_000,
        ),
      ),
    ];
    const shards = Array.from({ length: 4 }, (_, position) =>
      shardPropertyFiles(files, { index: position + 1, total: 4 }),
    );
    const total = files.reduce((sum, file) => sum + file.weightMs, 0);
    const heaviest = Math.max(...files.map(({ weightMs }) => weightMs));
    for (const [position, shard] of shards.entries()) {
      expect(
        shardPropertyFiles(files.toReversed(), {
          index: position + 1,
          total: 4,
        }),
      ).toEqual(shard);
      expect(
        shard.reduce((sum, file) => sum + file.weightMs, 0),
      ).toBeLessThanOrEqual(Math.ceil(total / 4) + heaviest);
    }
    expect(
      shards.at(0)?.some(({ file }) => file.endsWith("apply.property.test.ts")),
    ).toBe(true);
    expect(
      shards
        .at(1)
        ?.some(({ file }) => file.endsWith("trackedTables.property.test.ts")),
    ).toBe(true);
    expect(
      shards
        .flatMap((shard) => shard)
        .map(({ file }) => file)
        .toSorted(),
    ).toEqual(files.map(({ file }) => file).toSorted());
    const equal = ALL.map((file) =>
      Object.assign({}, file, { weightMs: 5_000 }),
    );
    for (const [position, file] of equal
      .toSorted((a, b) => a.file.localeCompare(b.file))
      .entries())
      // Unmeasured, so the stated budgets tie and filenames break the tie.
      expect(
        shardPropertyFiles(equal, { index: position + 1, total: 4 }, 1, {}),
      ).toEqual([file]);
  });

  test("the expensive operation properties are separated when their area is selected", () => {
    const inventory = scannedPropertyFiles();
    const selected = selectPropertyFiles(
      ["packages/docx-core/src/ops/apply.ts"],
      inventory,
    );
    const shards = Array.from({ length: 4 }, (_, position) =>
      shardPropertyFiles(selected, { index: position + 1, total: 4 }),
    );
    const bucketOf = (file: string) =>
      shards.findIndex((shard) => shard.some((entry) => entry.file === file));
    const applyBucket = bucketOf(
      "packages/docx-core/src/ops/__tests__/apply.property.test.ts",
    );
    const trackedBucket = bucketOf(
      "packages/docx-core/src/ops/__tests__/trackedTables.property.test.ts",
    );
    expect(applyBucket).toBeGreaterThanOrEqual(0);
    expect(trackedBucket).toBeGreaterThanOrEqual(0);
    expect(applyBucket).not.toBe(trackedBucket);
  });

  test("invalid scheduling weights fail rather than silently skewing shards", () => {
    for (const weight of [0, -1, Number.NaN, Number.POSITIVE_INFINITY])
      expect(() =>
        shardPropertyFiles(
          [makePropertyFile("packages/core/src/docx/a.test.ts", weight)],
          {
            index: 1,
            total: 4,
          },
        ),
      ).toThrow();
  });

  test("invalid shards fail rather than silently skipping properties", () => {
    for (const shard of [
      { index: 0, total: 4 },
      { index: 5, total: 4 },
      { index: 1, total: 0 },
      { index: 1.5, total: 4 },
      { index: 1, total: Number.NaN },
    ])
      expect(() => shardPropertyFiles(ALL, shard)).toThrow();
  });

  test("an area is the package and the first directory under src", () => {
    expect(areaOf("packages/core/src/compare/diff/align.ts")).toBe(
      "core/compare",
    );
    expect(areaOf("packages/docx-core/src/index.ts")).toBe("docx-core");
    expect(areaOf("scripts/property-areas.ts")).toBeUndefined();
  });

  test("changed source selects its area and the areas coupled to it", () => {
    expect(
      [
        ...touchedAreas(["packages/core/src/internal/compare/blocks.ts"]),
      ].toSorted(),
    ).toEqual([
      "core/ai-edits",
      "core/compare",
      "core/internal",
      "core/prosemirror",
    ]);
    expect(
      selectPropertyFiles(
        ["packages/docx-core/src/markdown/compile.ts"],
        ALL,
      ).map((f) => f.file),
    ).toEqual(["packages/docx-core/src/markdown/markdown.test.ts"]);
  });

  test("a changed test file reruns itself, not its area", () => {
    expect(
      selectPropertyFiles(
        [
          "packages/core/src/compare/compare.property.test.ts",
          "packages/core/src/docx/a.test.ts",
        ],
        ALL,
      ).map((f) => f.file),
    ).toEqual(["packages/core/src/compare/compare.property.test.ts"]);
  });

  test("a change to the pinned seeds reruns the files they name", () => {
    expect(
      selectPropertyFiles(
        [seedFileFor("packages/core/src/ai-edits/batchOverlap.test.ts")],
        ALL,
      ).map((f) => f.file),
    ).toEqual(["packages/core/src/ai-edits/batchOverlap.test.ts"]);
    expect(selectPropertyFiles(["README.md"], ALL)).toEqual([]);
  });

  test(
    "finds the property files of every package",
    () => {
      const found = scannedPropertyFiles();
      expect(
        found.some(({ file: repoPath }) =>
          repoPath.startsWith("packages/core/src/"),
        ),
      ).toBe(true);
      expect(
        found.some(({ file: repoPath }) =>
          repoPath.startsWith("packages/docx-core/src/"),
        ),
      ).toBe(true);
      expect(found.every(({ area }) => area !== undefined)).toBe(true);
      expect(
        found.some(
          ({ file: repoPath }) =>
            repoPath === "scripts/container-survival.property.test.ts",
        ),
      ).toBe(true);
      expect(found.map(({ file }) => file)).toEqual(actualPropertyDrivers());
    },
    PROPERTY_INVENTORY_TEST_TIMEOUT_MS,
  );

  test(
    "every planned property file loads its imports from where the runner starts it",
    () => {
      expect(unrunnablePropertyImports(scannedPropertyFiles())).toEqual([]);
    },
    PROPERTY_INVENTORY_TEST_TIMEOUT_MS,
  );

  test("an import the importing file's manifest leaves out is reported through helpers", () => {
    // Resolution returns real paths; a symlinked temporary root would hide helpers.
    const repoRoot = realpathSync(
      mkdtempSync(path.join(tmpdir(), "property-imports-")),
    );
    try {
      const write = (file: string, text: string) => {
        mkdirSync(path.dirname(path.join(repoRoot, file)), { recursive: true });
        writeFileSync(path.join(repoRoot, file), text);
      };
      mkdirSync(path.join(repoRoot, "node_modules"));
      write(
        "tests/trace.test.ts",
        [
          'import "./helper";',
          'import { readFileSync } from "node:fs";',
          'import path from "path";',
          'import { test } from "bun:test";',
          'import type { Unloaded } from "folio-type-only-package";',
          "test('t', () => [readFileSync, path]);",
        ].join("\n"),
      );
      write(
        "tests/helper.ts",
        'export { value } from "folio-undeclared-package";\n',
      );
      write("packages/a/src/area.test.ts", 'import "../../../tests/helper";\n');
      expect(
        unrunnablePropertyImports(
          [
            { file: "tests/trace.test.ts", packageDir: "." },
            { file: "packages/a/src/area.test.ts", packageDir: "packages/b" },
          ],
          repoRoot,
        ),
      ).toEqual([
        "packages/a/src/area.test.ts: planned to run from packages/b",
        "tests/helper.ts: folio-undeclared-package",
      ]);
    } finally {
      rmSync(repoRoot, { recursive: true, force: true });
    }
  });

  test("a root script change selects its properties", () => {
    const rootProperty = {
      area: "scripts",
      packageDir: ".",
      file: "scripts/container-survival.property.test.ts",
      weightMs: 5_000,
    };
    expect(
      selectPropertyFiles(
        ["scripts/container-survival-census.ts"],
        [rootProperty],
      ),
    ).toEqual([rootProperty]);
  });

  test(
    "source changes select every property driver in their root",
    () => {
      const inventory = scannedPropertyFiles();
      const actual = actualPropertyDrivers();
      for (const root of ROOT_TEST_DIRS) {
        const rootFiles = actual.filter((file) => file.startsWith(`${root}/`));
        expect(rootFiles.length).toBeGreaterThan(0);
        expect(
          selectPropertyFiles([`${root}/source.ts`], inventory).map(
            ({ file }) => file,
          ),
        ).toEqual(rootFiles);
        for (const repoPath of rootFiles) {
          expect(
            selectPropertyFiles([repoPath], inventory).map(({ file }) => file),
          ).toEqual([repoPath]);
        }
      }
      // It reads and selects over every property file in the repository.
    },
    PROPERTY_INVENTORY_TEST_TIMEOUT_MS,
  );
});

describe("property scheduling profiles", () => {
  const profileSource = (text: string) =>
    propertyFileProfile({ file: "probe.test.ts", text });
  test("schedules generated draws even with a known case, excluding fixed-only replays", () => {
    expect(
      profileSource(`
      test("generated", () => assertKnownProperty(p, options), propertyTestTimeout(12_000));
      test("fixed", () => assertPinnedProperty(q));
    `),
    ).toEqual({ drivers: 1, weightMs: 12_000, missingBudgets: 0 });
  });

  test("sums per-test budgets and applies the file default to unbudgeted drivers", () => {
    const profile = profileSource(`
      const BASE_BUDGET = 30_000;
      setDefaultTimeout(propertyTestTimeout(BASE_BUDGET));
      test("default", () => { assertProperty(p); fc.assert(q); });
      test("explicit", () => { runDetails(r); }, propertyTestTimeout(10_000));
    `);
    expect(profile).toEqual({
      drivers: 3,
      weightMs: 70_000,
      missingBudgets: 0,
    });
  });

  test("a property that starts children weighs its stated subprocess budget", () => {
    expect(
      profileSource(`
      const RUNS = 12;
      setDefaultTimeout(subprocessTestTimeout());
      test("default", () => { assertProperty(p); });
      test("children", () => { assertProperty(q); }, subprocessTestTimeout(RUNS));
      test("own work", () => { runDetails(r); }, subprocessTestTimeout(1, 30_000));
    `),
    ).toEqual({
      drivers: 3,
      weightMs:
        subprocessBudgetBaseMs() +
        subprocessBudgetBaseMs(12) +
        subprocessBudgetBaseMs(1, 30_000),
      missingBudgets: 0,
    });
  });

  test("comments, strings and plain examples do not become property drivers", () => {
    expect(
      profileSource(`
      // assertProperty(p)
      test("plain", () => { const text = "fc.assert(p)"; });
    `),
    ).toEqual({ drivers: 0, weightMs: 0, missingBudgets: 0 });
  });

  test("missing budgets use the documented Bun default estimate without altering execution", () => {
    expect(profileSource("test('p', () => assertProperty(p));")).toEqual({
      drivers: 1,
      weightMs: 5_000,
      missingBudgets: 0,
    });
    expect(
      profileSource(
        "test('p', () => assertProperty(p), propertyTestTimeout());",
      ),
    ).toEqual({
      drivers: 1,
      weightMs: 5_000,
      missingBudgets: 1,
    });
  });

  test("unknown, non-positive and non-finite stated budgets refuse profiling", () => {
    for (const expression of [
      "unknownBudget",
      "0",
      "-1",
      "1e999",
      "computeBudget()",
    ])
      expect(() =>
        profileSource(
          `test('p', () => assertProperty(p), propertyTestTimeout(${expression}));`,
        ),
      ).toThrow();
    expect(() =>
      profileSource(`
      const FIRST = SECOND;
      const SECOND = FIRST;
      test('p', () => assertProperty(p), propertyTestTimeout(FIRST));
    `),
    ).toThrow();
  });
});

describe("property batch execution", () => {
  test("partitioning retains every selected file exactly once in its owning package", () => {
    for (const coreCount of [0, 1, 2, 3, 5]) {
      for (const docxCount of [0, 1, 2, 3, 5]) {
        for (const scriptCount of [0, 1, 2, 3, 5]) {
          const selected = [
            ...Array.from({ length: coreCount }, (_, index) =>
              makePropertyFile(
                `packages/core/src/docx/example-${index}.property.test.ts`,
              ),
            ),
            ...Array.from({ length: docxCount }, (_, index) =>
              makePropertyFile(
                `packages/docx-core/src/model/example-${index}.property.test.ts`,
              ),
            ),
            ...Array.from({ length: scriptCount }, (_, index) => ({
              area: "scripts",
              packageDir: ".",
              file: `scripts/example-${index}.property.test.ts`,
              weightMs: 5_000,
            })),
          ];
          const batches = propertyBatches(selected);
          const actual = batches.flatMap(({ files }) => files);
          expect(actual.map(({ file }) => file).toSorted()).toEqual(
            selected.map(({ file }) => file).toSorted(),
          );
          expect(new Set(actual.map(({ file }) => file)).size).toBe(
            selected.length,
          );
          for (const batch of batches) {
            expect(batch.files.length).toBeGreaterThan(0);
            expect(
              batch.files.every(
                ({ packageDir }) => packageDir === batch.packageDir,
              ),
            ).toBe(true);
          }
          for (const packageDir of new Set(
            selected.map((file) => file.packageDir),
          )) {
            const owned = batches.filter(
              (batch) => batch.packageDir === packageDir,
            );
            expect(owned.length).toBeLessThanOrEqual(2);
            const sizes = owned.map(({ files }) => files.length);
            expect(Math.max(...sizes) - Math.min(...sizes)).toBeLessThanOrEqual(
              1,
            );
          }
          if (selected.length === 0) expect(batches).toEqual([]);
        }
      }
    }
  });

  test("an empty schedule never invokes the runner", async () => {
    let calls = 0;
    expect(
      await runPropertyBatches([], async () => {
        calls += 1;
        return 0;
      }),
    ).toEqual([]);
    expect(calls).toBe(0);
  });

  test("two workers drain every batch and retain failures while another batch remains blocked", async () => {
    const batches = propertyBatches([
      ...ALL,
      makePropertyFile("packages/docx-core/src/model/extra.property.test.ts"),
      {
        area: "scripts",
        packageDir: ".",
        file: "scripts/extra.property.test.ts",
        weightMs: 5_000,
      },
    ]);
    const releases = new Map<
      (typeof batches)[number],
      (code: number) => void
    >();
    const active = new Set<(typeof batches)[number]>();
    const completed = new Set<(typeof batches)[number]>();
    let peak = 0;
    const issuedCodes: number[] = [];
    const execution = runPropertyBatches(batches, (batch) => {
      expect(releases.has(batch)).toBe(false);
      active.add(batch);
      peak = Math.max(peak, active.size);
      expect(active.size).toBeLessThanOrEqual(2);
      return new Promise<number>((resolve) => {
        releases.set(batch, (code) => {
          expect(completed.has(batch)).toBe(false);
          completed.add(batch);
          issuedCodes.push(code);
          active.delete(batch);
          resolve(code);
        });
      });
    });
    await Promise.resolve();
    expect(releases.size).toBe(2);
    expect(active.size).toBe(2);
    const first = releases.entries().next().value;
    if (first === undefined)
      throw new TypeError("Expected the first scheduled batch");
    first[1](17);
    await Promise.resolve();
    await Promise.resolve();
    // A completed worker picks up more work while the other first-wave batch
    // is still blocked. This catches both serial execution and unbounded starts.
    expect(releases.size).toBe(3);
    expect(active.size).toBe(2);
    for (let step = 0; step < batches.length; step += 1) {
      for (const [batch, release] of releases) {
        if (!completed.has(batch))
          release(batches.indexOf(batch) === 2 ? 9 : 0);
      }
      await Promise.resolve();
      await Promise.resolve();
    }
    expect(completed.size).toBe(batches.length);
    expect(releases.size).toBe(batches.length);
    expect(active.size).toBe(0);
    expect(peak).toBe(2);
    const codes = await execution;
    expect(codes).toHaveLength(batches.length);
    expect(codes).toContain(17);
    expect(codes).toContain(9);
    expect(codes.toSorted((left, right) => left - right)).toEqual(
      issuedCodes.toSorted((left, right) => left - right),
    );
  });
});

describe("extended property shards", () => {
  const MINUTE_MS = 60_000;
  // A shard's job also checks out, installs and starts a test process per
  // batch, and runners vary, so its plan keeps a fifth of the timeout free.
  const TIMEOUT_SHARE = 0.8;
  const workflow = Bun.YAML.parse(
    readFileSync(
      path.resolve(import.meta.dir, "../.github/workflows/property-proofs.yml"),
      "utf8",
    ),
  );
  const job = workflow.jobs["property-test"];
  const factor = Number(workflow.on.workflow_dispatch.inputs.factor.default);
  const suite = job.steps.find(
    (step: { name?: string }) => step.name === "Property test suite",
  );
  const modes = activePropertyModes(suite.env);
  const measuredFor = (files: Parameters<typeof measuredForModes>[0]) =>
    measuredForModes(files, modes);
  const overLimit = (loads: readonly number[]) =>
    loads.flatMap((load, index) =>
      load > job["timeout-minutes"] * MINUTE_MS * TIMEOUT_SHARE
        ? [
            `shard ${String(index + 1)} plans ${String(load)} ms, over ${String(TIMEOUT_SHARE * 100)}% of ${String(job["timeout-minutes"])} min`,
          ]
        : [],
    );

  test("every planned shard fits within its job's timeout", () => {
    expect(factor).toBe(10);
    const files = scannedPropertyFiles();
    const { shards, loads } = planPropertyShards(
      files,
      factor,
      measuredFor(files),
    );
    expect(shards.length).toBeGreaterThan(1);
    expect(overLimit(loads)).toEqual([]);
    expect(overLimit([EXTENDED_PROPERTY_SHARD_BUDGET_MS])).toEqual([]);
  });

  test("a shard planned past the timeout share is reported", () => {
    const limit = job["timeout-minutes"] * MINUTE_MS * TIMEOUT_SHARE;
    expect(overLimit([limit, limit + 1])).toEqual([
      `shard 2 plans ${String(limit + 1)} ms, over 80% of ${String(job["timeout-minutes"])} min`,
    ]);
    // A measured file too long for one shard fails the plan, never runs late.
    const heavy = makePropertyFile("packages/core/src/docx/heavy.test.ts");
    expect(() =>
      planPropertyShards([heavy], factor, {
        [heavy.file]: Math.ceil(limit / factor) + 1,
      }),
    ).toThrow("on their own");
  });

  test("every property file lands in exactly one shard, as the job selects it", () => {
    const files = scannedPropertyFiles();
    const measured = measuredFor(files);
    const { shards } = planPropertyShards(files, factor, measured);
    const planned = shards.flatMap((shard) => [...shard]);
    expect(planned.toSorted()).toEqual(
      files.map(({ file }) => file).toSorted(),
    );
    expect(new Set(planned).size).toBe(files.length);
    for (const [position, shard] of shards.entries())
      expect(
        shardPropertyFiles(
          files.toReversed(),
          { index: position + 1, total: shards.length },
          factor,
          measured,
        ).map(({ file }) => file),
      ).toEqual([...shard].toSorted((a, b) => a.localeCompare(b)));
  });

  test("a file whose workload the suite's modes change plans from its stated budget", () => {
    // Timings are recorded by continuous fuzz, which sets no mode.
    expect(modes).toEqual(["FOLIO_DOCUMENT_OPS_RANDOM"]);
    const planStep = workflow.jobs["property-plan"].steps.find(
      (step: { id?: string }) => step.id === "plan",
    );
    expect(activePropertyModes(planStep.env)).toEqual(modes);
    const files = scannedPropertyFiles();
    const random = files.filter(({ modes: read }) =>
      read?.includes("FOLIO_DOCUMENT_OPS_RANDOM"),
    );
    expect(random.map(({ file }) => file)).toContain(
      "packages/core/src/__tests__/documentOpsDifferential.property.test.ts",
    );
    const { unmeasured } = propertyShardTimings(
      files,
      factor,
      measuredFor(files),
    );
    for (const { file } of random) expect(unmeasured).toContain(file);
    const plain = makePropertyFile("packages/core/src/docx/p.test.ts");
    const moded = {
      ...makePropertyFile("packages/core/src/docx/r.test.ts"),
      modes: ["FOLIO_DOCUMENT_OPS_RANDOM"],
    };
    const recorded = { [plain.file]: 1, [moded.file]: 1 };
    expect(measuredForModes([plain, moded], modes, recorded)).toEqual({
      [plain.file]: 1,
    });
    expect(measuredForModes([plain, moded], [], recorded)).toEqual(recorded);
  });

  test("measured files plan their per-factor time; unmeasured ones their budgets, capped at one shard", () => {
    const measured = makePropertyFile(
      "packages/core/src/docx/m.test.ts",
      1_000,
    );
    const stated = makePropertyFile("packages/core/src/docx/s.test.ts", 2_000);
    const huge = makePropertyFile(
      "packages/core/src/docx/h.test.ts",
      EXTENDED_PROPERTY_SHARD_BUDGET_MS,
    );
    expect(
      propertyShardTimings([measured, stated, huge], factor, {
        [measured.file]: 7,
      }),
    ).toEqual({
      timings: {
        [measured.file]: 7 * factor,
        [stated.file]: 2_000 * factor,
        [huge.file]: EXTENDED_PROPERTY_SHARD_BUDGET_MS,
      },
      unmeasured: [stated.file, huge.file],
    });
  });

  test("the matrix follows the plan and every shard's failures reach the report", () => {
    const plan = workflow.jobs["property-plan"];
    expect(
      plan.steps.find((step: { id?: string }) => step.id === "plan").run,
    ).toBe("bun scripts/property-areas.ts --all --plan");
    expect(plan.outputs.property_shards).toBe(
      "${{ steps.plan.outputs.property_shards }}",
    );
    expect(job.needs).toBe("property-plan");
    expect(job.strategy["fail-fast"]).toBe(false);
    expect(job.strategy.matrix.shard).toBe(
      "${{ fromJSON(needs.property-plan.outputs.property_shards) }}",
    );
    expect(suite.run).toContain(
      '--all --shard "${PROPERTY_SHARD}/${PROPERTY_SHARD_COUNT}"',
    );
    expect(suite.run).toContain(
      'tee test-results/property-test-"${PROPERTY_SHARD}".log',
    );
    expect(suite.env.PROPERTY_SHARD_COUNT).toBe("${{ strategy.job-total }}");
    const upload = job.steps.find(
      (step: { name?: string }) =>
        step.name === "Keep the log for the failure report",
    );
    expect(upload.with.name).toBe("property-test-log-${{ matrix.shard }}");
    expect(upload.with.path).toBe(
      "test-results/property-test-${{ matrix.shard }}.log",
    );
    const report = workflow.jobs["report-property"];
    expect(report.needs).toBe("property-test");
    const download = report.steps.find(
      (step: { uses?: string }) =>
        step.uses?.startsWith("actions/download-artifact@") === true,
    );
    expect(download.with.pattern).toBe("property-test-log-*");
    expect(download.with["merge-multiple"]).toBe(true);
    expect(JSON.stringify(report.steps)).toContain(
      "property-test-logs/property-test-*.log",
    );
    expect(JSON.stringify(report.steps)).toContain("--log property-test.log");
  });
});

describe("continuous property shards", () => {
  const MINUTE_MS = 60_000;
  // As for the extended shards: checkout, install and process start run
  // outside the measured file times, so a plan keeps a fifth of the limit free.
  const TIMEOUT_SHARE = 0.8;
  const workflow = Bun.YAML.parse(
    readFileSync(
      path.resolve(import.meta.dir, "../.github/workflows/continuous-fuzz.yml"),
      "utf8",
    ),
  );
  const job = workflow.jobs["property-fuzz"];
  const plan = workflow.jobs["property-plan"] ?? { steps: [], outputs: {} };
  const factor = Number(workflow.on.workflow_dispatch.inputs.factor.default);
  const stepOf = (
    owner: { steps: { id?: string; run?: string }[] },
    id: string,
  ) => owner.steps.find((step) => step.id === id);
  const flag = (run: string | undefined, name: string) =>
    Number(new RegExp(`${name} (\\d+)`, "u").exec(run ?? "")?.[1]);
  const budgetMs = flag(stepOf(plan, "plan")?.run, "--budget") * MINUTE_MS;

  test("the recording runs set no workload mode", () => {
    for (const owner of [job, plan])
      for (const step of owner.steps as { env?: Record<string, string> }[])
        expect(activePropertyModes(step.env ?? {})).toEqual([]);
  });

  test("the plan fits every shard within the suite step's floor limit", () => {
    expect(factor).toBe(4);
    // The step limit follows the measured p95 but never drops below its
    // fallback, so the plan's budget keeps a fifth of the fallback free.
    const floorMinutes = flag(stepOf(job, "fuzz-limit")?.run, "--fallback");
    expect(budgetMs).toBeGreaterThan(0);
    expect(budgetMs).toBeLessThanOrEqual(
      floorMinutes * MINUTE_MS * TIMEOUT_SHARE,
    );
    const { shards, loads } = planPropertyShards(
      scannedPropertyFiles(),
      factor,
      undefined,
      budgetMs,
    );
    expect(shards.length).toBeGreaterThan(1);
    expect(loads.filter((load) => load > budgetMs)).toEqual([]);
  });

  test("the matrix follows the plan and each shard runs exactly its share", () => {
    expect(stepOf(plan, "plan")?.run).toBe(
      `bun scripts/property-areas.ts --all --plan --budget ${String(budgetMs / MINUTE_MS)}`,
    );
    expect(stepOf(plan, "plan")).toMatchObject({
      env: {
        PROPERTY_TEST_NUM_RUNS_FACTOR:
          "${{ github.event.inputs.factor || '4' }}",
      },
    });
    expect(plan.outputs.property_shards).toBe(
      "${{ steps.plan.outputs.property_shards }}",
    );
    expect(job.needs).toBe("property-plan");
    expect(job.strategy.matrix.shard).toBe(
      "${{ fromJSON(needs.property-plan.outputs.property_shards) }}",
    );
    const suite = stepOf(job, "fuzz") as {
      run: string;
      env: Record<string, string>;
    };
    expect(suite.run).toContain(
      `--all --shard "\${PROPERTY_SHARD}/\${PROPERTY_SHARD_COUNT}" --budget ${String(budgetMs / MINUTE_MS)} --timings`,
    );
    expect(suite.env.PROPERTY_TEST_NUM_RUNS_FACTOR).toBe(
      "${{ github.event.inputs.factor || '4' }}",
    );
    const files = scannedPropertyFiles();
    const { shards } = planPropertyShards(files, factor, undefined, budgetMs);
    const assigned = shards.flatMap((_, position) =>
      shardPropertyFiles(
        files.toReversed(),
        { index: position + 1, total: shards.length },
        factor,
        undefined,
        budgetMs,
      ).map(({ file }) => file),
    );
    expect(assigned.toSorted()).toEqual(
      files.map(({ file }) => file).toSorted(),
    );
    expect(new Set(assigned).size).toBe(files.length);
  });

  test("an unmeasured file plans at most one shard of the plan's own budget", () => {
    const budget = 28 * MINUTE_MS;
    const stated = makePropertyFile(
      "packages/core/src/docx/stated.test.ts",
      12 * MINUTE_MS,
    );
    const measured = makePropertyFile("packages/core/src/docx/m.test.ts");
    expect(
      propertyShardTimings(
        [stated, measured],
        factor,
        { [measured.file]: 9 },
        budget,
      ),
    ).toEqual({
      timings: { [stated.file]: budget, [measured.file]: 9 * factor },
      unmeasured: [stated.file],
    });
    const { shards, loads } = planPropertyShards(
      [stated, measured],
      factor,
      { [measured.file]: 9 },
      budget,
    );
    expect(shards).toEqual([new Set([stated.file]), new Set([measured.file])]);
    expect(loads).toEqual([budget, 9 * factor]);
  });

  test(
    "a plan loads no shard past its budget and places every file once, or refuses a measured file over it",
    async () => {
      const budget = 28 * MINUTE_MS;
      await assertProperty(
        fc.property(
          fc.array(
            fc.record({
              measuredMinutes: fc.option(fc.integer({ min: 1, max: 40 }), {
                nil: undefined,
              }),
              statedMinutes: fc.integer({ min: 1, max: 15 }),
            }),
            { minLength: 1, maxLength: 12 },
          ),
          (specs) => {
            const files = specs.map(({ statedMinutes }, index) =>
              makePropertyFile(
                `packages/core/src/docx/p${String(index)}.test.ts`,
                statedMinutes * MINUTE_MS,
              ),
            );
            const measured: Record<string, number> = {};
            for (const [index, { measuredMinutes }] of specs.entries()) {
              const file = files.at(index)?.file;
              if (file !== undefined && measuredMinutes !== undefined)
                measured[file] = (measuredMinutes * MINUTE_MS) / factor;
            }
            const planned = () =>
              planPropertyShards(files, factor, measured, budget);
            if (
              specs.some(
                ({ measuredMinutes }) =>
                  measuredMinutes !== undefined &&
                  measuredMinutes * MINUTE_MS > budget,
              )
            ) {
              expect(planned).toThrow("on their own");
              return;
            }
            const { shards, loads } = planned();
            expect(loads.filter((load) => load > budget)).toEqual([]);
            const placed = shards.flatMap((shard) => Array.from(shard));
            expect(placed.toSorted()).toEqual(
              files.map(({ file }) => file).toSorted(),
            );
          },
        ),
        { numRuns: 100, id: "continuous-plan-fits-budget" },
      );
    },
    propertyTestTimeout(5_000),
  );

  test("the two heaviest files never share a shard past the budget, and a file over it is refused", () => {
    const budget = 28 * MINUTE_MS;
    const apply = makePropertyFile("packages/docx-core/src/ops/apply.test.ts");
    const tables = makePropertyFile(
      "packages/docx-core/src/ops/tables.test.ts",
    );
    const rest = Array.from({ length: 40 }, (_, index) =>
      makePropertyFile(`packages/core/src/docx/f${String(index)}.test.ts`),
    );
    const measured = {
      [apply.file]: (21 * MINUTE_MS) / factor,
      [tables.file]: (19 * MINUTE_MS) / factor,
      ...Object.fromEntries(rest.map(({ file }) => [file, MINUTE_MS / factor])),
    };
    const { shards, loads } = planPropertyShards(
      [apply, tables, ...rest],
      factor,
      measured,
      budget,
    );
    expect(Math.max(...loads)).toBeLessThanOrEqual(budget);
    expect(
      shards.some((shard) => shard.has(apply.file) && shard.has(tables.file)),
    ).toBe(false);
    expect(() =>
      planPropertyShards(
        [apply],
        factor,
        { [apply.file]: budget / factor + 1 },
        budget,
      ),
    ).toThrow("on their own");
  });

  test("every shard's log and timings reach the report and the refresh", () => {
    expect(job.strategy["fail-fast"]).toBe(false);
    const suite = stepOf(job, "fuzz") as {
      run: string;
      env: Record<string, string>;
    };
    expect(suite.run).toContain(
      '--timings "test-results/property-timings-${PROPERTY_SHARD}.json"',
    );
    expect(suite.run).toContain("tee test-results/property-fuzz.log");
    expect(suite.env.PROPERTY_SHARD).toBe("${{ matrix.shard }}");
    expect(suite.env.PROPERTY_SHARD_COUNT).toBe("${{ strategy.job-total }}");
    const uploads = job.steps.filter(
      (step: { uses?: string }) =>
        step.uses?.startsWith("actions/upload-artifact@") === true,
    );
    expect(
      uploads.map((step: { if: string; with: Record<string, string> }) => [
        step.if,
        step.with.name,
        step.with.path,
      ]),
    ).toEqual([
      [
        "always()",
        "property-timings-${{ github.run_id }}-${{ matrix.shard }}",
        "test-results/property-timings-${{ matrix.shard }}.json",
      ],
      [
        "always() && steps.fuzz.outcome != 'success' && steps.fuzz.outcome != 'skipped'",
        "continuous-fuzz-property-${{ matrix.shard }}",
        "test-results/property-fuzz.log",
      ],
    ]);
    const report = workflow.jobs["report"];
    expect(report.needs).toContain("property-plan");
    expect(report.needs).toContain("property-fuzz");
    const steps = JSON.stringify(report.steps);
    expect(steps).toContain("--artifact-root fuzz-results");
    expect(steps).toContain(
      "--log-pattern 'continuous-fuzz-property-*/property-fuzz.log'",
    );
  });
});
