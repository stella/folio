#!/usr/bin/env bun
/**
 * Run the property tests of the areas a change touches at a raised run count.
 *
 * PR CI runs every property at its own `numRuns` (factor 1) inside the main
 * test step. A property that fails on a few percent of seeds can pass there and
 * redden unrelated changes later, so the manual proof reruns the property files of the
 * areas the branch touched with `PROPERTY_TEST_NUM_RUNS_FACTOR` raised (5 by
 * default): a change to `packages/core/src/compare/**` searches the compare
 * properties five times as hard, and nothing else pays for it.
 *
 * An area is `<package>/<first directory under src>` (`core/ai-edits`,
 * `core/compare`, `docx-core/markdown`, ...), plus the couplings below where
 * one directory's code is exercised by another's properties. Changed source
 * selects areas; a changed property file runs itself, and a change to
 * test/property-seeds/ runs the test file named by each changed seed file.
 *
 * Usage:
 *   bun scripts/property-areas.ts [--base <ref>] [--factor <n>] [--dry-run]
 *   bun scripts/property-areas.ts --all            (every property file)
 *   bun scripts/property-areas.ts --shard 1/4      (one partition of the selection)
 *   bun scripts/property-areas.ts --all --plan     (the extended shard matrix)
 *   bun scripts/property-areas.ts --all --plan --budget 28
 *   bun scripts/property-areas.ts --all --shard 1/4 --timings <file>
 *
 * Shards come from the measured planner in scripts/ci-test-shard-plan.ts. A
 * file weighs its measured time per unit of factor
 * (scripts/property-test-timings.json) times the factor, or, when unmeasured,
 * its stated base budgets times the factor, capped at one shard. `--plan`
 * picks the fewest `--all` shards whose longest planned load fits the shard
 * budget (`--budget` minutes, EXTENDED_PROPERTY_SHARD_BUDGET_MS by default),
 * and refuses a file that cannot fit one shard alone; `--all --shard` checks
 * that its job runs exactly that plan. A planned load is the shard's serial
 * test time, so its two batch workers only finish earlier. `--timings`
 * records each file's measured time per unit of factor so the timing refresh
 * can keep the plan current.
 *
 * `--base` (default `origin/main`) is diffed from its merge base with HEAD.
 * `--factor` defaults to `PROPERTY_TEST_NUM_RUNS_FACTOR`, else 5 for a change
 * and 1 for `--all` (the extended proof sets the variable). `--dry-run` prints the
 * selection without running it.
 */

import { panic } from "better-result";
import { $ } from "bun";
import {
  appendFileSync,
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  writeFileSync,
} from "node:fs";
import { builtinModules } from "node:module";
import path from "node:path";
import type { CallExpression } from "oxc-parser";

import { subprocessBudgetBaseMs } from "../test/subprocess";
import {
  assignTestShards,
  planTestShards,
  shardLoads,
  type TestTimings,
} from "./ci-test-shard-plan";
import { changedTestFiles, junitFileTimings } from "./ci-test-shards";
import { type Node, nodeText, parseSourceModule, walkAst } from "./lib/oxc-ast";
import { PROPERTY_RUNNERS } from "./lib/property-runners";
import measuredPropertyTimings from "./property-test-timings.json";

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const PACKAGES_DIR = path.join(REPO_ROOT, "packages");
export const ROOT_TEST_DIRS = ["scripts", "tests", "parity"] as const;
const PROPERTY_FILE = /\.test\.tsx?$/;

/**
 * Changed-path prefixes whose code another area's properties exercise, on top
 * of the area the path itself belongs to.
 */
export const COUPLINGS: readonly {
  prefix: string;
  areas: readonly string[];
}[] = [
  // Shared boundaries are exercised by the actual ZIP and document serializers.
  {
    prefix: "packages/utf8-boundaries/src/",
    areas: ["docx-core/zip", "core/utils"],
  },
  // The comparison's internals live under internal/compare.
  { prefix: "packages/core/src/internal/compare/", areas: ["core/compare"] },
  // Whole-story revision resolution backs accept/reject in the reviewer and
  // the editor: the tracked-resolution and headless-review properties drive it.
  {
    prefix: "packages/core/src/internal/",
    areas: ["core/ai-edits", "core/prosemirror"],
  },
  // Tracked changes are ProseMirror marks resolved by the same commands.
  { prefix: "packages/core/src/prosemirror/", areas: ["core/ai-edits"] },
  // Both markdown readers share the docx-core compiler.
  { prefix: "packages/docx-core/src/markdown/", areas: ["core/markdown"] },
  { prefix: "packages/core/src/markdown/", areas: ["docx-core/markdown"] },
  // The comparison saves and reopens through the docx reader and writer.
  { prefix: "packages/core/src/docx/serializer/", areas: ["core/compare"] },
];

type PropertyFile = {
  area: string;
  packageDir: string;
  file: string;
  weightMs: number;
  /** The workload modes from {@link PROPERTY_MODE_ENV} the file reads. */
  modes?: readonly string[];
};

/**
 * Environment switches that change a property file's workload. Recorded
 * timings come from runs without them, so a run that sets one plans the files
 * that read it from their stated budgets.
 */
export const PROPERTY_MODE_ENV = ["FOLIO_DOCUMENT_OPS_RANDOM"] as const;

const modesOf = (text: string) =>
  PROPERTY_MODE_ENV.filter((name) => text.includes(name));

/** The modes this run sets. */
export const activePropertyModes = (
  env: Record<string, string | undefined> = process.env,
) => PROPERTY_MODE_ENV.filter((name) => (env[name] ?? "") !== "");

/** Recorded timings that describe this run's workload. */
export const measuredForModes = (
  files: readonly PropertyFile[],
  modes: readonly string[],
  measured: TestTimings = measuredPropertyTimings,
): TestTimings => {
  const changed = new Set(
    files
      .filter((file) => file.modes?.some((mode) => modes.includes(mode)))
      .map(({ file }) => file),
  );
  return Object.fromEntries(
    Object.entries(measured).filter(([file]) => !changed.has(file)),
  );
};

const PROPERTY_WORKERS = 2;
type PropertyBatch = { packageDir: string; files: PropertyFile[] };

/** Split a package's serial test workload without changing its selected files. */
export const propertyBatches = (
  selected: readonly PropertyFile[],
): PropertyBatch[] => {
  const byPackage = new Map<string, PropertyFile[]>();
  for (const entry of selected) {
    const files = byPackage.get(entry.packageDir);
    if (files) files.push(entry);
    else byPackage.set(entry.packageDir, [entry]);
  }
  return [...byPackage].flatMap(([packageDir, files]) => {
    const batchCount = Math.min(PROPERTY_WORKERS, files.length);
    const batchSize = Math.ceil(files.length / batchCount);
    return Array.from({ length: batchCount }, (_, batch) => ({
      packageDir,
      files: files.slice(batch * batchSize, (batch + 1) * batchSize),
    }));
  });
};

/** Keep process concurrency bounded and retain every batch's failure status. */
export const runPropertyBatches = async (
  batches: readonly PropertyBatch[],
  run: (batch: PropertyBatch) => Promise<number>,
): Promise<number[]> => {
  const queue = batches.values();
  const exitCodes: number[] = [];
  const worker = async () => {
    for (const batch of queue) exitCodes.push(await run(batch));
  };
  await Promise.all(
    Array.from({ length: Math.min(PROPERTY_WORKERS, batches.length) }, worker),
  );
  return exitCodes;
};

const walk = (dir: string): string[] =>
  readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
    if (entry.name === "node_modules" || entry.name.startsWith(".")) return [];
    const absolute = path.join(dir, entry.name);
    return entry.isDirectory() ? walk(absolute) : [absolute];
  });

// A scheduling estimate, not a measured duration or a changed test timeout.
// Synchronous properties without a declared budget use Bun's 5-second default.
const DEFAULT_PROPERTY_WEIGHT_MS = 5_000;

const callName = (expression: Node): string | undefined => {
  if (expression.type === "Identifier") return expression.name;
  if (expression.type === "MemberExpression" && !expression.computed)
    return callName(expression.object);
  if (expression.type === "CallExpression") return callName(expression.callee);
  return undefined;
};

const enclosingTest = (ancestors: readonly Node[]): Node | undefined =>
  ancestors.findLast(
    (ancestor) =>
      ancestor.type === "CallExpression" &&
      ["test", "it"].includes(callName(ancestor.callee) ?? ""),
  );

type PropertyFileProfileOptions = { file: string; text: string };

/** Derive scheduling weight from actual property drivers and their stated base budgets. */
export const propertyFileProfile = ({
  file,
  text,
}: PropertyFileProfileOptions) => {
  const { program } = parseSourceModule(file, text);
  const constants = new Map<string, Node[]>();
  const drivers: Node[] = [];
  const budgets: CallExpression[] = [];
  const defaults: CallExpression[] = [];
  const ancestry = new Map<Node, readonly Node[]>();
  walkAst(program, (node, ancestors) => {
    const parent = ancestors.at(-1);
    if (
      node.type === "VariableDeclarator" &&
      node.id.type === "Identifier" &&
      node.init !== null &&
      parent?.type === "VariableDeclaration" &&
      // `await using` bindings carry TypeScript's const flag as well.
      (parent.kind === "const" || parent.kind === "await using")
    ) {
      const existing = constants.get(node.id.name);
      if (existing) existing.push(node.init);
      else constants.set(node.id.name, [node.init]);
    }
    if (node.type === "CallExpression") {
      const { callee } = node;
      if (
        (callee.type === "Identifier" && PROPERTY_RUNNERS.has(callee.name)) ||
        (callee.type === "MemberExpression" &&
          !callee.computed &&
          callee.object.type === "Identifier" &&
          callee.object.name === "fc" &&
          callee.property.type === "Identifier" &&
          (callee.property.name === "assert" ||
            callee.property.name === "check"))
      ) {
        drivers.push(node);
        ancestry.set(node, [...ancestors]);
      }
      if (
        callee.type === "Identifier" &&
        (callee.name === "propertyTestTimeout" ||
          callee.name === "subprocessTestTimeout")
      ) {
        budgets.push(node);
        ancestry.set(node, [...ancestors]);
      }
      if (callee.type === "Identifier" && callee.name === "setDefaultTimeout")
        defaults.push(node);
    }
  });
  if (drivers.length === 0)
    return { drivers: 0, weightMs: 0, missingBudgets: 0 };

  const numericBudget = (
    expression: Node,
    resolving = new Set<string>(),
  ): number => {
    let value: number;
    const literal = expression.type === "Literal" ? expression.value : null;
    if (typeof literal === "number") value = literal;
    else if (expression.type === "ParenthesizedExpression")
      return numericBudget(expression.expression, resolving);
    else if (expression.type === "Identifier") {
      const definitions = constants.get(expression.name);
      const definition =
        definitions?.length === 1 ? definitions.at(0) : undefined;
      if (!definition || resolving.has(expression.name))
        return panic(
          `Cannot derive property budget in ${file}: ${nodeText(text, expression)}`,
        );
      return numericBudget(
        definition,
        new Set([...resolving, expression.name]),
      );
    } else {
      return panic(
        `Cannot derive property budget in ${file}: ${nodeText(text, expression)}`,
      );
    }
    if (!Number.isFinite(value) || value <= 0)
      return panic(
        `Property budget must be finite and positive in ${file}: ${String(value)}`,
      );
    return value;
  };
  let missingBudgets = 0;
  const timeoutBudget = (call: CallExpression): number => {
    // A property that starts children states their hang guards and its own work.
    if (
      call.callee.type === "Identifier" &&
      call.callee.name === "subprocessTestTimeout"
    ) {
      const [children, ownWork] = call.arguments;
      return subprocessBudgetBaseMs(
        children === undefined ? undefined : numericBudget(children),
        ownWork === undefined ? undefined : numericBudget(ownWork),
      );
    }
    const argument = call.arguments.at(0);
    if (argument === undefined) {
      missingBudgets += 1;
      return DEFAULT_PROPERTY_WEIGHT_MS;
    }
    return numericBudget(argument);
  };
  const stated = new Map<Node, number>();
  // Validate every declared helper call, including calls not used by a property.
  for (const call of budgets) stated.set(call, timeoutBudget(call));
  let defaultBudget = DEFAULT_PROPERTY_WEIGHT_MS;
  for (const call of defaults) {
    const argument = call.arguments.at(0);
    if (argument === undefined)
      return panic(`Missing default property budget in ${file}`);
    defaultBudget =
      argument.type === "CallExpression" && stated.has(argument)
        ? (stated.get(argument) ??
          panic(`Missing profiled property budget in ${file}`))
        : numericBudget(argument);
  }
  const testBudgets = new Map<Node, number>();
  for (const [call, budget] of stated) {
    const owner = enclosingTest(ancestry.get(call) ?? []);
    if (owner !== undefined) {
      if (testBudgets.has(owner))
        return panic(`Multiple property budgets in one test in ${file}`);
      testBudgets.set(owner, budget);
    }
  }
  let weightMs = 0;
  for (const driver of drivers) {
    const owner = enclosingTest(ancestry.get(driver) ?? []);
    weightMs +=
      owner === undefined
        ? defaultBudget
        : (testBudgets.get(owner) ?? defaultBudget);
  }
  if (!Number.isFinite(weightMs) || weightMs <= 0)
    return panic(
      `Property scheduling weight must be finite and positive in ${file}`,
    );
  return { drivers: drivers.length, weightMs, missingBudgets };
};

const profileProperty = (file: string) => {
  const text = readFileSync(file, "utf8");
  const profile = {
    ...propertyFileProfile({ file, text }),
    modes: modesOf(text),
  };
  if (profile.missingBudgets > 0)
    console.warn(
      `${file}: ${String(profile.missingBudgets)} missing property budget arguments; scheduling uses Bun's 5000ms default estimate.`,
    );
  return profile;
};

/** `packages/<pkg>/src/<segment>/...` → `<pkg>/<segment>`; a file directly under src → `<pkg>`. */
export const areaOf = (repoPath: string): string | undefined => {
  const match = /^packages\/([^/]+)\/src\/(?:([^/]+)\/)?/.exec(repoPath);
  if (match === null) return undefined;
  return match[2] === undefined ? match[1] : `${match[1]}/${match[2]}`;
};

const packagePropertyFiles = (pkg: string): PropertyFile[] => {
  const src = path.join(PACKAGES_DIR, pkg, "src");
  if (!existsSync(src)) return [];
  const files = walk(src);
  return files
    .filter((file) => PROPERTY_FILE.test(file))
    .flatMap((file) => {
      const profile = profileProperty(file);
      if (profile.drivers === 0) return [];
      const repoPath = path.relative(REPO_ROOT, file).replaceAll("\\", "/");
      return {
        area: areaOf(repoPath) ?? panic(`No area for ${repoPath}`),
        packageDir: `packages/${pkg}`,
        file: repoPath,
        weightMs: profile.weightMs,
        modes: profile.modes,
      };
    })
    .toSorted((a, b) => a.file.localeCompare(b.file));
};

/** Every package and root test file that drives a fast-check property. */
export const propertyFiles = (): PropertyFile[] => {
  const packages = readdirSync(PACKAGES_DIR).flatMap(packagePropertyFiles);
  const rootTests = ROOT_TEST_DIRS.flatMap((root) =>
    walk(path.join(REPO_ROOT, root))
      .filter((file) => PROPERTY_FILE.test(file))
      .flatMap((file) => {
        const profile = profileProperty(file);
        if (profile.drivers === 0) return [];
        return {
          area: root,
          packageDir: ".",
          file: path.relative(REPO_ROOT, file).replaceAll("\\", "/"),
          weightMs: profile.weightMs,
          modes: profile.modes,
        };
      }),
  );
  return [...packages, ...rootTests].toSorted((a, b) =>
    a.file.localeCompare(b.file),
  );
};

const CODE_FILE = /\.[cm]?[jt]sx?$/u;
const DECLARATION_FILE = /\.d\.[cm]?ts$/u;
const transpilerLoader = (file: string): "js" | "jsx" | "ts" | "tsx" => {
  const extension = path.extname(file).replace(/^\.[cm]?/u, "");
  return extension === "js" || extension === "jsx" || extension === "tsx"
    ? extension
    : "ts";
};

/**
 * Every runtime import a planned property file cannot load, as
 * `<importer>: <specifier>`. The runner starts `bun test` in the file's
 * `packageDir`, but Bun resolves each import from the importing file's own
 * directory: a file under the repository's root test directories loads only
 * the packages the root manifest declares, however many workspaces use them.
 * The scan follows the file's in-repository imports, as the test would load
 * them; type-only imports never load and are not followed.
 */
export const unrunnablePropertyImports = (
  files: readonly Pick<PropertyFile, "file" | "packageDir">[],
  repoRoot = REPO_ROOT,
): string[] => {
  const failures = new Set<string>();
  const transpilers = new Map<string, Bun.Transpiler>();
  const scanned = new Set<string>();
  const pending: string[] = [];
  const relative = (file: string) =>
    path.relative(repoRoot, file).replaceAll("\\", "/");
  for (const { file, packageDir } of files) {
    const absolute = path.join(repoRoot, file);
    const fromPackage = path.relative(
      path.join(repoRoot, packageDir),
      absolute,
    );
    if (fromPackage.startsWith("..") || path.isAbsolute(fromPackage))
      failures.add(`${file}: planned to run from ${packageDir}`);
    pending.push(absolute);
  }
  while (pending.length > 0) {
    const importer = pending.pop();
    if (importer === undefined || scanned.has(importer)) continue;
    scanned.add(importer);
    const loader = transpilerLoader(importer);
    let transpiler = transpilers.get(loader);
    if (transpiler === undefined) {
      transpiler = new Bun.Transpiler({ loader });
      transpilers.set(loader, transpiler);
    }
    let imports: ReturnType<Bun.Transpiler["scanImports"]>;
    try {
      imports = transpiler.scanImports(
        readFileSync(importer, "utf8").replace(/^#![^\n]*\n/u, ""),
      );
    } catch {
      failures.add(`${relative(importer)}: source could not be scanned`);
      continue;
    }
    for (const { path: specifier } of imports) {
      if (
        specifier.startsWith("bun:") ||
        specifier.startsWith("node:") ||
        builtinModules.includes(specifier)
      )
        continue;
      let resolved: string;
      try {
        resolved = Bun.resolveSync(specifier, path.dirname(importer));
      } catch {
        failures.add(`${relative(importer)}: ${specifier}`);
        continue;
      }
      const inRepository = relative(resolved);
      if (
        path.isAbsolute(resolved) &&
        !inRepository.startsWith("../") &&
        !inRepository.split("/").includes("node_modules") &&
        CODE_FILE.test(resolved) &&
        !DECLARATION_FILE.test(resolved)
      )
        pending.push(resolved);
    }
  }
  return [...failures].toSorted();
};

/** The areas a set of changed repo paths touches. */
export const touchedAreas = (changed: readonly string[]): Set<string> => {
  const areas = new Set<string>();
  for (const file of changed) {
    // A test file is not code under test: a changed property file reruns
    // itself (selectPropertyFiles), a changed example test nothing more.
    if (PROPERTY_FILE.test(file)) continue;
    const own = areaOf(file);
    if (own !== undefined) areas.add(own);
    for (const root of ROOT_TEST_DIRS) {
      if (file.startsWith(`${root}/`)) areas.add(root);
    }
    for (const { prefix, areas: coupled } of COUPLINGS) {
      if (file.startsWith(prefix)) for (const area of coupled) areas.add(area);
    }
  }
  return areas;
};

/**
 * The property files to rerun for a change: its areas' files, any changed
 * property file, and, when the pinned seeds change, the files they name.
 */
export const selectPropertyFiles = (
  changed: readonly string[],
  all: readonly PropertyFile[],
): PropertyFile[] => {
  const areas = touchedAreas(changed);
  const named = changedTestFiles(changed);
  return all.filter(({ area, file }) => areas.has(area) || named.has(file));
};

type PropertyShard = { index: number; total: number };

/**
 * Planned measured load per extended shard. Measured file times leave out
 * checkout, install and process start, so the shard's job keeps a fifth of its
 * timeout-minutes free (scripts/property-areas.test.ts checks the workflow).
 */
export const EXTENDED_PROPERTY_SHARD_BUDGET_MS = 120 * 60_000;

/**
 * Each file's planned time at a run factor: its measured time per unit of
 * factor when recorded, else its stated base budgets. An unmeasured estimate
 * never plans past one shard of the plan's budget, so a new file runs alone
 * until it is measured.
 */
export const propertyShardTimings = (
  files: readonly PropertyFile[],
  factor: number,
  measured: TestTimings = measuredPropertyTimings,
  budget = EXTENDED_PROPERTY_SHARD_BUDGET_MS,
) => {
  const timings: TestTimings = {};
  const unmeasured: string[] = [];
  for (const file of files) {
    if (!Number.isFinite(file.weightMs) || file.weightMs <= 0)
      return panic(
        `Property scheduling weight must be finite and positive: ${file.file}`,
      );
    const perFactor = measured[file.file];
    if (perFactor === undefined) {
      unmeasured.push(file.file);
      timings[file.file] = Math.min(Math.ceil(file.weightMs * factor), budget);
    } else timings[file.file] = Math.ceil(perFactor * factor);
  }
  return { timings, unmeasured };
};

/** One partition of the selection, assigned by the shared shard planner. */
export const shardPropertyFiles = (
  files: readonly PropertyFile[],
  { index, total }: PropertyShard,
  factor = 1,
  measured: TestTimings = measuredPropertyTimings,
  budget = EXTENDED_PROPERTY_SHARD_BUDGET_MS,
): PropertyFile[] => {
  if (
    !Number.isSafeInteger(total) ||
    total < 1 ||
    !Number.isSafeInteger(index) ||
    index < 1 ||
    index > total
  )
    return panic(
      "Property shard must be an integer index/total with 1 ≤ index ≤ total.",
    );
  const { timings } = propertyShardTimings(files, factor, measured, budget);
  const assigned = assignTestShards(
    files.map(({ file }) => file),
    total,
    timings,
  ).at(index - 1);
  if (!assigned) return panic("Requested property shard is unavailable");
  return files
    .filter(({ file }) => assigned.has(file))
    .toSorted((a, b) => a.file.localeCompare(b.file));
};

/** The fewest `--all` shards whose longest planned load fits the budget. */
export const planPropertyShards = (
  files: readonly PropertyFile[],
  factor: number,
  measured: TestTimings = measuredPropertyTimings,
  budget = EXTENDED_PROPERTY_SHARD_BUDGET_MS,
) => {
  const { timings, unmeasured } = propertyShardTimings(
    files,
    factor,
    measured,
    budget,
  );
  const shards = planTestShards(
    files.map(({ file }) => file),
    timings,
    budget,
  );
  return { shards, loads: shardLoads(shards, timings), unmeasured };
};

const parseArgs = (argv: readonly string[]) => {
  let base = "origin/main";
  let factor: number | undefined;
  let dryRun = false;
  let all = false;
  let plan = false;
  let timings: string | undefined;
  let shard: PropertyShard | undefined;
  let budgetMinutes: number | undefined;
  for (let index = 0; index < argv.length; index += 1) {
    const arg = argv[index];
    if (arg === "--base") base = argv[++index] ?? base;
    else if (arg === "--factor") factor = Number(argv[++index]);
    else if (arg === "--dry-run") dryRun = true;
    else if (arg === "--all") all = true;
    else if (arg === "--plan") plan = true;
    else if (arg === "--timings") timings = argv[++index];
    else if (arg === "--budget") budgetMinutes = Number(argv[++index]);
    else if (arg === "--shard") {
      const parts = (argv[++index] ?? "").split("/");
      if (parts.length !== 2)
        return panic("Property shard must use index/total.");
      shard = { index: Number(parts.at(0)), total: Number(parts.at(1)) };
    } else throw new Error(`Unknown argument ${String(arg)}`);
  }
  const envFactor = process.env["PROPERTY_TEST_NUM_RUNS_FACTOR"];
  const defaultFactor = all ? 1 : 5;
  factor ??=
    envFactor === undefined || envFactor === ""
      ? defaultFactor
      : Number(envFactor);
  if (!Number.isFinite(factor) || factor < 1)
    throw new Error("the factor must be a number ≥ 1");
  if (plan && !all) throw new Error("--plan plans the --all selection");
  if (timings === "") throw new Error("--timings needs a file");
  if (
    budgetMinutes !== undefined &&
    (!Number.isFinite(budgetMinutes) || budgetMinutes <= 0)
  )
    throw new Error("--budget needs a positive number of minutes");
  const budget =
    budgetMinutes === undefined
      ? EXTENDED_PROPERTY_SHARD_BUDGET_MS
      : Math.round(budgetMinutes * 60_000);
  return { base, factor, dryRun, all, plan, timings, shard, budget };
};

const changedFiles = async (base: string): Promise<string[]> => {
  const mergeBase = (
    await $`git merge-base ${base} HEAD`.cwd(REPO_ROOT).text()
  ).trim();
  const diff = await $`git diff --name-only ${mergeBase} HEAD`
    .cwd(REPO_ROOT)
    .text();
  return diff.split("\n").filter((line) => line !== "");
};

const minutes = (ms: number) => (ms / 60_000).toFixed(1);

const main = async () => {
  if (process.argv[2] === "--current-package") {
    const cwd = process.cwd();
    if (path.dirname(cwd) !== PACKAGES_DIR)
      return panic("Run --current-package from a package directory.");
    const files = packagePropertyFiles(path.basename(cwd)).map(({ file }) =>
      path.relative(cwd, path.join(REPO_ROOT, file)),
    );
    if (files.length === 0)
      return panic("No property tests in the current package.");
    const run = await $`bun test ${files} ${process.argv.slice(3)}`.nothrow();
    process.exitCode = run.exitCode;
    return;
  }
  const { base, factor, dryRun, all, plan, timings, shard, budget } = parseArgs(
    process.argv.slice(2),
  );
  let selected: PropertyFile[];
  if (all) {
    selected = propertyFiles();
    console.log(
      `${String(selected.length)} property files at factor ${String(factor)}`,
    );
  } else {
    const changed = await changedFiles(base);
    selected = selectPropertyFiles(changed, propertyFiles());
    const areas = [...new Set(selected.map(({ area }) => area))];
    console.log(
      `${String(changed.length)} changed files vs ${base}; ${String(selected.length)} property files in ${String(areas.length)} areas at factor ${String(factor)}${areas.length > 0 ? `: ${areas.join(", ")}` : ""}`,
    );
  }
  const modes = activePropertyModes();
  if (timings !== undefined && modes.length > 0)
    panic(`--timings records the default workload; unset ${modes.join(", ")}`);
  const measured = measuredForModes(selected, modes);
  if (all && (plan || shard !== undefined)) {
    const planned = planPropertyShards(selected, factor, measured, budget);
    console.log(
      `Planned ${String(planned.shards.length)} property shards within ${minutes(budget)} min: ${planned.loads.map((load, index) => `${String(index + 1)}=${minutes(load)} min`).join(", ")}; ${String(planned.unmeasured.length)} unmeasured files planned from stated budgets`,
    );
    for (const file of planned.unmeasured) console.log(`  unmeasured: ${file}`);
    if (plan) {
      const matrix = JSON.stringify(
        planned.shards.map((_, index) => index + 1),
      );
      const output = process.env["GITHUB_OUTPUT"];
      if (output) appendFileSync(output, `property_shards=${matrix}\n`);
      else console.log(`property_shards=${matrix}`);
      return;
    }
    if (shard !== undefined && planned.shards.length !== shard.total)
      panic(
        `The plan has ${String(planned.shards.length)} property shards, the job runs ${String(shard.total)}`,
      );
  }
  if (shard !== undefined) {
    selected = shardPropertyFiles(selected, shard, factor, measured, budget);
    console.log(
      `Shard ${String(shard.index)}/${String(shard.total)}: ${String(selected.length)} property files`,
    );
  }
  const resultsDirectory = path.join(REPO_ROOT, "test-results");
  if (timings !== undefined) mkdirSync(resultsDirectory, { recursive: true });
  const recorded: TestTimings = {};
  // Written after every batch, so a shard cut off at its limit keeps the
  // measurements of the batches it finished.
  const writeTimings = (file: string) =>
    writeFileSync(
      file,
      `${JSON.stringify({ runId: process.env["GITHUB_RUN_ID"] ?? "local", timings: recorded }, null, 2)}\n`,
    );
  if (dryRun || selected.length === 0) {
    for (const { file } of selected) console.log(`  ${file}`);
  } else {
    // Two bounded workers can share one large package's property workload.
    // Stream progress and counterexamples so cancellation retains diagnostics.
    let batchIndex = 0;
    const exitCodes = await runPropertyBatches(
      propertyBatches(selected),
      async ({ packageDir, files }) => {
        const relative = files.map(({ file }) =>
          path.relative(packageDir, file),
        );
        const junitFile = path.join(
          resultsDirectory,
          `property-junit-${String(++batchIndex)}.xml`,
        );
        const reporter =
          timings === undefined
            ? []
            : ["--reporter=junit", `--reporter-outfile=${junitFile}`];
        const started = performance.now();
        console.log(
          `${packageDir}: starting ${String(files.length)} files: ${relative.join(", ")}`,
        );
        const run = await $`bun test ${reporter} ${relative} 2>&1`
          .cwd(path.join(REPO_ROOT, packageDir))
          .env({
            ...process.env,
            PROPERTY_TEST_NUM_RUNS_FACTOR: String(factor),
          })
          .nothrow();
        const seconds = ((performance.now() - started) / 1000).toFixed(1);
        console.log(
          `${packageDir}: ${String(files.length)} files in ${seconds}s, exit ${String(run.exitCode)}`,
        );
        if (timings !== undefined && existsSync(junitFile)) {
          // Recorded per unit of factor, so any run factor can plan from it.
          for (const [file, ms] of Object.entries(
            junitFileTimings(readFileSync(junitFile, "utf8"), packageDir),
          ))
            recorded[file] = Math.max(1, Math.round(ms / factor));
          writeTimings(timings);
        }
        return run.exitCode;
      },
    );
    // Set the code rather than exiting: output written to a pipe is flushed
    // asynchronously, and exiting here cut a failing run's log short.
    process.exitCode = exitCodes.every((code) => code === 0) ? 0 : 1;
  }
  if (timings !== undefined) writeTimings(timings);
};

if (import.meta.main) await main();
