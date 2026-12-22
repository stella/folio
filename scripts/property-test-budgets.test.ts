/**
 * A property test must state its own wall-clock budget once it can run long:
 * because it awaits per generated case, or because it raises `numRuns` above
 * fast-check's default.
 *
 * Bun kills a test at 5 s unless it says otherwise, and the nightly sweep sets
 * `PROPERTY_TEST_NUM_RUNS_FACTOR=10`, so every property runs ten times the
 * cases against whatever budget it declared. A synchronous predicate at the
 * stock run count finishes well inside 5 s, but the same predicate run ten
 * times as often at night no longer does once someone raises its `numRuns`;
 * an awaiting property can drift past 5 s on a single case, since every case
 * saves and reparses a package.
 *
 * So a site needs a budget when it awaits, or when it passes `numRuns`
 * explicitly, whether as a literal or through the repo's `propertyConfig`
 * helper (which always sets one). Either way the budget must come from
 * `propertyTestTimeout`, per test or once for the file: a plain number pins
 * PR CI and leaves the nightly run the same wall clock for ten times the work.
 * A property that starts child processes states `subprocessTestTimeout`
 * instead, which the same factor scales.
 *
 * Every `fc.assert` / `fc.check` also takes its parameters from
 * `propertyConfig` (or runs through `assertProperty`, which does), so every
 * property gets the per-commit seed, the replay line and the nightly factor.
 */

import { panic } from "better-result";
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import { existsSync, readFileSync } from "node:fs";
import path from "node:path";
import type { CallExpression } from "oxc-parser";

import { scanTestTimeout } from "../test/scan-timeout";
import timings from "./ci-test-timings.json";
import {
  createLineIndex,
  type Node,
  parseSourceModule,
  type Program,
  staticMemberName,
  walkAst,
} from "./lib/oxc-ast";
import { ROOT_TEST_DIRS } from "./property-areas";

const REPO_ROOT = path.resolve(import.meta.dir, "..");

/**
 * Several guards here read the same property files. A syntax tree depends only
 * on the file name and its text, so each distinct text is parsed once. Files
 * without fast-check are read by one guard and not kept.
 */
const parsedPrograms = new Map<string, { text: string; program: Program }>();
const programOf = (file: string, text: string): Program => {
  const known = parsedPrograms.get(file);
  if (known?.text === text) return known.program;
  const { program } = parseSourceModule(file, text);
  if (text.includes("fc.")) parsedPrograms.set(file, { text, program });
  return program;
};

/**
 * Every directory the property planner runs property files from: the
 * packages and the root test directories it declares, which its own test
 * holds to every root directory with a property driver.
 */
const SCANNED_ROOTS = ["packages", ...ROOT_TEST_DIRS] as const;
const BUDGET_HELPER = "propertyTestTimeout";
const SUBPROCESS_BUDGET_HELPER = "subprocessTestTimeout";
const RUN_COUNT_HELPER = "propertyConfig";
const ASSERT_HELPERS = new Set(["assertProperty", "assertPinnedProperty"]);
const FAST_CHECK_DRIVERS = new Set(["assert", "sample", "check"]);
const TEST_CALLEES = new Set(["test", "it"]);
const REQUIRED_TIMEOUT_HEADROOM = 0.25;

setDefaultTimeout(scanTestTimeout(120_000));

/** The name a `.name` access reads; `[name]` and other callees have none. */
const dotName = (node: Node): string | undefined =>
  node.type === "MemberExpression" && !node.computed
    ? staticMemberName(node)
    : undefined;

/** `fc.assert(...)`, `fc.sample(...)`, `fc.check(...)`. */
const callsFastCheck = (node: CallExpression): boolean =>
  FAST_CHECK_DRIVERS.has(dotName(node.callee) ?? "") &&
  node.callee.type === "MemberExpression" &&
  node.callee.object.type === "Identifier" &&
  node.callee.object.name === "fc";

/** `assertProperty(...)`: `fc.assert` through `propertyConfig`. */
const callsAssertHelper = (node: CallExpression): boolean =>
  node.callee.type === "Identifier" && ASSERT_HELPERS.has(node.callee.name);

const drivesFastCheck = (node: CallExpression): boolean =>
  callsFastCheck(node) || callsAssertHelper(node);

/** Whether `node` calls the function named `name` directly. */
const callsNamed = (
  node: Node | undefined,
  name: string,
): node is CallExpression =>
  node?.type === "CallExpression" &&
  node.callee.type === "Identifier" &&
  node.callee.name === name;

/** `test(...)`, `it(...)`, and their `.each` / `.skip` / `.failing` forms. */
const isTestExpression = (expression: Node): boolean => {
  if (expression.type === "Identifier")
    return TEST_CALLEES.has(expression.name);
  if (expression.type === "MemberExpression" && !expression.computed)
    return isTestExpression(expression.object);
  if (expression.type === "CallExpression")
    return isTestExpression(expression.callee);
  // An optional chain is the access or call it wraps.
  if (expression.type === "ChainExpression")
    return isTestExpression(expression.expression);
  return false;
};
const isTestCall = (node: Node): node is CallExpression =>
  node.type === "CallExpression" && isTestExpression(node.callee);

const isAsyncTest = (call: CallExpression): boolean => {
  const body = call.arguments[1];
  if (
    body === undefined ||
    (body.type !== "ArrowFunctionExpression" &&
      body.type !== "FunctionExpression")
  ) {
    return false;
  }
  return body.async;
};

/**
 * `fc.assert(property, { numRuns: 40 })` or `fc.assert(property,
 * propertyConfig({ numRuns: 40 }))`. `propertyConfig` always establishes a
 * `numRuns` (100 by default), so any call through it counts as raising one
 * even when the literal it wraps omits the field.
 */
const passesNumRuns = (call: CallExpression): boolean => {
  if (callsAssertHelper(call)) return true;
  const params = call.arguments.at(1);
  if (params === undefined) return false;
  if (params.type === "CallExpression") {
    return callsNamed(params, RUN_COUNT_HELPER);
  }
  return (
    params.type === "ObjectExpression" &&
    params.properties.some(
      (property) =>
        property.type === "Property" &&
        property.kind === "init" &&
        !property.method &&
        !property.computed &&
        property.key.type === "Identifier" &&
        property.key.name === "numRuns",
    )
  );
};

/** Resolve literal or constant numeric budgets without evaluating test code. */
const budgetDeclarations = (program: Program) => {
  const constants = new Map<string, Node[]>();
  walkAst(program, (node, ancestors) => {
    const list = ancestors.at(-1);
    if (
      node.type === "VariableDeclarator" &&
      node.id.type === "Identifier" &&
      node.init &&
      list?.type === "VariableDeclaration" &&
      // `await using` carries TypeScript's const flag too.
      (list.kind === "const" || list.kind === "await using")
    ) {
      const existing = constants.get(node.id.name);
      if (existing) existing.push(node.init);
      else constants.set(node.id.name, [node.init]);
    }
  });
  const numericValue = (
    expression: Node,
    resolving = new Set<string>(),
  ): number | undefined => {
    if (expression.type === "Literal") {
      const { value } = expression;
      return typeof value === "number" ? value : undefined;
    }
    if (expression.type === "ParenthesizedExpression")
      return numericValue(expression.expression, resolving);
    if (expression.type === "UnaryExpression") {
      const operand = numericValue(expression.argument, resolving);
      if (operand === undefined) return undefined;
      if (expression.operator === "-") return -operand;
      if (expression.operator === "+") return operand;
      return undefined;
    }
    if (expression.type !== "Identifier" || resolving.has(expression.name))
      return undefined;
    const declarations = constants.get(expression.name);
    const initializer =
      declarations?.length === 1 ? declarations.at(0) : undefined;
    if (initializer === undefined) return undefined;
    return numericValue(initializer, new Set([...resolving, expression.name]));
  };
  const positiveNumber = (argument: Node): boolean => {
    const value = numericValue(argument);
    return value !== undefined && Number.isFinite(value) && value > 0;
  };
  const validBudget = (expression: Node | undefined): boolean => {
    // Its children and its own work, each a stated positive number.
    if (callsNamed(expression, SUBPROCESS_BUDGET_HELPER))
      return (
        expression.arguments.length <= 2 &&
        expression.arguments.every((argument) => positiveNumber(argument))
      );
    if (
      !callsNamed(expression, BUDGET_HELPER) ||
      expression.arguments.length !== 1
    )
      return false;
    const argument = expression.arguments.at(0);
    if (argument === undefined) return false;
    const value = numericValue(argument);
    return value !== undefined && Number.isFinite(value) && value > 0;
  };
  let fileBudget: "absent" | "valid" | "invalid" = "absent";
  for (const statement of program.body) {
    if (
      statement.type !== "ExpressionStatement" ||
      !callsNamed(statement.expression, "setDefaultTimeout")
    )
      continue;
    const call = statement.expression;
    if (fileBudget === "invalid") continue;
    const timeout = call.arguments.at(0);
    const usesHelper =
      callsNamed(timeout, BUDGET_HELPER) ||
      callsNamed(timeout, SUBPROCESS_BUDGET_HELPER);
    if (!usesHelper) {
      fileBudget = "absent";
      continue;
    }
    fileBudget = validBudget(timeout) ? "valid" : "invalid";
  }
  const validTestBudget = (testCall: CallExpression): boolean => {
    if (fileBudget === "invalid") return false;
    if (testCall.arguments.length >= 3)
      return validBudget(testCall.arguments.at(-1));
    return fileBudget === "valid";
  };
  return validTestBudget;
};

/**
 * The workspace symlinks under `packages/<name>/node_modules/@stll` point back
 * at the packages; the walk reads the real sources, never those copies.
 */
const testFiles = (): string[] =>
  SCANNED_ROOTS.flatMap((root) =>
    [
      ...new Bun.Glob("**/*.{ts,tsx}").scanSync({
        cwd: path.join(REPO_ROOT, root),
        dot: true,
        onlyFiles: true,
      }),
    ]
      .map((file) => `${root}/${file.replaceAll("\\", "/")}`)
      .filter((file) => !/(?:^|\/)node_modules\//.test(file))
      .filter((file) => /\.test\.tsx?$/.test(file)),
  ).toSorted();

const readFileText = (file: string): string | undefined =>
  existsSync(file)
    ? // A byte-order mark is not source text.
      readFileSync(file, "utf8").replace(/^\uFEFF/u, "")
    : undefined;

type BudgetRequiringSite = { site: string; declaresBudget: boolean };

const budgetRequiringSites = (
  file: string,
  sourceText: string,
): BudgetRequiringSite[] => {
  const program = programOf(file, sourceText);
  const lineOf = createLineIndex(sourceText);
  const validTestBudget = budgetDeclarations(program);
  const sites: BudgetRequiringSite[] = [];
  walkAst(program, (node, ancestors) => {
    if (node.type !== "CallExpression" || !drivesFastCheck(node)) return;
    const enclosingTest = isTestCall(node)
      ? node
      : ancestors.findLast((ancestor) => isTestCall(ancestor));
    if (
      enclosingTest?.type === "CallExpression" &&
      (isAsyncTest(enclosingTest) || passesNumRuns(node))
    ) {
      const { line } = lineOf(node.start);
      sites.push({
        site: `${file}:${String(line + 1)}`,
        declaresBudget: validTestBudget(enclosingTest),
      });
    }
  });
  return sites;
};

/**
 * `fc.assert(...)` / `fc.check(...)` calls whose parameters do not come from
 * `propertyConfig(...)`: they would miss the per-commit seed, the replay line
 * and the nightly factor.
 */
const bypassingSites = (file: string, sourceText: string): string[] => {
  const program = programOf(file, sourceText);
  const lineOf = createLineIndex(sourceText);
  const sites: string[] = [];
  walkAst(program, (node) => {
    if (
      node.type === "CallExpression" &&
      callsFastCheck(node) &&
      dotName(node.callee) !== "sample"
    ) {
      const configured = callsNamed(node.arguments.at(1), RUN_COUNT_HELPER);
      if (!configured) {
        const { line } = lineOf(node.start);
        sites.push(`${file}:${String(line + 1)}`);
      }
    }
  });
  return sites;
};

/** Nested configuration evaluates the pinned-seed guard before its assertion helper. */
const nestedConfigurationSites = (
  file: string,
  sourceText: string,
): string[] => {
  const program = programOf(file, sourceText);
  const lineOf = createLineIndex(sourceText);
  const sites: string[] = [];
  walkAst(program, (node) => {
    if (node.type === "CallExpression" && callsAssertHelper(node)) {
      let params = node.arguments.at(1);
      while (params?.type === "ParenthesizedExpression")
        params = params.expression;
      if (callsNamed(params, RUN_COUNT_HELPER)) {
        const { line } = lineOf(node.start);
        sites.push(`${file}:${String(line + 1)}`);
      }
    }
  });
  return sites;
};

const scanRepository = (): BudgetRequiringSite[] =>
  testFiles().flatMap((file) => {
    const sourceText = readFileText(path.join(REPO_ROOT, file));
    if (sourceText === undefined) panic(`Cannot read ${file}.`);
    return sourceText.includes("fc.")
      ? budgetRequiringSites(file, sourceText)
      : [];
  });

type TimingEntry = { file: string; durationMs: number };

/**
 * A one-test file gives the timing baseline an unambiguous test budget. Keep a
 * quarter of that budget free for runner variance instead of letting a known
 * duration approach Bun's hard timeout.
 */
const insufficientHeadroom = (
  entries: readonly TimingEntry[],
  readSource: (file: string) => string | undefined,
): string[] =>
  entries.flatMap(({ file, durationMs }) => {
    const sourceText = readSource(file);
    if (sourceText === undefined) return [];
    const program = programOf(file, sourceText);
    const topLevelTests = program.body.filter(
      (statement) =>
        statement.type === "ExpressionStatement" &&
        isTestCall(statement.expression),
    );
    let testCalls = 0;
    walkAst(program, (node) => {
      if (isTestCall(node)) testCalls += 1;
    });
    if (topLevelTests.length !== 1 || testCalls !== 1) return [];

    const budgetMatch =
      /setDefaultTimeout\(propertyTestTimeout\(([\d_]+)\)\)/.exec(sourceText);
    if (budgetMatch === null) return [];
    const budgetMs = Number((budgetMatch[1] as string).replaceAll("_", ""));
    const maximumDurationMs = budgetMs * (1 - REQUIRED_TIMEOUT_HEADROOM);
    return durationMs > maximumDurationMs
      ? [
          `${file} takes ${String(durationMs)}ms, exceeding ${String(maximumDurationMs)}ms ` +
            `of its ${String(budgetMs)}ms property budget`,
        ]
      : [];
  });

describe("property test budgets", () => {
  test("flags a measured single-property file without timeout headroom", () => {
    const file = "probe.property.test.ts";
    const source =
      'setDefaultTimeout(propertyTestTimeout(120_000));\ntest("property", () => {});';
    const readSource = (candidate: string) =>
      candidate === file ? source : undefined;
    expect(
      insufficientHeadroom(
        [
          { file, durationMs: 90_000 },
          { file, durationMs: 90_001 },
        ],
        readSource,
      ),
    ).toEqual([
      "probe.property.test.ts takes 90001ms, exceeding 90000ms of its 120000ms property budget",
    ]);
  });

  test("invalid fixture budgets cannot acquire a declared allowance", () => {
    const fixture = "test/__fixtures__/property-test-budgets.invalid.ts";
    const source = readFileText(path.join(REPO_ROOT, fixture));
    if (source === undefined) panic("Cannot read invalid budget fixture.");
    const sites = budgetRequiringSites(fixture, source);
    expect(sites).toHaveLength(8);
    expect(sites.every(({ declaresBudget }) => !declaresBudget)).toBe(true);
  });

  test("invalid explicit budgets override a valid file default", () => {
    const body = "() => { fc.assert(p, propertyConfig()); }";
    for (const budget of [
      "propertyTestTimeout()",
      "propertyTestTimeout(NaN)",
      "propertyTestTimeout(1e999)",
      "propertyTestTimeout('30000')",
      "propertyTestTimeout(0)",
      "propertyTestTimeout(-1)",
      "propertyTestTimeout(dynamicBudget)",
      "'propertyTestTimeout(30_000)'",
      "30_000",
    ]) {
      expect(
        budgetRequiringSites(
          "probe.ts",
          `setDefaultTimeout(propertyTestTimeout(30_000));
 test("x", ${body}, ${budget});`,
        ),
      ).toEqual([{ site: "probe.ts:2", declaresBudget: false }]);
    }
  });

  test("every supported test registration form rejects an invalid budget", () => {
    for (const callee of [
      "test",
      "it",
      "test.skip",
      "test.failing",
      "test.each([1])",
      "it.each([1])",
      "test.concurrent.each([1])",
    ]) {
      expect(
        budgetRequiringSites(
          "probe.ts",
          `${callee}("x", () => { fc.assert(p, propertyConfig()); }, propertyTestTimeout(NaN));`,
        ),
      ).toEqual([{ site: "probe.ts:1", declaresBudget: false }]);
      expect(
        budgetRequiringSites(
          "probe.ts",
          `${callee}("x", () => { fc.assert(p, propertyConfig()); }, propertyTestTimeout(30_000));`,
        ),
      ).toEqual([{ site: "probe.ts:1", declaresBudget: true }]);
      expect(
        budgetRequiringSites(
          "probe.ts",
          `setDefaultTimeout(propertyTestTimeout(15_000));
${callee}("x", () => { fc.assert(p, propertyConfig()); });`,
        ),
      ).toEqual([{ site: "probe.ts:2", declaresBudget: true }]);
    }
  });

  test("a property that starts children may state the subprocess budget", () => {
    const body = "() => { fc.assert(p, propertyConfig()); }";
    for (const [budget, declaresBudget] of [
      ["subprocessTestTimeout()", true],
      ["subprocessTestTimeout(RUNS)", true],
      ["subprocessTestTimeout(1, 30_000)", true],
      ["subprocessTestTimeout(0)", false],
      ["subprocessTestTimeout(dynamicRuns)", false],
      ["subprocessTestTimeout(1, 2, 3)", false],
    ] as const) {
      expect(
        budgetRequiringSites(
          "probe.ts",
          `const RUNS = 12;\ntest("x", ${body}, ${budget});`,
        ),
      ).toEqual([{ site: "probe.ts:2", declaresBudget }]);
    }
    expect(
      budgetRequiringSites(
        "probe.ts",
        `setDefaultTimeout(subprocessTestTimeout());\ntest("x", ${body});`,
      ),
    ).toEqual([{ site: "probe.ts:2", declaresBudget: true }]);
  });

  test("a scaled own budget overrides a plain example-test default", () => {
    expect(
      budgetRequiringSites(
        "probe.ts",
        `setDefaultTimeout(scanTestTimeout(120_000));
      test("x", () => { fc.assert(p, propertyConfig()); }, propertyTestTimeout(30_000));`,
      ),
    ).toEqual([{ site: "probe.ts:2", declaresBudget: true }]);
  });

  test("numeric constants resolve while cyclic or ambiguous budgets refuse", () => {
    const body = "() => { fc.assert(p, propertyConfig()); }";
    expect(
      budgetRequiringSites(
        "probe.ts",
        `const BASE = 30_000; const BUDGET = BASE; test("x", ${body}, propertyTestTimeout(BUDGET));`,
      ),
    ).toEqual([{ site: "probe.ts:1", declaresBudget: true }]);
    for (const declarations of [
      "const BASE = BUDGET; const BUDGET = BASE;",
      "const BASE = NaN;",
      "const BASE = '30000';",
      "const BASE = 30_000; { const BASE = 15_000; }",
    ])
      expect(
        budgetRequiringSites(
          "probe.ts",
          `${declarations} test("x", ${body}, propertyTestTimeout(BASE));`,
        ),
      ).toEqual([{ site: "probe.ts:1", declaresBudget: false }]);
  });

  test("reads where a budget-requiring site states its budget", () => {
    const body =
      "async () => { await fc.assert(p, propertyConfig({ numRuns: 40 })); }";
    expect(
      budgetRequiringSites(
        "probe.ts",
        `test("x", ${body}, propertyTestTimeout(30_000));`,
      ),
    ).toEqual([{ site: "probe.ts:1", declaresBudget: true }]);
    expect(
      budgetRequiringSites(
        "probe.ts",
        `setDefaultTimeout(propertyTestTimeout(30_000));\ntest("x", ${body});`,
      ),
    ).toEqual([{ site: "probe.ts:2", declaresBudget: true }]);
    expect(budgetRequiringSites("probe.ts", `test("x", ${body});`)).toEqual([
      { site: "probe.ts:1", declaresBudget: false },
    ]);
    // A bare number pins PR CI and leaves the nightly sweep unscaled.
    expect(
      budgetRequiringSites("probe.ts", `test("x", ${body}, 30_000);`),
    ).toEqual([{ site: "probe.ts:1", declaresBudget: false }]);
    // A synchronous property is a pure predicate at the default run count.
    expect(
      budgetRequiringSites(
        "probe.ts",
        'test("x", () => { fc.assert(p, {}); });',
      ),
    ).toEqual([]);
    // Raising `numRuns` above the default multiplies the nightly wall clock
    // even without an `await`, so a sync site needs a budget too.
    expect(
      budgetRequiringSites(
        "probe.ts",
        'test("x", () => { fc.assert(p, { numRuns: 2000 }); });',
      ),
    ).toEqual([{ site: "probe.ts:1", declaresBudget: false }]);
    expect(
      budgetRequiringSites(
        "probe.ts",
        'test("x", () => { fc.assert(p, propertyConfig({ numRuns: 2000 })); }, propertyTestTimeout(30_000));',
      ),
    ).toEqual([{ site: "probe.ts:1", declaresBudget: true }]);
    // `propertyConfig` sets `numRuns` even called bare, so it always counts.
    expect(
      budgetRequiringSites(
        "probe.ts",
        'test("x", () => { fc.assert(p, propertyConfig()); });',
      ),
    ).toEqual([{ site: "probe.ts:1", declaresBudget: false }]);
  });

  test("scans the real sources, not the workspace symlinks", () => {
    const files = testFiles();
    expect(files.filter((file) => file.includes("/node_modules/"))).toEqual([]);
    expect(
      SCANNED_ROOTS.filter(
        (root) => !files.some((file) => file.startsWith(`${root}/`)),
      ),
    ).toEqual([]);
    expect(scanRepository().length).toBeGreaterThan(0);
  });

  test("reads which properties bypass propertyConfig", () => {
    expect(
      bypassingSites("probe.ts", "fc.assert(p, { numRuns: 4 });\nfc.check(p);"),
    ).toEqual(["probe.ts:1", "probe.ts:2"]);
    expect(
      bypassingSites(
        "probe.ts",
        "fc.assert(p, propertyConfig());\nassertProperty(p, {});\nassertPinnedProperty(p, {});",
      ),
    ).toEqual([]);
  });

  test("every fc.assert and fc.check takes its parameters from propertyConfig", () => {
    const bypassing = testFiles().flatMap((file) => {
      const sourceText = readFileText(path.join(REPO_ROOT, file));
      if (sourceText === undefined) panic(`Cannot read ${file}.`);
      return sourceText.includes("fc.") ? bypassingSites(file, sourceText) : [];
    });
    expect(bypassing).toEqual([]);
  });

  test("detects nested assertion configuration while accepting raw options and fast-check drivers", () => {
    for (const helper of ASSERT_HELPERS) {
      for (const config of [
        "propertyConfig()",
        "propertyConfig({ numRuns: 100 })",
        "(propertyConfig())",
      ]) {
        expect(
          nestedConfigurationSites(
            "probe.ts",
            `${helper}(property, ${config});`,
          ),
        ).toEqual(["probe.ts:1"]);
      }
      expect(
        nestedConfigurationSites(
          "probe.ts",
          `${helper}(property);\n${helper}(property, {});\n${helper}(property, { numRuns: 100 });`,
        ),
      ).toEqual([]);
    }
    expect(
      nestedConfigurationSites(
        "probe.ts",
        "fc.assert(property, propertyConfig({ numRuns: 100 }));\nfc.check(property, propertyConfig());",
      ),
    ).toEqual([]);
    expect(
      nestedConfigurationSites(
        "probe.ts",
        '// assertProperty(property, propertyConfig());\nconst example = "assertPinnedProperty(property, propertyConfig())";',
      ),
    ).toEqual([]);
  });

  test("assertion helpers take raw options so pinned seeds replay before configuration", () => {
    const nested = testFiles().flatMap((file) => {
      const sourceText = readFileText(path.join(REPO_ROOT, file));
      if (sourceText === undefined) panic(`Cannot read ${file}.`);
      return nestedConfigurationSites(file, sourceText);
    });
    expect(nested).toEqual([]);
  });

  test("every budget-requiring site declares propertyTestTimeout", () => {
    const undeclared = scanRepository()
      .filter(({ declaresBudget }) => !declaresBudget)
      .map(
        ({ site }) => `${site} needs a stated budget with no ${BUDGET_HELPER}`,
      );
    expect(undeclared).toEqual([]);
  });

  test("measured single-property files retain 25% timeout headroom", () => {
    const entries = Object.entries(timings).map(([file, durationMs]) => ({
      file,
      durationMs,
    }));
    const violations = insufficientHeadroom(entries, (file) =>
      readFileText(path.join(REPO_ROOT, file)),
    );
    expect(violations).toEqual([]);
  });
});
