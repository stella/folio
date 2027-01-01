#!/usr/bin/env bun
/**
 * UI style ownership check and baseline generator for folio across:
 *   1. Oxlint (`packages/ * /src/** /*.{ts,tsx}`) -> scripts/ui-style-oxlint-baseline.json
 *   2. Stylelint CSS (`packages/** /*.css`)      -> scripts/ui-style-css-baseline.json
 *   3. Vue templates (`packages/** /*.vue`)      -> 0 hits (no baseline rows)
 *
 * Modes:
 *   bun scripts/lint-ui-styles.ts --check  CI gate (default)
 *   bun scripts/lint-ui-styles.ts --write  regenerate baseline files from current tree
 */
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import stylelint from "stylelint";
import { z } from "zod";

import {
  checkStylelintBaseline,
  type StylelintJsonFileResult,
} from "@stll/oxlint-plugin/stylelint-ui-styles";
import { scanVueFiles } from "@stll/oxlint-plugin/template-classes/vue";

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const OXLINT_BASELINE_REL = "scripts/ui-style-oxlint-baseline.json";
const CSS_BASELINE_REL = "scripts/ui-style-css-baseline.json";
const OXLINT_BASELINE_PATH = path.join(REPO_ROOT, OXLINT_BASELINE_REL);
const CSS_BASELINE_PATH = path.join(REPO_ROOT, CSS_BASELINE_REL);
const STYLELINT_CONFIG = path.join(REPO_ROOT, "stylelint.config.mjs");

export const UI_STYLE_OXLINT_RULES = [
  "no-raw-backdrop-filter/no-raw-backdrop-filter",
  "no-raw-shadow/no-raw-shadow",
  "text-scale/text-scale",
  "no-raw-easing/no-raw-easing",
  "no-adhoc-loader/no-adhoc-loader",
  "no-thinned-neutral/no-thinned-neutral",
] as const;

const UI_STYLE_RULE_SET: ReadonlySet<string> = new Set(UI_STYLE_OXLINT_RULES);

export type BaselineRow = {
  rule: string;
  file: string;
  count: number;
  reason: string;
};

const compareCodeUnit = (left: string, right: string): number => {
  if (left < right) {
    return -1;
  }
  return left > right ? 1 : 0;
};

const toRepoRel = (rootDir: string, filePath: string): string =>
  path.relative(rootDir, path.resolve(rootDir, filePath)).replaceAll("\\", "/");

export const buildCssBaselineRows = (
  results: readonly StylelintJsonFileResult[],
  rootDir: string = REPO_ROOT,
): BaselineRow[] => {
  const counts = new Map<string, number>();
  const blocked: string[] = [];

  for (const fileResult of results) {
    const rel =
      fileResult.source === undefined
        ? "<unknown>"
        : toRepoRel(rootDir, fileResult.source);
    for (const invalid of fileResult.invalidOptionWarnings ?? []) {
      blocked.push(`${rel}:1 [invalid-option] ${invalid.text}`);
    }
    for (const parseError of fileResult.parseErrors ?? []) {
      blocked.push(
        `${rel}:${parseError.line ?? 1} [parse-error] ${parseError.text ?? "Stylelint parse error"}`,
      );
    }
    for (const warning of fileResult.warnings) {
      if (!warning.rule.startsWith("stll/")) {
        blocked.push(
          `${rel}:${warning.line} [${warning.rule}] ${warning.text}`,
        );
        continue;
      }
      const key = `${rel}\0${warning.rule}`;
      counts.set(key, (counts.get(key) ?? 0) + 1);
    }
  }

  if (blocked.length > 0) {
    throw new Error(
      `Refusing to write ${CSS_BASELINE_REL}: non-stll/* CSS finding(s):\n  ${blocked.join("\n  ")}`,
    );
  }

  return [...counts.entries()]
    .map(([key, count]) => {
      const sep = key.indexOf("\0");
      return {
        rule: key.slice(sep + 1),
        file: key.slice(0, sep),
        count,
        reason: "Legacy CSS value predating UI style ownership adoption.",
      };
    })
    .toSorted(
      (left, right) =>
        compareCodeUnit(left.rule, right.rule) ||
        compareCodeUnit(left.file, right.file),
    );
};

const measureOxlintUiStyles = (): BaselineRow[] => {
  const dir = mkdtempSync(path.join(tmpdir(), "folio-ui-styles-"));
  const report = path.join(dir, "report.json");
  try {
    const proc = Bun.spawnSync(
      [
        process.execPath,
        "lint",
        "--no-script",
        "-c",
        "oxlint.config.ts",
        "--format",
        "json",
        "--output-file",
        report,
        "packages",
      ],
      {
        cwd: REPO_ROOT,
        env: { ...process.env, FOLIO_LINT_PROFILE: "ui-styles" },
        stderr: "pipe",
      },
    );
    if (proc.exitCode !== 0 && proc.exitCode !== 1) {
      throw new Error(`bun lint failed: ${proc.stderr.toString()}`);
    }
    const parsed = z
      .object({
        diagnostics: z.array(
          z.object({ code: z.string(), filename: z.string() }),
        ),
      })
      .parse(JSON.parse(readFileSync(report, "utf8")));
    const counts = new Map<string, number>();
    for (const { code, filename } of parsed.diagnostics) {
      const match = /^([a-z0-9-]+)\(([a-z0-9-]+)\)$/u.exec(code);
      if (match?.[1] === undefined || match[2] === undefined) {
        continue;
      }
      const rule = `${match[1]}/${match[2]}`;
      if (!UI_STYLE_RULE_SET.has(rule)) {
        continue;
      }
      const rel = toRepoRel(REPO_ROOT, filename);
      const key = `${rel}\0${rule}`;
      counts.set(key, (counts.get(key) ?? 0) + 1);
    }
    return [...counts.entries()]
      .map(([key, count]) => {
        const sep = key.indexOf("\0");
        return {
          rule: key.slice(sep + 1),
          file: key.slice(0, sep),
          count,
          reason:
            "Legacy UI style utility predating UI style ownership adoption.",
        };
      })
      .toSorted(
        (left, right) =>
          compareCodeUnit(left.rule, right.rule) ||
          compareCodeUnit(left.file, right.file),
      );
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
};

const loadOxlintBaseline = (): BaselineRow[] =>
  z
    .array(
      z.object({
        rule: z.string(),
        file: z.string(),
        count: z.number().int().positive(),
        reason: z.string().min(1),
      }),
    )
    .parse(JSON.parse(readFileSync(OXLINT_BASELINE_PATH, "utf8")));

export const checkOxlintBaseline = (
  current: readonly BaselineRow[],
  baseline: readonly BaselineRow[] = loadOxlintBaseline(),
): string[] => {
  const currentMap = new Map(
    current.map((row) => [`${row.rule}\0${row.file}`, row.count]),
  );
  const baselineMap = new Map(
    baseline.map((row) => [`${row.rule}\0${row.file}`, row.count]),
  );
  const errors: string[] = [];

  for (const [key, count] of currentMap) {
    const expected = baselineMap.get(key) ?? 0;
    const sep = key.indexOf("\0");
    const rule = key.slice(0, sep);
    const file = key.slice(sep + 1);
    if (count > expected) {
      errors.push(
        `${file} [${rule}]: count ${count} exceeds baseline ${expected}`,
      );
    }
  }
  for (const [key, expected] of baselineMap) {
    const actual = currentMap.get(key) ?? 0;
    const sep = key.indexOf("\0");
    const rule = key.slice(0, sep);
    const file = key.slice(sep + 1);
    if (actual < expected) {
      errors.push(
        `${file} [${rule}]: count dropped (${actual} < baseline ${expected}); run \`bun scripts/lint-ui-styles.ts --write\``,
      );
    }
  }
  return errors;
};

if (import.meta.main) {
  const writeMode = process.argv.includes("--write");
  const cssFiles = [
    ...new Bun.Glob("packages/**/*.css").scanSync({ cwd: REPO_ROOT }),
  ]
    .filter(
      (f) => !/\/(?:dist|generated|vendor|node_modules)\/|\.min\.css$/u.test(f),
    )
    .toSorted(compareCodeUnit);
  const vueFiles = [
    ...new Bun.Glob("packages/**/*.vue").scanSync({ cwd: REPO_ROOT }),
  ]
    .filter((f) => !/\/(?:dist|node_modules)\//u.test(f))
    .toSorted(compareCodeUnit);

  const [cssResult, vueFindings] = await Promise.all([
    stylelint.lint({
      cwd: REPO_ROOT,
      files: cssFiles,
      configFile: STYLELINT_CONFIG,
    }),
    scanVueFiles({ rootDir: REPO_ROOT, files: vueFiles }),
  ]);

  if (writeMode) {
    const oxlintRows = measureOxlintUiStyles();
    const cssRows = buildCssBaselineRows(cssResult.results, REPO_ROOT);
    writeFileSync(
      OXLINT_BASELINE_PATH,
      `${JSON.stringify(oxlintRows, null, 2)}\n`,
    );
    writeFileSync(CSS_BASELINE_PATH, `${JSON.stringify(cssRows, null, 2)}\n`);
    console.log(
      `Wrote ${oxlintRows.length} Oxlint rows (${oxlintRows.reduce((s, r) => s + r.count, 0)} hits) and ${cssRows.length} CSS rows (${cssRows.reduce((s, r) => s + r.count, 0)} hits).`,
    );
    process.exit(0);
  }

  const errors: string[] = [];
  errors.push(...checkOxlintBaseline(measureOxlintUiStyles()));
  for (const finding of checkStylelintBaseline({
    rootDir: REPO_ROOT,
    baselineFile: CSS_BASELINE_REL,
    results: cssResult.results,
  })) {
    errors.push(
      `${finding.file}:${finding.line} [${finding.rule}] ${finding.text}`,
    );
  }
  for (const finding of vueFindings) {
    errors.push(
      `${finding.file}:${finding.line} [${finding.rule}] ${finding.text}`,
    );
  }

  if (errors.length > 0) {
    for (const err of errors) {
      console.error(err);
    }
    console.error(
      `\nUI style ownership check failed with ${errors.length} finding(s).`,
    );
    process.exit(1);
  }
}
