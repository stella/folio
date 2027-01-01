import { describe, expect, setDefaultTimeout, test } from "bun:test";
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import stylelint from "stylelint";

import { scanVueFiles } from "@stll/oxlint-plugin/template-classes/vue";

import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";
import {
  type BaselineRow,
  buildCssBaselineRows,
  checkOxlintBaseline,
  UI_STYLE_OXLINT_RULES,
} from "./lint-ui-styles";

setDefaultTimeout(subprocessTestTimeout());

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const STYLELINT_CONFIG = path.join(REPO_ROOT, "stylelint.config.mjs");

describe("folio UI style ownership guards", () => {
  test.each([
    [
      "no-raw-backdrop-filter",
      'export const A = () => <div className="backdrop-blur-md" />;\n',
    ],
    [
      "no-raw-shadow",
      'export const A = () => <div className="shadow-[0_4px_12px_black]" />;\n',
    ],
    [
      "text-scale",
      'export const A = () => <span className="text-[13px]" />;\n',
    ],
    [
      "no-raw-easing",
      'export const A = () => <div className="ease-[cubic-bezier(0.22,1,0.36,1)]" />;\n',
    ],
    [
      "no-adhoc-loader",
      'export const A = () => <span className="animate-spin" />;\n',
    ],
    [
      "no-thinned-neutral",
      'export const A = () => <div className="bg-muted/40" />;\n',
    ],
  ])("Oxlint rejects %s in package source", (ruleName, source) => {
    const dir = mkdtempSync(path.join(tmpdir(), "folio-ui-ox-"));
    try {
      const file = path.join(dir, "sample.tsx");
      writeFileSync(file, source);
      const cfg = path.join(dir, "oxlint.config.json");
      writeFileSync(
        cfg,
        JSON.stringify({
          categories: { correctness: "off" },
          jsPlugins: [
            path.join(
              REPO_ROOT,
              `scripts/oxlint-presets/${ruleName}-plugin.mjs`,
            ),
          ],
          rules: { [`${ruleName}/${ruleName}`]: "error" },
        }),
      );
      const proc = expectExited(
        runChild([process.execPath, "lint", "--no-script", "-c", cfg, file], {
          cwd: dir,
        }),
      );
      expect(proc.exitCode).toBe(1);
      expect(proc.stdout + proc.stderr).toContain(ruleName);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test.each([
    ["stll/no-raw-backdrop-filter", ".a { backdrop-filter: blur(8px); }"],
    ["stll/no-raw-shadow", ".a { box-shadow: 0 2px 8px black; }"],
    ["stll/text-scale", ".a { font-size: 13px; }"],
    [
      "stll/no-raw-easing",
      ".a { transition-timing-function: cubic-bezier(0.22, 1, 0.36, 1); }",
    ],
  ])("Stylelint rejects %s outside owner CSS", async (rule, code) => {
    const res = await stylelint.lint({
      code,
      codeFilename: path.join(REPO_ROOT, "packages/react/src/styles/guard.css"),
      configFile: STYLELINT_CONFIG,
    });
    expect(res.errored).toBe(true);
    expect(res.results.flatMap((r) => r.warnings)).toEqual(
      expect.arrayContaining([expect.objectContaining({ rule })]),
    );
  });

  test("Vue template scanner rejects UI style violations", async () => {
    const dir = mkdtempSync(path.join(tmpdir(), "folio-ui-vue-"));
    try {
      const file = "Sample.vue";
      mkdirSync(dir, { recursive: true });
      writeFileSync(
        path.join(dir, file),
        '<template><div class="bg-muted/40 text-[13px]"></div></template>\n',
      );
      const hits = await scanVueFiles({ rootDir: dir, files: [file] });
      expect(hits.map((h) => h.rule).toSorted()).toEqual([
        "template-classes/no-thinned-neutral",
        "template-classes/text-scale",
      ]);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("CSS --write refuses non-stll/* findings", () => {
    expect(UI_STYLE_OXLINT_RULES).toHaveLength(6);
    expect(() =>
      buildCssBaselineRows(
        [
          {
            source: path.join(REPO_ROOT, "packages/react/src/styles/a.css"),
            warnings: [{ line: 1, rule: "color-no-hex", text: "hex" }],
          },
        ],
        REPO_ROOT,
      ),
    ).toThrow(/non-stll\/\*/u);
  });

  describe("checkOxlintBaseline", () => {
    const row: BaselineRow = {
      rule: "no-raw-shadow/no-raw-shadow",
      file: "packages/react/src/components/DocxEditor.tsx",
      count: 3,
      reason: "Legacy UI style utility predating UI style ownership adoption.",
    };
    const baseline: BaselineRow[] = [row];

    test("same count passes", () => {
      expect(checkOxlintBaseline(baseline, baseline)).toEqual([]);
    });

    test("one more hit in a listed file fails", () => {
      const errors = checkOxlintBaseline([{ ...row, count: 4 }], baseline);
      expect(errors).toEqual([
        "packages/react/src/components/DocxEditor.tsx [no-raw-shadow/no-raw-shadow]: count 4 exceeds baseline 3",
      ]);
    });

    test("one fewer hit in a listed file fails with the --write hint", () => {
      const errors = checkOxlintBaseline([{ ...row, count: 2 }], baseline);
      expect(errors).toEqual([
        "packages/react/src/components/DocxEditor.tsx [no-raw-shadow/no-raw-shadow]: count dropped (2 < baseline 3); run `bun scripts/lint-ui-styles.ts --write`",
      ]);
    });

    test("a hit in an unlisted file fails", () => {
      const errors = checkOxlintBaseline(
        [
          ...baseline,
          {
            rule: "text-scale/text-scale",
            file: "packages/react/src/components/NewPanel.tsx",
            count: 1,
            reason:
              "Legacy UI style utility predating UI style ownership adoption.",
          },
        ],
        baseline,
      );
      expect(errors).toEqual([
        "packages/react/src/components/NewPanel.tsx [text-scale/text-scale]: count 1 exceeds baseline 0",
      ]);
    });
  });
});
