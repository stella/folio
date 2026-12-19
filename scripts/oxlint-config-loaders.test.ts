import { expect, setDefaultTimeout, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";

setDefaultTimeout(subprocessTestTimeout());

test("Bun loads the plugin graph and reports the fixture rules", () => {
  const { exitCode, stdout, stderr } = runLintFixtures(
    "test/__fixtures__/identity-attributes.invalid.ts",
    "test/__fixtures__/reserved-values.invalid.ts",
  );
  expect(exitCode, stderr).toBe(1);
  const codes = [...stdout.matchAll(/"code":\s*"([^"]+)"/gu)].map(
    ([, rule]) => rule,
  );
  expect(new Set(codes)).toEqual(
    new Set([
      "folio-identity-attributes(no-prefix-resolved-identity-read)",
      "folio-reserved-values(no-bare-reserved-compare)",
    ]),
  );
});

test("Bun enforces runtime and test rules in a Bun test file", () => {
  const directory = mkdtempSync(path.join(tmpdir(), "folio-bun-rules-"));
  try {
    const file = path.join(directory, "rules.test.ts");
    const source = path.join(directory, "source.ts");
    writeFileSync(source, 'export const repeated = "x".repeat(-1);\n');
    writeFileSync(
      file,
      `import { test } from "bun:test";

test.only("example", () => { "x".repeat(-1); });
`,
    );
    const { exitCode, stdout, stderr } = runLintFixtures(file, source);
    expect(exitCode, stderr).toBe(1);
    expect(stdout.match(/bun\(no-negative-repeat-count\)/gu)).toHaveLength(2);
    expect(stdout).toContain("bun:test(no-focused-tests)");
  } finally {
    rmSync(directory, { recursive: true, force: true });
  }
});

test("Node resolves the repository plugins and their data imports", () => {
  const result = expectExited(
    runChild(
      [
        "node",
        "--import",
        "tsx",
        "--input-type=module",
        "--eval",
        `
    import config from "./oxlint.config.ts";
    for (const specifier of config.jsPlugins) {
      if (typeof specifier === "string" && specifier.startsWith("./")) {
        const { default: plugin } = await import(specifier);
        if (!plugin.rules) throw new TypeError(specifier);
      }
    }
  `,
      ],
      { cwd: path.resolve(import.meta.dir, "..") },
    ),
  );
  expect(result.exitCode, result.stderr).toBe(0);
});
