import { expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";

import config from "../oxlint.config";
import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";

test(
  "fixture lint clears only its fixture ignore and preserves the production rule and warning policy",
  () => {
    const result = expectExited(
      runChild(
        [
          "bun",
          "-e",
          'import config from "./oxlint.config.ts"; console.log(JSON.stringify(config))',
        ],
        {
          cwd: fileURLToPath(new URL("../", import.meta.url)),
          env: { ...process.env, FOLIO_LINT_PROFILE: "fixtures" },
        },
      ),
    );
    expect(result.exitCode, result.stderr).toBe(0);
    const fixtureConfig = JSON.parse(result.stdout);
    const { ignorePatterns: productionIgnores, ...productionPolicy } = config;
    const { ignorePatterns: fixtureIgnores, ...fixturePolicy } = fixtureConfig;
    expect(productionIgnores).toContain("test/__fixtures__/**");
    expect(fixtureIgnores).toEqual(
      productionIgnores.filter((pattern) => pattern !== "test/__fixtures__/**"),
    );
    expect(fixturePolicy).toEqual(productionPolicy);
  },
  subprocessTestTimeout(),
);

test("fixture self-tests use the shared Bun invocation", () => {
  const root = fileURLToPath(new URL("../", import.meta.url));
  const tests = [...new Bun.Glob("scripts/*.test.ts").scanSync({ cwd: root })];
  let invocations = 0;
  for (const filename of tests) {
    const source = readFileSync(`${root}/${filename}`, "utf8");
    if (source.includes("runLintFixtures(")) invocations += 1;
    if (filename === "scripts/oxlint-fixtures-config.test.ts") continue;
    if (
      source.includes('"__fixtures__"') ||
      source.includes('"test/__fixtures__/')
    ) {
      expect(source, filename).not.toContain('"--no-script"');
    }
  }
  expect(invocations).toBeGreaterThan(0);
});
