import { expect, setDefaultTimeout, test } from "bun:test";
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
