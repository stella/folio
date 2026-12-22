/** Wiring tests for the replay oracle's import boundary. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-replay-oracle(public-imports-only)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string): number => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  if (result.exitCode !== 0 && !output.includes(RULE_MARKER)) {
    throw new Error(
      `bun lint failed without the expected rule diagnostic:\n${output}`,
    );
  }
  return output.split(RULE_MARKER).length - 1;
};

describe("public-imports-only", () => {
  test("flags engine, support and non-server imports, type-only, re-exported and dynamic ones included", () => {
    expect(lintFixture("replay-oracle.invalid.ts")).toBe(5);
  });

  test("allows the server entry point, better-result and Node built-ins", () => {
    expect(lintFixture("replay-oracle.valid.ts")).toBe(0);
  });
});
