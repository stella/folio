/** Wiring test for the lint rule that keeps every property run awaited. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-async-properties(awaited-runs)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(
    path.join("test", "__fixtures__", "async-properties", fixture),
  );
  const output = `${result.stdout}${result.stderr}`;
  expect(output).not.toContain("Failed to load");
  expect(output).not.toContain("Failed to parse");
  return output.split(RULE_MARKER).length - 1;
};

describe("awaited property runs", () => {
  test("rejects a run whose promise is dropped", () => {
    expect(lintFixture("dropped.invalid.ts")).toBe(6);
  });

  test("accepts awaited, returned and expected runs", () => {
    expect(lintFixture("awaited.valid.ts")).toBe(0);
  });
});
