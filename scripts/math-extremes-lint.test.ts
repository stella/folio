/** Wiring test for the math-extremes lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-math-extremes(no-spread-arguments)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return output.split(RULE_MARKER).length - 1;
};

describe("math extremes", () => {
  test("rejects every way of passing an array as the argument list", () => {
    expect(lintFixture("math-extremes.invalid.ts")).toBe(5);
  });

  test("accepts fixed argument lists and the folding helpers", () => {
    expect(lintFixture("math-extremes.valid.ts")).toBe(0);
  });
});
