/** Wiring test for the model-union dispatch lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-union-dispatch(exhaustive-model-union-dispatch)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return output.split(RULE_MARKER).length - 1;
};

describe("model union dispatch", () => {
  test("rejects a chain of else-if over a union tag", () => {
    expect(lintFixture("union-dispatch.invalid.ts")).toBe(1);
  });

  test("accepts a switch, a chain that ends in a never check, and a two-way test", () => {
    expect(lintFixture("union-dispatch.valid.ts")).toBe(0);
  });
});
