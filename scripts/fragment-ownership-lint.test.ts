/** Wiring test for the page-fragment ownership lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-fragment-ownership(no-direct-page-fragment-push)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return output.split(RULE_MARKER).length - 1;
};

describe("page fragment ownership", () => {
  test("rejects direct page fragment insertion", () => {
    expect(lintFixture("fragment-ownership.invalid.ts")).toBe(1);
  });

  test("accepts paginator-owned insertion", () => {
    expect(lintFixture("fragment-ownership.valid.ts")).toBe(0);
  });
});
