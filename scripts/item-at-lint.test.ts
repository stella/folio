/** Wiring test for the item-at lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-item-at(no-inline-item-at)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return output.split(RULE_MARKER).length - 1;
};

describe("item at", () => {
  test("rejects every inline read that panics on a missing item", () => {
    expect(lintFixture("item-at.invalid.ts")).toBe(6);
  });

  test("accepts the helper, plain reads and default values", () => {
    expect(lintFixture("item-at.valid.ts")).toBe(0);
  });
});
