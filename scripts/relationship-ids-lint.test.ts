/** Wiring test for the relationship-id lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-relationship-ids(no-empty-relationship-id)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return output.split(RULE_MARKER).length - 1;
};

describe("relationship ids", () => {
  test("rejects every spelling of an empty reference", () => {
    expect(lintFixture("relationship-ids.invalid.ts")).toBe(3);
  });

  test("accepts absence and references that name something", () => {
    expect(lintFixture("relationship-ids.valid.ts")).toBe(0);
  });
});
