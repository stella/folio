/** Wiring test for the cell span ownership lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-grid-span(read-through-owner)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return output.split(RULE_MARKER).length - 1;
};

describe("cell span ownership", () => {
  test("rejects a span read with a local default", () => {
    expect(lintFixture("grid-span.invalid.ts")).toBe(5);
  });

  test("accepts a span read through the owner", () => {
    expect(lintFixture("grid-span.valid.ts")).toBe(0);
  });
});
