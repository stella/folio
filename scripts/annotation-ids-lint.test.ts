/** Wiring test for the annotation-id truthiness lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-annotation-ids(no-annotation-id-truthiness)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return output.split(RULE_MARKER).length - 1;
};

describe("annotation ids", () => {
  test("rejects every truthiness test on an annotation id", () => {
    expect(lintFixture("annotation-ids.invalid.ts")).toBe(5);
  });

  test("accepts absence tests, id lists and named ids", () => {
    expect(lintFixture("annotation-ids.valid.ts")).toBe(0);
  });
});
