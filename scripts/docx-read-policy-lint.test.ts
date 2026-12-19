/** Wiring test for the DOCX archive read policy lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-docx-read-policy(read-under-policy)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  expect(output).not.toContain("Failed to load");
  return output.split(RULE_MARKER).length - 1;
};

describe("DOCX archive read policy", () => {
  test("rejects package reads outside the policy", () => {
    expect(lintFixture("docx-read-policy.invalid.ts")).toBe(3);
  });

  test("accepts package reads under the DOCX policy", () => {
    expect(lintFixture("docx-read-policy.valid.ts")).toBe(0);
  });
});
