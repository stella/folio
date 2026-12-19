/** Wiring test for the base64-owner lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-base64(no-hand-rolled-base64)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return output.split(RULE_MARKER).length - 1;
};

describe("base64 owner", () => {
  test("rejects every spelling of a hand-rolled encoder", () => {
    expect(lintFixture("base64-owner.invalid.ts")).toBe(3);
  });

  test("accepts the owner and leaves decoding alone", () => {
    expect(lintFixture("base64-owner.valid.ts")).toBe(0);
  });
});
