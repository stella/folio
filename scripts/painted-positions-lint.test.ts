/** Wiring test for the painted-positions owner lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-painted-positions(position-attribute-owner)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return {
    hits: output.split(RULE_MARKER).length - 1,
    exitCode: result.exitCode,
  };
};

describe("painted positions owner", () => {
  test("rejects every spelling of a painted position outside the owner", () => {
    expect(lintFixture("painted-positions.invalid.ts").hits).toBe(11);
  });

  test("accepts the owner's readers, writers and selectors", () => {
    // A run that fails before linting prints no marker either.
    expect(lintFixture("painted-positions.valid.ts")).toEqual({
      hits: 0,
      exitCode: 0,
    });
  });
});
