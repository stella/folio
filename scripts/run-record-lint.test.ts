/** Wiring tests for the source run-record restoration rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-run-record(restore-source-run-record)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = result.stdout + result.stderr;
  return {
    exitCode: result.exitCode,
    findings: output.split(RULE_MARKER).length - 1,
  };
};

describe("source run-record restoration", () => {
  test("rejects missing, mismatched, and cross-switch-arm restoration", () => {
    expect(lintFixture("run-record-metadata.invalid.ts")).toEqual({
      exitCode: 1,
      findings: 7,
    });
  });

  test("accepts source restoration and fresh runs without source marks", () => {
    expect(lintFixture("run-record-metadata.valid.ts")).toEqual({
      exitCode: 0,
      findings: 0,
    });
  });
});
