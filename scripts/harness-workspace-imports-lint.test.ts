/** Wiring tests for runtime workspace imports in root Playwright and parity harnesses. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER =
  "folio-harness-workspaces(no-undeclared-workspace-runtime-import)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string): number => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  if (result.exitCode !== 0 && !output.includes(RULE_MARKER)) {
    throw new Error(
      `bun lint failed without the expected rule diagnostic:\n${output}`,
    );
  }
  return output.split(RULE_MARKER).length - 1;
};

describe("no-undeclared-workspace-runtime-import", () => {
  test("flags undeclared runtime imports across static, re-export, dynamic and require syntax", () => {
    expect(lintFixture("harness-workspace.invalid.ts")).toBe(6);
  });

  test("allows type-only imports, relative source imports and root-declared workspaces", () => {
    expect(lintFixture("harness-workspace.valid.ts")).toBe(0);
  });
});
