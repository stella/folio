/** Wiring test for the save-package ownership lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-save-package(read-through-owner)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return output.split(RULE_MARKER).length - 1;
};

describe("save package ownership", () => {
  test("rejects a save entry that reads its package itself", () => {
    expect(lintFixture("save-package.invalid.ts")).toBe(1);
  });

  test("accepts a save entry that reads its package through the owner", () => {
    expect(lintFixture("save-package.valid.ts")).toBe(0);
  });
});
