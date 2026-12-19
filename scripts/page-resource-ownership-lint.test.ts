import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-page-resources(release-before-page-removal)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return output.split(RULE_MARKER).length - 1;
};

describe("rendered page resource ownership", () => {
  test("rejects DOM removal without releasing resources first", () => {
    expect(lintFixture("page-resources.invalid.ts")).toBe(4);
  });

  test("accepts page removal after releasing resources", () => {
    expect(lintFixture("page-resources.valid.ts")).toBe(0);
  });
});
