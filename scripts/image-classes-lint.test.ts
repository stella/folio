import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_MARKER = "folio-image-classes(image-class-owner)";

setDefaultTimeout(subprocessTestTimeout(1));

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return {
    status: result.exitCode,
    violations: output.split(RULE_MARKER).length - 1,
  };
};

describe("image class names", () => {
  test("rejects spelled image classes in strings and templates, escaped or not", () => {
    expect(lintFixture("image-classes.invalid.ts")).toEqual({
      status: 1,
      violations: 6,
    });
  });

  test("accepts registry reads and classes that only share a prefix", () => {
    expect(lintFixture("image-classes.valid.ts")).toEqual({
      status: 0,
      violations: 0,
    });
  });
});
