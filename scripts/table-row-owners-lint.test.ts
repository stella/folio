/** Wiring test for the table row height owners lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const RULE_MARKER = "folio-table-rows(row-height-owners)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = expectExited(
    runChild(
      [
        "bun",
        "--bun",
        "oxlint",
        "-c",
        "oxlint.fixtures.config.ts",
        "--no-ignore",
        path.join("test", "__fixtures__", fixture),
      ],
      { cwd: REPO_ROOT },
    ),
  );
  const output = `${result.stdout}${result.stderr}`;
  return output.split(RULE_MARKER).length - 1;
};

describe("table row height owners", () => {
  test("rejects sizing the opening row or the unbroken row above in a reader", () => {
    expect(lintFixture("table-row-owners.invalid.ts")).toBe(2);
  });

  test("accepts the row above from the placed measure", () => {
    expect(lintFixture("table-row-owners.valid.ts")).toBe(0);
  });
});
