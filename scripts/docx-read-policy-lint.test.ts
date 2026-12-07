/** Wiring test for the DOCX archive read policy lint rule. */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const RULE_MARKER = "folio-docx-read-policy(read-under-policy)";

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
  expect(output).not.toContain("Failed to load");
  return output.split(RULE_MARKER).length - 1;
};

describe("DOCX archive read policy", () => {
  test("rejects a package read under generic limits", () => {
    expect(lintFixture("docx-read-policy.invalid.ts")).toBe(1);
  });

  test("accepts package reads under the DOCX policy", () => {
    expect(lintFixture("docx-read-policy.valid.ts")).toBe(0);
  });
});
