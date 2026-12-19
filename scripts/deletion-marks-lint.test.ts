import { expect, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const lintFixture = (kind: string) => {
  const result = runLintFixtures(
    path.join(
      "test/__fixtures__/deletion-marks",
      kind,
      "packages/core/src/mutations.ts",
    ),
  );
  const output = `${result.stdout}${result.stderr}`;
  expect(output).not.toContain("Failed to load");
  expect(output).not.toContain("Failed to parse");
  return (
    output.split("folio-deletion-marks(preserve-pending-deletions)").length - 1
  );
};

test(
  "fresh deletion marks use the owner through aliases and schema constructors",
  () => {
    expect(lintFixture("invalid")).toBe(9);
    expect(lintFixture("valid")).toBe(0);
  },
  subprocessTestTimeout(2),
);

test(
  "deletion aliases resolve their lexical binding across siblings and shadowing",
  () => {
    expect(lintFixture("scoped")).toBe(5);
    expect(lintFixture("scoped-valid")).toBe(0);
  },
  subprocessTestTimeout(2),
);
