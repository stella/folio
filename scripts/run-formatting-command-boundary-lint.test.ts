import { expect, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const MARKER = "folio-editor-commands(run-formatting-lock-boundary)";
const lintFixture = (kind: "invalid" | "valid") => {
  const result = runLintFixtures(
    path.join(
      "test/__fixtures__/run-formatting-command-boundary",
      kind,
      "packages/core/src/prosemirror/extensions/marks/BoldExtension.ts",
    ),
  );
  const output = `${result.stdout}${result.stderr}`;
  expect(output).not.toContain("Failed to load");
  expect(output).not.toContain("Failed to parse");
  return output.split(MARKER).length - 1;
};

test(
  "run-formatting extension commands use the content-lock boundary",
  () => {
    expect(lintFixture("invalid")).toBe(1);
    expect(lintFixture("valid")).toBe(0);
  },
  subprocessTestTimeout(2),
);
