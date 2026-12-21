import { expect, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const lintFixture = (kind: string, file: string) => {
  const result = runLintFixtures(
    path.join("test/__fixtures__/batch-boundaries", kind, file),
  );
  const output = `${result.stdout}${result.stderr}`;
  expect(output).not.toContain("Failed to load");
  expect(output).not.toContain("Failed to parse");
  return (
    output.split("folio-batch-boundaries(batches-fold-in-turn)").length - 1
  );
};

const SEQUENCING = "packages/docx-core/src/ops/sequencing/fold.ts";
const AI_EDITS = "packages/core/src/ai-edits/replay.ts";

test(
  "sequencing and the code handing batches on fold them in turn",
  () => {
    expect(lintFixture("invalid", SEQUENCING)).toBe(14);
    expect(lintFixture("valid", SEQUENCING)).toBe(0);
    expect(lintFixture("invalid", AI_EDITS)).toBe(2);
    expect(lintFixture("valid", AI_EDITS)).toBe(0);
  },
  subprocessTestTimeout(4),
);
