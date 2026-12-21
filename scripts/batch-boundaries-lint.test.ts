import { expect, test } from "bun:test";
import path from "node:path";

import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";

const ROOT = path.resolve(import.meta.dir, "..");
const lintFixture = (kind: string, file: string) => {
  const result = expectExited(
    runChild(
      [
        "bun",
        "--bun",
        "oxlint",
        "-c",
        "oxlint.fixtures.config.ts",
        "--no-ignore",
        path.join("test/__fixtures__/batch-boundaries", kind, file),
      ],
      { cwd: ROOT },
    ),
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
    expect(lintFixture("invalid", SEQUENCING)).toBe(4);
    expect(lintFixture("valid", SEQUENCING)).toBe(0);
    expect(lintFixture("invalid", AI_EDITS)).toBe(2);
    expect(lintFixture("valid", AI_EDITS)).toBe(0);
  },
  subprocessTestTimeout(4),
);
