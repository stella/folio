/**
 * Wiring test for the `folio-control-reason` oxlint plugin: a gated control
 * carries its reason in `disabledReason` or a `ControlReasonHint`, never in
 * `title`. Runs the real repo config over two committed fixtures (excluded
 * from the repo-wide lint by `ignorePatterns`; the fixture config removes
 * that ignore), so it guards plugin registration, the override's file scope,
 * and the rule's detection together.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import {
  expectExited,
  runChild,
  subprocessTestTimeout,
} from "../test/subprocess";

setDefaultTimeout(subprocessTestTimeout());

const REPO_ROOT = path.resolve(import.meta.dir, "..");
const RULE_MARKER = "folio-control-reason(reason-not-in-title)";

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
        `test/__fixtures__/${fixture}`,
      ],
      { cwd: REPO_ROOT },
    ),
  );
  return {
    exitCode: result.exitCode,
    output: `${result.stdout}${result.stderr}`,
  };
};

describe("folio-control-reason", () => {
  test("flags a reason carried in title on a gated control", () => {
    const { exitCode, output } = lintFixture("control-reason.invalid.tsx");
    expect(exitCode).not.toBe(0);
    expect(output.split(RULE_MARKER).length - 1).toBe(6);
  });

  test("allows disabledReason, a name on a disabled control, and typed spreads", () => {
    const { exitCode, output } = lintFixture("control-reason.valid.tsx");
    expect(output).not.toContain(RULE_MARKER);
    expect(exitCode, output).toBe(0);
  });
});
