/**
 * Wiring test for the `folio-control-reason` lint plugin: a gated control
 * carries its reason in `disabledReason` or a `ControlReasonHint`, never in
 * `title`. Runs the real repo config over two committed fixtures (excluded
 * from the repo-wide lint by `ignorePatterns`; the fixture config removes
 * that ignore), so it guards plugin registration, the override's file scope,
 * and the rule's detection together.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

setDefaultTimeout(subprocessTestTimeout());

const RULE_MARKER = "folio-control-reason(reason-not-in-title)";

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(`test/__fixtures__/${fixture}`);
  return {
    exitCode: result.exitCode,
    output: `${result.stdout}${result.stderr}`,
  };
};

describe("folio-control-reason", () => {
  test("flags a reason carried in title on a gated control", () => {
    const { exitCode, output } = lintFixture("control-reason.invalid.tsx");
    expect(exitCode).not.toBe(0);
    expect(output.split(RULE_MARKER).length - 1).toBe(7);
  });

  test("allows disabledReason, a name on a disabled control, and typed spreads", () => {
    const { exitCode, output } = lintFixture("control-reason.valid.tsx");
    expect(output).not.toContain(RULE_MARKER);
    expect(exitCode, output).toBe(0);
  });
});
