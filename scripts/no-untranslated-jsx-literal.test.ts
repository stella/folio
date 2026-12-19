/**
 * Wiring test for the `no-untranslated-jsx-literal` lint plugin.
 *
 * The rule keeps folio-react's user-facing JSX text inside the use-intl
 * catalogs (packages/core/src/i18n/messages): a raw text literal ships
 * English verbatim to all 18 locales. This test runs the real repo config
 * against two committed fixtures in `test/__fixtures__` (covered by the same
 * config override as the packages/react/src TSX sources but excluded from the
 * repo-wide lint via `ignorePatterns`; the fixture config removes that ignore) and asserts
 * the rule fires on a raw literal and stays silent on `t(...)` usage. That
 * guards the whole chain: plugin registration in `jsPlugins`, the override
 * scoping, and the rule's own literal detection.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

setDefaultTimeout(subprocessTestTimeout());

const RULE_MARKER = "no-untranslated-jsx-literal(no-untranslated-jsx-literal)";

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const output = `${result.stdout}${result.stderr}`;
  return {
    output,
    ruleDiagnostics: output.split(RULE_MARKER).length - 1,
  };
};

describe("no-untranslated-jsx-literal", () => {
  test("flags a raw user-facing JSX text literal", () => {
    const { output, ruleDiagnostics } = lintFixture("untranslated.fixture.tsx");
    expect(ruleDiagnostics).toBe(1);
    expect(output).toContain("Save document");
  });

  test("accepts text rendered through useTranslations()/t()", () => {
    const { ruleDiagnostics } = lintFixture("translated.fixture.tsx");
    expect(ruleDiagnostics).toBe(0);
  });
});
