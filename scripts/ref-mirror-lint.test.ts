import { describe, expect, setDefaultTimeout, test } from "bun:test";
import path from "node:path";
import { z } from "zod";

import { runLintFixtures } from "../test/lint-fixtures";
import { subprocessTestTimeout } from "../test/subprocess";

const RULE_ID = "folio-ref-mirrors(no-write-to-render-mirrored-ref)";

setDefaultTimeout(subprocessTestTimeout());

const lintFixture = (fixture: string) => {
  const result = runLintFixtures(path.join("test", "__fixtures__", fixture));
  const { diagnostics } = z
    .object({ diagnostics: z.array(z.object({ code: z.string() })) })
    .parse(JSON.parse(result.stdout));
  return {
    status: result.exitCode,
    ruleIds: diagnostics.map(({ code }) => code),
  };
};

describe("render-mirrored refs", () => {
  test("rejects imperative writes to a ref reassigned from render scope", () => {
    const result = lintFixture("ref-mirror.invalid.ts");
    expect(result.status).toBe(1);
    expect(result.ruleIds.filter((ruleId) => ruleId === RULE_ID)).toEqual([
      RULE_ID,
      RULE_ID,
    ]);
  });

  test("accepts state-driven updates and writes to non-mirror refs", () => {
    expect(lintFixture("ref-mirror.valid.ts")).toEqual({
      status: 0,
      ruleIds: [],
    });
  });
});
