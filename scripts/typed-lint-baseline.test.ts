import { expect, test } from "bun:test";

import { compareCounts, countDiagnostics } from "./test-typecheck-baseline";
import { fingerprint } from "./typed-lint-baseline";

test("typed lint follows moved diagnostics but detects replacement and repeated findings", () => {
  const entry = (source: string, line: number) => ({
    file: "packages/example/src/index.ts",
    code: fingerprint("typescript(no-unnecessary-condition)", source),
    line,
    message: "Unnecessary conditional",
  });
  const first = entry("if (ready) start();", 3);
  const moved = entry("  if (ready) start();", 17);
  const other = entry("if (ready) finish();", 3);
  const baseline = countDiagnostics([first]);
  expect(compareCounts(baseline, countDiagnostics([moved]))).toEqual({
    added: [],
    fixed: [],
  });
  const replacement = compareCounts(baseline, countDiagnostics([other]));
  expect(replacement.added).toHaveLength(1);
  expect(replacement.fixed).toHaveLength(1);
  const repeated = countDiagnostics([first, moved]);
  expect(compareCounts(baseline, repeated).added).toEqual([
    { file: first.file, code: first.code, from: 1, to: 2 },
  ]);
  expect(compareCounts(repeated, baseline).fixed).toEqual([
    { file: first.file, code: first.code, from: 2, to: 1 },
  ]);
});
