import { describe, expect, test } from "bun:test";

import {
  ceilingEditFailure,
  EAGER_BUNDLE_CEILINGS_FILE,
  type EagerAdapter,
  type EagerGrowthReason,
  type EagerMetrics,
  evaluateEagerGrowth,
  parseEagerGrowthReason,
} from "./eager-growth";

const BASE = { minified: 3_900_000, gzip: 1_230_000, docxOps: 878_000 };

const sizes = (
  react: EagerMetrics,
  vue: EagerMetrics = BASE,
): Map<EagerAdapter, EagerMetrics> =>
  new Map([
    ["react", react],
    ["vue", vue],
  ]);

const reason = (value: unknown): EagerGrowthReason => {
  const parsed = parseEagerGrowthReason(value, "reason.json");
  if (parsed.isErr()) throw parsed.error;
  return parsed.value;
};

describe("eager growth over the base", () => {
  test("a change adding 10 kB eagerly fails without a reason and passes with one", () => {
    const head = sizes({ ...BASE, minified: BASE.minified + 10_240 });
    const [failure, ...rest] = evaluateEagerGrowth({
      base: sizes(BASE),
      head,
      reasons: [],
    });
    expect(rest).toEqual([]);
    expect(failure).toContain("react.minified: base 3900000, new 3910240");
    expect(failure).toContain(`"react": { "minified": 10240 }`);
    expect(
      evaluateEagerGrowth({
        base: sizes(BASE),
        head,
        reasons: [
          reason({
            reason: "The page-number field renderer loads with the editor.",
            react: { minified: 10_240 },
          }),
        ],
      }),
    ).toEqual([]);
  });

  test("growth within the allowance needs no reason", () => {
    expect(
      evaluateEagerGrowth({
        base: sizes(BASE),
        head: sizes({
          minified: BASE.minified + 4_000,
          gzip: BASE.gzip + 1_500,
          docxOps: BASE.docxOps + 2_000,
        }),
        reasons: [],
      }),
    ).toEqual([]);
  });

  test("a declared delta far above the measured growth fails and names the real growth", () => {
    expect(
      evaluateEagerGrowth({
        base: sizes(BASE),
        head: sizes({ ...BASE, minified: BASE.minified + 10_240 }),
        reasons: [
          reason({ reason: "Room for later.", react: { minified: 40_000 } }),
        ],
      }),
    ).toEqual([
      "react.minified: base 3900000, new 3910240, growth 10240, declared 40000; set the declared growth to 10240",
    ]);
  });

  test("a declared delta for a metric that did not grow asks for its removal", () => {
    expect(
      evaluateEagerGrowth({
        base: sizes(BASE),
        head: sizes(BASE),
        reasons: [reason({ reason: "Stale.", react: { gzip: 9_000 } })],
      }),
    ).toEqual([
      "react.gzip: base 1230000, new 1230000, growth 0, declared 9000; remove the declared growth",
    ]);
  });

  test("a missing measurement fails", () => {
    expect(
      evaluateEagerGrowth({
        base: new Map([["react", BASE]]),
        head: sizes(BASE),
        reasons: [],
      }),
    ).toEqual(["vue: missing a measurement"]);
  });
});

describe("reason files", () => {
  test.each([
    [[], "expected an object"],
    [{ react: { minified: 1 } }, "`reason` must say why"],
    [{ reason: " ", react: { minified: 1 } }, "`reason` must say why"],
    [{ reason: "x" }, "declares no growth"],
    [
      { reason: "x", svelte: { minified: 1 } },
      "svelte is not one of react, vue",
    ],
    [{ reason: "x", react: { size: 1 } }, "react.size is unknown"],
    [{ reason: "x", react: { minified: 0 } }, "must be a positive integer"],
    [{ reason: "x", react: { minified: 1.5 } }, "must be a positive integer"],
    [{ reason: "x", react: {} }, "react declares no growth"],
  ])("%j is rejected", (value, message) => {
    const parsed = parseEagerGrowthReason(value, "reason.json");
    expect(parsed.isErr() && parsed.error.message).toContain(message);
  });
});

describe("backstop ceiling edits", () => {
  test("editing the ceilings together with package source fails", () => {
    expect(
      ceilingEditFailure([
        EAGER_BUNDLE_CEILINGS_FILE,
        "packages/core/src/index.ts",
      ]),
    ).toContain(
      "raise the backstop ceilings only in a release or a dedicated chore pull request",
    );
  });

  test("editing the ceilings alone, or source alone, passes", () => {
    expect(
      ceilingEditFailure([EAGER_BUNDLE_CEILINGS_FILE, "CHANGELOG.md"]),
    ).toBeUndefined();
    expect(ceilingEditFailure(["packages/core/src/index.ts"])).toBeUndefined();
    expect(
      ceilingEditFailure([
        EAGER_BUNDLE_CEILINGS_FILE,
        "packages/core/scripts/build.ts",
      ]),
    ).toBeUndefined();
  });
});
