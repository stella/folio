import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  EAGER_ADAPTERS,
  EAGER_GROWTH_ALLOWANCE,
  EAGER_METRIC_NAMES,
  type EagerAdapter,
  type EagerMetrics,
  evaluateEagerGrowth,
} from "../packages/editor-web/scripts/eager-growth";
import { assertProperty, propertyTestTimeout } from "../test/property-testing";

const size = fc.integer({ min: 0, max: 5_000_000 });
const metrics = fc.record({ minified: size, gzip: size, docxOps: size });
const delta = fc.integer({ min: -20_000, max: 20_000 });
const deltas = fc.record({ minified: delta, gzip: delta, docxOps: delta });

const grown = (base: EagerMetrics, by: EagerMetrics): EagerMetrics => ({
  minified: Math.max(0, base.minified + by.minified),
  gzip: Math.max(0, base.gzip + by.gzip),
  docxOps: Math.max(0, base.docxOps + by.docxOps),
});

const pair = fc
  .tuple(metrics, deltas, metrics, deltas)
  .map(([react, reactDelta, vue, vueDelta]) => ({
    base: new Map<EagerAdapter, EagerMetrics>([
      ["react", react],
      ["vue", vue],
    ]),
    head: new Map<EagerAdapter, EagerMetrics>([
      ["react", grown(react, reactDelta)],
      ["vue", grown(vue, vueDelta)],
    ]),
  }));

type Sides = {
  base: ReadonlyMap<EagerAdapter, EagerMetrics>;
  head: ReadonlyMap<EagerAdapter, EagerMetrics>;
};

const growthOf = (
  { base, head }: Sides,
  adapter: EagerAdapter,
  metric: keyof EagerMetrics,
): number =>
  (head.get(adapter)?.[metric] ?? 0) - (base.get(adapter)?.[metric] ?? 0);

test(
  "without a reason, a change fails exactly when one metric grows past its allowance",
  async () => {
    await assertProperty(
      fc.property(pair, ({ base, head }) => {
        const over = EAGER_ADAPTERS.some((adapter) =>
          EAGER_METRIC_NAMES.some(
            (metric) =>
              growthOf({ base, head }, adapter, metric) >
              EAGER_GROWTH_ALLOWANCE[metric],
          ),
        );
        expect(
          evaluateEagerGrowth({ base, head, reasons: [] }).length > 0,
        ).toBe(over);
      }),
      { id: "eager growth without a reason" },
    );
  },
  propertyTestTimeout(10_000),
);

test(
  "a reason declaring each metric's exact growth always passes",
  async () => {
    await assertProperty(
      fc.property(pair, ({ base, head }) => {
        const growth = new Map(
          EAGER_ADAPTERS.flatMap((adapter) => {
            const declared = Object.fromEntries(
              EAGER_METRIC_NAMES.flatMap((metric) => {
                const value = growthOf({ base, head }, adapter, metric);
                return value > 0 ? [[metric, value]] : [];
              }),
            );
            return Object.keys(declared).length > 0
              ? [[adapter, declared] as const]
              : [];
          }),
        );
        expect(
          evaluateEagerGrowth({
            base,
            head,
            reasons: [{ reason: "Measured growth.", growth }],
          }),
        ).toEqual([]);
      }),
      { id: "eager growth with an exact reason" },
    );
  },
  propertyTestTimeout(10_000),
);
