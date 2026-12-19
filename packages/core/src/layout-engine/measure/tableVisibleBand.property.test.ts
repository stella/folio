/**
 * Both painters decide what of a table a band shows from row edges they sum
 * from different origins, so the same edge reaches them a rounding error
 * apart. Neither band decision may turn on that error.
 */

import { describe, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import {
  isOutsideBand,
  startsInBand,
  type VisibleBand,
} from "./tableVisibleBand";

/** Far above the error a sum of a page's row heights carries. */
const ROUNDING_PX = 1e-9;

const roundingError = fc.double({
  min: -ROUNDING_PX,
  max: ROUNDING_PX,
  noNaN: true,
});

const bandArbitrary: fc.Arbitrary<VisibleBand> = fc
  .tuple(fc.integer({ min: 0, max: 200 }), fc.integer({ min: 1, max: 200 }))
  .map(([top, height]) => ({ top, bottom: top + height }));

/**
 * A row near a band edge: its top or its bottom lies on a band edge, or a few
 * whole pixels from one, so edges meet exactly in most runs.
 */
const rowNearBandEdge = bandArbitrary.chain((band) =>
  fc
    .tuple(
      fc.constantFrom(band.top, band.bottom),
      fc.constantFrom("top", "bottom"),
      fc.oneof(
        { arbitrary: fc.constant(0), weight: 2 },
        { arbitrary: fc.integer({ min: -30, max: 30 }), weight: 3 },
      ),
      fc.integer({ min: 0, max: 60 }),
    )
    .map(([edge, side, offset, height]) => {
      const top = side === "top" ? edge + offset : edge + offset - height;
      return { band, top, height };
    }),
);

describe("table visible band", () => {
  test(
    "a rounding error never moves a row across a band edge",
    () => {
      assertProperty(
        fc.property(
          rowNearBandEdge,
          roundingError,
          roundingError,
          ({ band, top, height }, topError, bottomError) => {
            const bottom = top + height;
            return (
              isOutsideBand(band, top + topError, bottom + bottomError) ===
                isOutsideBand(band, top, bottom) &&
              startsInBand(band, top + topError) === startsInBand(band, top)
            );
          },
        ),
        { numRuns: 500, id: "table visible band ignores rounding errors" },
      );
    },
    propertyTestTimeout(5_000),
  );
});
