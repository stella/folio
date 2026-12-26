import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";
import { deepStrictEqual } from "node:assert/strict";

import { failureMarker } from "../test/consumer-scenarios/support/failure-fingerprints";
import {
  describeDifferences,
  expectHolds,
  expectInvariant,
  InvariantViolation,
  namedProperty,
  underInvariant,
} from "../test/property-symptoms";

const thrown = (body: () => unknown): unknown => {
  try {
    body();
  } catch (error) {
    return error;
  }
  throw new Error("Expected a failure");
};

describe("named symptoms", () => {
  test("a difference names its invariant and lists typed difference lines", () => {
    const error = thrown(() =>
      expectInvariant(
        "review.accept-equals-direct",
        "Accepting equals the direct edit",
        [{ type: "insertion", author: "A" }, { type: "paragraph" }],
        [{ type: "insertion", author: "B" }],
      ),
    );
    expect(error).toBeInstanceOf(InvariantViolation);
    expect((error as Error).message).toBe(
      [
        "[invariant:review.accept-equals-direct] Accepting equals the direct edit",
        '[0:insertion].author: "B" → "A"',
        '[1:paragraph]: undefined → {"type":"paragraph"}',
      ].join("\n"),
    );
  });

  test("equal values pass, and ids are words, not values", () => {
    expect(() =>
      expectInvariant("a.b", "t", { x: [1] }, { x: [1] }),
    ).not.toThrow();
    expect(() => expectInvariant("Bad Id", "t", 1, 1)).toThrow(
      "Invalid invariant id",
    );
    expect(() => expectHolds("a.b", "t", false, { count: 3 })).toThrow(
      "[invariant:a.b] t\ncount = 3",
    );
  });

  test("a wrapped assertion keeps its message and gets typed lines from what it compared", () => {
    const error = thrown(() =>
      underInvariant("review.settled", "Resolution settles", () =>
        deepStrictEqual({ kept: [1, 2] }, { kept: [1] }),
      ),
    ) as InvariantViolation;
    expect(error.invariant).toBe("review.settled");
    expect(error.differences).toEqual([".kept[1]: undefined → 2"]);
    expect(error.cause).toBeInstanceOf(Error);
  });

  test("the innermost named symptom wins", () => {
    const error = thrown(() =>
      underInvariant("outer", "outer", () =>
        underInvariant("inner", "inner", () => {
          throw new Error("boom");
        }),
      ),
    ) as InvariantViolation;
    expect(error.invariant).toBe("inner");
  });

  test("an async body is named when it rejects", async () => {
    const promise = underInvariant("async.law", "law", async () => {
      throw new Error("later");
    });
    await expect(promise).rejects.toThrow("[invariant:async.law] law\nlater");
  });

  test("describeDifferences stops at its limit", () => {
    expect(describeDifferences([1, 2, 3], [4, 5, 6], 2)).toEqual([
      "[0]: 1 → 4",
      "[1]: 2 → 5",
    ]);
  });
});

describe("named properties", () => {
  const smallNumbers = () =>
    namedProperty(
      "numbers.small",
      "Numbers stay small",
      fc.property(fc.nat(), (value) => {
        fc.pre(value !== 3);
        expect(value).toBeLessThan(10);
      }),
    );

  test("a failing case throws its named symptom; the original error is its cause", async () => {
    const outcome = await smallNumbers().run([10], {});
    if (outcome === null || outcome instanceof fc.PreconditionFailure)
      throw new Error("Expected a property failure");
    const error = outcome.error as InvariantViolation;
    expect(error).toBeInstanceOf(InvariantViolation);
    expect(error.message).toStartWith(
      "[invariant:numbers.small] Numbers stay small",
    );
    expect(error.cause).toBeInstanceOf(Error);
  });

  test("the failure's fingerprint still reads the original assertion", () => {
    const failure = new Error("expect(received).toBeLessThan(expected)");
    const plain = failureMarker({ test: "t::p", seed: 1, repro: "r", failure });
    const renamed = failureMarker({
      test: "t::p",
      seed: 1,
      repro: "r",
      failure: thrown(() =>
        underInvariant("numbers.small", "Numbers stay small", () => {
          throw failure;
        }),
      ),
    });
    expect(renamed.fingerprint).toBe(plain.fingerprint);
  });

  test("passing and precondition outcomes are unchanged", async () => {
    const property = smallNumbers();
    expect(await property.run([2], {})).toBeNull();
    expect(await property.run([3], {})).toBeInstanceOf(fc.PreconditionFailure);
  });
});
