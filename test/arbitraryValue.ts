import type { Arbitrary } from "fast-check";

/** The type of the values an arbitrary draws. */
export type ArbitraryValue<A> =
  A extends Arbitrary<infer Value> ? Value : never;
