import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  type BatchBlockAccess,
  orderAddressingBeforeRemoval,
} from "./batchOrder";

type Operation = { id: number } & BatchBlockAccess<number>;

/**
 * The order the rule states, read straight off it: move the first operation
 * that addresses a block an earlier one removes to just before the earliest
 * remover, until none does.
 */
const orderedByRule = (operations: readonly Operation[]): number[] => {
  const result = [...operations];
  const removesAny = (remover: Operation, blocks: readonly number[]) =>
    blocks.some((block) => remover.removes.includes(block));
  for (let round = 0; round <= result.length * result.length; round += 1) {
    const from = result.findIndex(
      (operation, at) =>
        operation.addresses.length > 0 &&
        result
          .slice(0, at)
          .some((earlier) => removesAny(earlier, operation.addresses)),
    );
    const operation = result[from];
    if (operation === undefined) return result.map(({ id }) => id);
    const to = result.findIndex((candidate) =>
      removesAny(candidate, operation.addresses),
    );
    result.splice(from, 1);
    result.splice(to, 0, operation);
  }
  throw new Error("No order settles");
};

/** An order, or that none settles: a cycle of removers has none. */
const outcomeOf = (order: () => number[]): number[] | "unsettled" => {
  try {
    return order();
  } catch {
    return "unsettled";
  }
};

const blocks = fc.array(fc.integer({ min: 0, max: 7 }), { maxLength: 3 });
const operations = fc
  .array(fc.record({ addresses: blocks, removes: blocks }), { maxLength: 14 })
  .map((accesses) => accesses.map((access, id) => ({ id, ...access })));

test(
  "orders a batch as the rule states",
  async () => {
    await fc.assert(
      fc.property(operations, (batch) => {
        expect(
          outcomeOf(() =>
            orderAddressingBeforeRemoval(batch, (operation) => operation).map(
              ({ id }) => id,
            ),
          ),
        ).toEqual(outcomeOf(() => orderedByRule(batch)));
      }),
      propertyConfig({ numRuns: 300 }),
    );
  },
  propertyTestTimeout(10_000),
);

// The access of a deletion reads the paragraphs before it, so reading it once
// per comparison made ordering a long batch cubic in its length.
test("reads each operation's access once", () => {
  const count = 2_000;
  const batch: Operation[] = Array.from({ length: count }, (_, id) =>
    id % 2 === 0
      ? { id, addresses: [], removes: [id] }
      : { id, addresses: [id - 1], removes: [] },
  );
  let reads = 0;
  const ordered = orderAddressingBeforeRemoval(batch, (operation) => {
    reads += 1;
    return operation;
  });
  expect(reads).toBe(count);
  expect(ordered.slice(0, 4).map(({ id }) => id)).toEqual([1, 0, 3, 2]);
});
