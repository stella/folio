import * as fc from "fast-check";

import {
  assertKnownProperty,
  assertPinnedProperty,
  assertProperty,
} from "../property-testing";

// Compiled by typecheck:tooling, outside production package budgets; never executed.
export const propertyDriverIdsProof = async () => {
  const sync = fc.property(fc.integer(), () => true);
  const async = fc.property(fc.integer(), () => Promise.resolve(true));
  await assertProperty(sync, { id: "sync" });
  await assertProperty(async, { id: "async" });
  await assertPinnedProperty(sync, { id: "pinned" });
  await assertKnownProperty(sync, { id: "known", expectedFailures: [] });
  // @ts-expect-error an options argument with an explicit ID is required
  await assertProperty(sync);
  // @ts-expect-error a run budget does not supply a stable ID
  await assertProperty(sync, { numRuns: 1 });
  // @ts-expect-error async properties also require an explicit ID
  await assertProperty(async, { numRuns: 1 });
  // @ts-expect-error pinned drivers require an explicit ID
  await assertPinnedProperty(sync, {});
  // @ts-expect-error known-failure witnesses do not supply a stable ID
  await assertKnownProperty(sync, { expectedFailures: [] });
};
