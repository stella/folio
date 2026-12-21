import { afterAll, expect, test } from "bun:test";
import fc from "fast-check";

import {
  chain,
  removeFixtures,
  unread,
} from "../packages/editor-web/scripts/eager-computed-keys-fixture";
import { assertProperty, propertyTestTimeout } from "../test/property-testing";

afterAll(removeFixtures);

test(
  "a literal is reported exactly when no eager runtime read reaches it",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.array(fc.constantFrom("named", "renamed", "star", "imported"), {
          maxLength: 4,
        }),
        fc.constantFrom("value", "type", "none", "lazy"),
        async (hops, read) => {
          expect(await unread(chain(hops, read))).toEqual(
            read === "value" ? [] : ["map.ts MAP"],
          );
        },
      ),
      { numRuns: 40, id: "eager computed-key literal reads" },
    );
  },
  propertyTestTimeout(60_000),
);
