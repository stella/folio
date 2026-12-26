import { describe, expect, test } from "bun:test";

import { numRunsFactor } from "../../../../../../test/property-run-factor";
import { propertyTestTimeout } from "../../../../../../test/property-testing";
import {
  CONTAINERS,
  eachRace,
  type RaceOutcome,
  TYPED,
} from "./withdrawnInsertionRaces";

/** One race in this many; coprime to the number of edits, so it meets each. */
const EVERY = numRunsFactor() >= 10 ? 1 : 11;

const nameOf = ({ deletion, other, first }: RaceOutcome): string =>
  `${deletion}, ${other}, ${first} first`;

describe("a pending insertion deleted while another person edits beside it", () => {
  test.each(CONTAINERS)(
    "one document for all, and nobody's typing lost, in a %s",
    (container) => {
      const wrong: string[] = [];
      let races = 0;
      eachRace(
        container,
        (outcome) => {
          races += 1;
          const { apart, dropped, accepted, rejected, shown, types } = outcome;
          const fail = (fault: string) =>
            wrong.push(`${nameOf(outcome)}: ${fault}`);
          if (apart.length > 0) fail(`${apart.join(" and ")} apart`);
          if (`${accepted} ${rejected}`.includes("refused"))
            fail("not decided afterwards");
          if (types && !dropped.includes("other") && !shown.includes(TYPED))
            fail("typed text gone");
          // Text typed at a place has one wherever the deletion leaves it.
          if (
            /^(?:type|suggest) at/u.test(outcome.other) &&
            dropped.includes("other")
          )
            fail("typed text not taken");
        },
        EVERY,
      );
      expect(wrong).toEqual([]);
      expect(races).toBeGreaterThan(100);
    },
    propertyTestTimeout(60_000),
  );
});
