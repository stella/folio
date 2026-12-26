import { expect, test } from "bun:test";

import { propertyTestTimeout } from "../test/property-testing";
import {
  CANONICAL_BROWSER_HISTORY_REPLAYS,
  CANONICAL_BROWSER_SAVE_REPLAYS,
  canonicalBrowserTraceAt,
} from "../tests/visual/canonicalBrowserTrace";

test(
  "canonical browser regression paths still exercise each reported action sequence",
  async () => {
    const replays = [
      ...CANONICAL_BROWSER_HISTORY_REPLAYS,
      ...CANONICAL_BROWSER_SAVE_REPLAYS,
    ];
    let cases = 0;
    for (const { seed, path, kinds } of replays) {
      const actions = await canonicalBrowserTraceAt({ seed, path });
      cases += 1;
      expect(actions.map(({ kind }) => kind)).toEqual(kinds);
    }
    expect(cases).toBe(replays.length);
    expect(cases).toBeGreaterThan(0);
  },
  propertyTestTimeout(5_000),
);
