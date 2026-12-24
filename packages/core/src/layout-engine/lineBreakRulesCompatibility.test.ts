import { describe, expect, test } from "bun:test";

import { resolveLineBreakRules } from "./lineBreakRulesCompatibility";

describe("resolveLineBreakRules", () => {
  test("mode 14 joins spaces to a no-break space, mode 15 dashes too", () => {
    expect(resolveLineBreakRules({ compatibilityMode: 14 })).toEqual({
      noBreakSpaceJoins: "spaces",
    });
    expect(
      resolveLineBreakRules({
        compatibilityMode: 15,
        lineBreakRules: { useLegacyEthiopicAmharicRules: true },
      }),
    ).toEqual({
      useLegacyEthiopicAmharicRules: true,
      noBreakSpaceJoins: "spacesAndDashes",
    });
  });

  test("earlier modes and an undeclared mode keep the document's own rules", () => {
    const rules = { useLegacyEthiopicAmharicRules: true };
    expect(resolveLineBreakRules({ compatibilityMode: 12 })).toBeUndefined();
    expect(
      resolveLineBreakRules({ compatibilityMode: 13, lineBreakRules: rules }),
    ).toBe(rules);
    expect(resolveLineBreakRules({})).toBeUndefined();
    expect(resolveLineBreakRules(undefined)).toBeUndefined();
  });
});
