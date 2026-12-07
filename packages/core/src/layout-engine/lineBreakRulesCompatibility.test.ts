import { describe, expect, test } from "bun:test";

import { resolveLineBreakRules } from "./lineBreakRulesCompatibility";

describe("resolveLineBreakRules", () => {
  test("compatibility mode 14 and later join spaces to a no-break space", () => {
    expect(resolveLineBreakRules({ compatibilityMode: 14 })).toEqual({
      noBreakSpaceJoinsSpaces: true,
    });
    expect(
      resolveLineBreakRules({
        compatibilityMode: 15,
        lineBreakRules: { useLegacyEthiopicAmharicRules: true },
      }),
    ).toEqual({
      useLegacyEthiopicAmharicRules: true,
      noBreakSpaceJoinsSpaces: true,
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
