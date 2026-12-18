import { describe, expect, test } from "bun:test";

import type { DocumentSettings } from "../types/document";
import { resolveDocumentLayoutSettings } from "./documentLayoutSettings";

describe("resolveDocumentLayoutSettings", () => {
  test("preserves absent-settings defaults without leaking optional flow keys", () => {
    for (const input of [undefined, null] as const) {
      const resolved = resolveDocumentLayoutSettings(input);

      expect(resolved.storyFlowOptions).toEqual({
        justificationCompatibility: { type: "legacy" },
        tableIndentCompatibility: { type: "legacy" },
      });
      expect(resolved.bodyFlowOptions).toEqual({
        justificationCompatibility: { type: "legacy" },
        tableIndentCompatibility: { type: "legacy" },
      });
      expect(resolved.layoutOptions).toEqual({
        columnBalancing: "balanced",
        tableHeaderGroupStart: "allow-breaks",
        keepNextOverflow: "move-chain",
        paragraphStartBreakSpacing: "keep",
      });
      expect("defaultTabStopTwips" in resolved.bodyFlowOptions).toBe(false);
      expect("lineBreakRules" in resolved.bodyFlowOptions).toBe(false);
      expect(
        "doNotUseHTMLParagraphAutoSpacing" in resolved.bodyFlowOptions,
      ).toBe(false);
      expect("automaticHyphenation" in resolved.bodyFlowOptions).toBe(false);
      expect("splitPageBreakAndParagraphMark" in resolved.bodyFlowOptions).toBe(
        false,
      );
      expect("tableSideBorderAlignment" in resolved.bodyFlowOptions).toBe(
        false,
      );
      expect("forceAnchorLayoutInCell" in resolved.bodyFlowOptions).toBe(false);
      expect("gutterAtTop" in resolved.bodyFlowOptions).toBe(false);
    }
  });

  test("omits optional flags when settings explicitly state false", () => {
    const settings: DocumentSettings = {
      defaultTabStop: 720,
      noColumnBalance: false,
      splitPageBreakAndParagraphMark: false,
      gutterAtTop: false,
      autoHyphenation: false,
      doNotHyphenateCaps: true,
      consecutiveHyphenLimit: 3,
      hyphenationZoneTwips: 360,
    };

    const resolved = resolveDocumentLayoutSettings(settings);

    expect(resolved.storyFlowOptions).toEqual({
      defaultTabStopTwips: 720,
      justificationCompatibility: { type: "legacy" },
      tableIndentCompatibility: { type: "legacy" },
    });
    expect(resolved.bodyFlowOptions).toEqual({
      defaultTabStopTwips: 720,
      justificationCompatibility: { type: "legacy" },
      tableIndentCompatibility: { type: "legacy" },
    });
    expect(resolved.layoutOptions).toEqual({
      columnBalancing: "balanced",
      tableHeaderGroupStart: "allow-breaks",
      keepNextOverflow: "move-chain",
      paragraphStartBreakSpacing: "keep",
    });
  });

  test("resolves legacy compatibility modes (12 and 14) across body, story, and layout", () => {
    const customRules = {
      noLineBreaksBefore: { characters: ".,!?" },
      noLineBreaksAfter: { characters: "($" },
      useLegacyEthiopicAmharicRules: true,
    };

    const mode12 = resolveDocumentLayoutSettings({
      defaultTabStop: 720,
      compatibilityMode: 12,
      noColumnBalance: true,
      lineBreakRules: customRules,
    });
    expect(mode12.storyFlowOptions).toEqual({
      defaultTabStopTwips: 720,
      lineBreakRules: customRules,
      justificationCompatibility: { type: "legacy" },
      tableIndentCompatibility: { type: "legacy" },
    });
    expect(mode12.bodyFlowOptions).toEqual(mode12.storyFlowOptions);
    expect(mode12.layoutOptions).toEqual({
      columnBalancing: "natural",
      tableHeaderGroupStart: "allow-breaks",
      keepNextOverflow: "move-chain",
      paragraphStartBreakSpacing: "keep",
    });

    const mode14 = resolveDocumentLayoutSettings({
      defaultTabStop: 720,
      compatibilityMode: 14,
      noColumnBalance: true,
      lineBreakRules: customRules,
    });
    expect(mode14.storyFlowOptions).toEqual({
      defaultTabStopTwips: 720,
      lineBreakRules: {
        ...customRules,
        noBreakSpaceJoinsSpaces: true,
      },
      justificationCompatibility: { type: "legacy" },
      tableIndentCompatibility: { type: "legacy" },
    });
    expect(mode14.bodyFlowOptions).toEqual(mode14.storyFlowOptions);
    expect(mode14.layoutOptions).toEqual({
      columnBalancing: "natural",
      tableHeaderGroupStart: "allow-breaks",
      keepNextOverflow: "move-chain",
      paragraphStartBreakSpacing: "keep",
    });
  });

  test("resolves modern compatibility mode (15+) and preserves body-only vs story-shared separation", () => {
    const settings: DocumentSettings = Object.freeze({
      defaultTabStop: 1080,
      compatibilityMode: 15,
      noColumnBalance: true,
      splitPageBreakAndParagraphMark: true,
      doNotUseHTMLParagraphAutoSpacing: true,
      gutterAtTop: true,
      autoHyphenation: true,
      doNotHyphenateCaps: false,
      consecutiveHyphenLimit: 0,
      hyphenationZoneTwips: 0,
      lineBreakRules: Object.freeze({
        useLegacyEthiopicAmharicRules: true,
      }),
    });

    const resolved = resolveDocumentLayoutSettings(settings);

    expect(resolved.storyFlowOptions).toEqual({
      defaultTabStopTwips: 1080,
      lineBreakRules: {
        useLegacyEthiopicAmharicRules: true,
        noBreakSpaceJoinsSpaces: true,
      },
      doNotUseHTMLParagraphAutoSpacing: true,
      automaticHyphenation: {
        enabled: true,
        doNotHyphenateCaps: false,
        consecutiveLineLimit: 0,
        hyphenationZoneTwips: 0,
      },
    });
    expect(resolved.bodyFlowOptions).toEqual({
      ...resolved.storyFlowOptions,
      splitPageBreakAndParagraphMark: true,
      tableSideBorderAlignment: "gridCenter",
      forceAnchorLayoutInCell: true,
      gutterAtTop: true,
    });
    expect(resolved.layoutOptions).toEqual({
      columnBalancing: "balanced",
      tableHeaderGroupStart: "keep-together",
      keepNextOverflow: "split-nearest",
      paragraphStartBreakSpacing: "drop",
    });

    // Body-only keys never leak onto story options.
    expect("splitPageBreakAndParagraphMark" in resolved.storyFlowOptions).toBe(
      false,
    );
    expect("tableSideBorderAlignment" in resolved.storyFlowOptions).toBe(false);
    expect("forceAnchorLayoutInCell" in resolved.storyFlowOptions).toBe(false);
    expect("gutterAtTop" in resolved.storyFlowOptions).toBe(false);
  });

  test("supports explicit defaultTabStopTwips override and fallback", () => {
    const overrideOnly = resolveDocumentLayoutSettings(null, {
      defaultTabStopTwips: 900,
    });
    expect(overrideOnly.bodyFlowOptions.defaultTabStopTwips).toBe(900);
    expect(overrideOnly.storyFlowOptions.defaultTabStopTwips).toBe(900);

    const overrideWins = resolveDocumentLayoutSettings(
      { defaultTabStop: 720 },
      { defaultTabStopTwips: 1440 },
    );
    expect(overrideWins.bodyFlowOptions.defaultTabStopTwips).toBe(1440);
    expect(overrideWins.storyFlowOptions.defaultTabStopTwips).toBe(1440);

    const fallbackToSettings = resolveDocumentLayoutSettings(
      { defaultTabStop: 720 },
      { defaultTabStopTwips: undefined },
    );
    expect(fallbackToSettings.bodyFlowOptions.defaultTabStopTwips).toBe(720);
    expect(fallbackToSettings.storyFlowOptions.defaultTabStopTwips).toBe(720);
  });

  test("omits unset automaticHyphenation sub-options when autoHyphenation is enabled alone", () => {
    const resolved = resolveDocumentLayoutSettings({
      defaultTabStop: 720,
      autoHyphenation: true,
    });

    expect(resolved.bodyFlowOptions.automaticHyphenation).toEqual({
      enabled: true,
    });
    expect(resolved.storyFlowOptions.automaticHyphenation).toEqual({
      enabled: true,
    });
  });
});
