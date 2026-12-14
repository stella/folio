import { describe, expect, test } from "bun:test";

import type { ParagraphBlock } from "../types";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "./__tests__/fakeTextMeasure";
import {
  DEFAULT_TAB_STOP_TWIPS,
  getListMarkerInlineWidth,
  getListMarkerVisualOffset,
  resolveListMarkerFont,
} from "./listMarkerWidth";

const DEFAULT_TAB_STOP_PX = (DEFAULT_TAB_STOP_TWIPS / 1440) * 96;

const fakeMeasure = { charWidth: fixedCharWidth(10) };

/** A `space` suffix at `sizePt`: 569/2048 em, whatever the marker face. */
const spaceSuffixPx = (sizePt: number) => (569 / 2048) * ((sizePt * 96) / 72);

function listBlock(overrides: ParagraphBlock["attrs"]): ParagraphBlock {
  return {
    kind: "paragraph",
    id: "p",
    runs: [{ kind: "text", text: "body" }],
    attrs: { defaultFontSize: 11, defaultFontFamily: "Calibri", ...overrides },
  };
}

describe("getListMarkerInlineWidth", () => {
  test("no marker → 0", () => {
    withFakeTextMeasure(() => {
      expect(getListMarkerInlineWidth(listBlock({}))).toBe(0);
    }, fakeMeasure);
  });

  test("empty marker with a tab suffix reserves the first body tab stop", () => {
    withFakeTextMeasure(() => {
      expect(
        getListMarkerInlineWidth(
          listBlock({ listMarker: "", listMarkerSuffix: "tab" }),
        ),
      ).toBeCloseTo(DEFAULT_TAB_STOP_PX, 5);
    }, fakeMeasure);
  });

  test.each([
    ["space", spaceSuffixPx(11)],
    ["nothing", 0],
  ] as const)(
    "empty marker with a %s suffix reserves the correct width",
    (suffix, expectedWidth) => {
      withFakeTextMeasure(() => {
        expect(
          getListMarkerInlineWidth(
            listBlock({ listMarker: "", listMarkerSuffix: suffix }),
          ),
        ).toBeCloseTo(expectedWidth, 9);
      }, fakeMeasure);
    },
  );

  test("hidden marker → 0", () => {
    withFakeTextMeasure(() => {
      expect(
        getListMarkerInlineWidth(
          listBlock({ listMarker: "1.", listMarkerHidden: true }),
        ),
      ).toBe(0);
    }, fakeMeasure);
  });

  test("hanging indent: width equals hanging slot", () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        listBlock({
          listMarker: "1.",
          indent: { left: 60, hanging: 36 },
        }),
      );
      expect(width).toBe(36);
    }, fakeMeasure);
  });

  test('w:suff="nothing" → exactly natural marker width', () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        listBlock({
          listMarker: "1.",
          listMarkerSuffix: "nothing",
        }),
      );
      // Natural width = 2 chars * 10 = 20.
      expect(width).toBe(20);
    }, fakeMeasure);
  });

  test("uses marker bold state for natural-width measurement", () => {
    withFakeTextMeasure(
      () => {
        const regular = getListMarkerInlineWidth(
          listBlock({
            listMarker: "1.",
            listMarkerFormatting: { bold: false },
            listMarkerSuffix: "nothing",
          }),
        );
        const bold = getListMarkerInlineWidth(
          listBlock({
            listMarker: "1.",
            listMarkerFormatting: { bold: true },
            listMarkerSuffix: "nothing",
          }),
        );

        expect(regular).toBe(20);
        expect(bold).toBe(24);
      },
      { charWidth: (_char, font) => (font.includes("700") ? 12 : 10) },
    );
  });

  test('w:suff="space" → natural width + 569/2048 em of the marker size', () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        listBlock({
          listMarker: "1.",
          listMarkerSuffix: "space",
        }),
      );
      // 2 chars, then the suffix at the 11pt paragraph default.
      expect(width).toBeCloseTo(20 + spaceSuffixPx(11), 9);
    }, fakeMeasure);
  });

  test('w:suff="space" ignores the marker face\'s own space glyph', () => {
    withFakeTextMeasure(
      () => {
        const widthIn = (fontFamily: string) =>
          getListMarkerInlineWidth(
            listBlock({
              listMarker: "1.",
              listMarkerSuffix: "space",
              listMarkerFormatting: { fontFamily, fontSize: 22 },
            }),
          );
        // Markers measure 10px per glyph; only the face's space differs.
        expect(widthIn("Courier New")).toBeCloseTo(20 + spaceSuffixPx(22), 9);
        expect(widthIn("Wingdings")).toBeCloseTo(20 + spaceSuffixPx(22), 9);
      },
      {
        charWidth: (char, font) => {
          if (char !== " ") return 10;
          return font.includes("Courier") ? 18 : 3;
        },
      },
    );
  });

  test.each(["nothing", "space"] as const)(
    'w:suff="%s" keeps a short marker body at the hanging-indent anchor',
    (listMarkerSuffix) => {
      withFakeTextMeasure(() => {
        const width = getListMarkerInlineWidth(
          listBlock({
            listMarker: "1.",
            listMarkerSuffix,
            indent: { left: 60, hanging: 36 },
          }),
        );

        expect(width).toBe(36);
      }, fakeMeasure);
    },
  );

  test.each([
    ["nothing", "1234", 40],
    ["space", "1234", 40 + spaceSuffixPx(11)],
  ] as const)(
    'w:suff="%s" lets content-bearing marker width exceed the hanging indent',
    (listMarkerSuffix, listMarker, expectedWidth) => {
      withFakeTextMeasure(() => {
        const width = getListMarkerInlineWidth(
          listBlock({
            listMarker,
            listMarkerSuffix,
            indent: { left: 60, hanging: 36 },
          }),
        );

        expect(width).toBeCloseTo(expectedWidth, 9);
      }, fakeMeasure);
    },
  );

  test("right-aligned marker ends at its anchor without consuming body width", () => {
    withFakeTextMeasure(() => {
      const block = listBlock({
        listMarker: "1.",
        listMarkerAlignment: "right",
        listMarkerSuffix: "nothing",
      });

      expect(getListMarkerInlineWidth(block)).toBe(0);
      expect(getListMarkerVisualOffset(block)).toBe(-20);
    }, fakeMeasure);
  });

  test("uses marker bold state for right-aligned visual offset", () => {
    withFakeTextMeasure(
      () => {
        const regular = getListMarkerVisualOffset(
          listBlock({
            listMarker: "1.",
            listMarkerAlignment: "right",
            listMarkerFormatting: { bold: false },
          }),
        );
        const bold = getListMarkerVisualOffset(
          listBlock({
            listMarker: "1.",
            listMarkerAlignment: "right",
            listMarkerFormatting: { bold: true },
          }),
        );

        expect(regular).toBe(-20);
        expect(bold).toBe(-24);
      },
      { charWidth: (_char, font) => (font.includes("700") ? 12 : 10) },
    );
  });

  test("center-aligned marker straddles its anchor", () => {
    withFakeTextMeasure(() => {
      const block = listBlock({
        listMarker: "1.",
        listMarkerAlignment: "center",
        listMarkerSuffix: "space",
      });

      expect(getListMarkerInlineWidth(block)).toBeCloseTo(
        10 + spaceSuffixPx(11),
        9,
      );
      expect(getListMarkerVisualOffset(block)).toBe(-10);
    }, fakeMeasure);
  });

  test("right-aligned tab marker preserves the hanging body anchor", () => {
    withFakeTextMeasure(() => {
      const block = listBlock({
        listMarker: "1.",
        listMarkerAlignment: "right",
        indent: { left: 60, hanging: 36 },
      });

      expect(getListMarkerInlineWidth(block)).toBe(36);
      expect(getListMarkerVisualOffset(block)).toBe(-20);
    }, fakeMeasure);
  });

  // Regression for upstream #600: a long marker like "1.1.1." must grow to
  // the next default-grid tab stop so body text aligns past it. Folio's
  // previous behavior used a fixed +12 px gap which broke alignment.
  test('default suff="tab": long marker aligns body at next default-grid stop', () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        listBlock({
          listMarker: "1.1.1.",
        }),
      );
      // Natural width = 6 chars * 10 = 60. With markerStartPx=0 and a 48 px
      // default grid, minBodyStart = 60 → next grid is floor(60/48)+1 = 2 →
      // bodyStart = 96 px. So marker = 96 - 0 = 96.
      const expectedGrid = Math.floor(60 / DEFAULT_TAB_STOP_PX) + 1;
      const expectedBodyStart = expectedGrid * DEFAULT_TAB_STOP_PX;
      expect(width).toBeCloseTo(expectedBodyStart, 5);
    }, fakeMeasure);
  });

  test('short marker still aligns body at next default-grid stop with suff="tab"', () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        listBlock({
          listMarker: "1.",
        }),
      );
      // Natural width = 20. minBodyStart=20. Next grid = floor(20/48)+1=1
      // → bodyStart = 48. Marker = 48.
      expect(width).toBeCloseTo(DEFAULT_TAB_STOP_PX, 5);
    }, fakeMeasure);
  });

  test("custom tab stop closer than default grid wins", () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        listBlock({
          listMarker: "1.",
          // 360 twips = 24 px; this is past natural width (20), so it wins
          // over the default-grid stop at 48 px.
          tabs: [{ val: "start", pos: 360 }],
        }),
      );
      expect(width).toBeCloseTo(24, 5);
    }, fakeMeasure);
  });

  test("tab stops marked `clear` or `bar` are ignored", () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        listBlock({
          listMarker: "1.",
          tabs: [
            { val: "clear", pos: 360 },
            { val: "bar", pos: 480 },
          ],
        }),
      );
      // Both ignored → falls back to the default-grid stop at 48 px.
      expect(width).toBeCloseTo(DEFAULT_TAB_STOP_PX, 5);
    }, fakeMeasure);
  });

  test("custom defaultTabStopTwips on the block overrides the OOXML default grid", () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        listBlock({
          listMarker: "1.",
          // 1440 twips = 96 px (1 inch grid, as Word renders some templates).
          defaultTabStopTwips: 1440,
        }),
      );
      // Natural width = 20; next 96 px stop is 96. Marker width = 96.
      expect(width).toBeCloseTo(96, 5);
    }, fakeMeasure);
  });

  // Regression for bot review #460: when the marker overflows the hanging
  // slot, Word advances body text to the next tab stop instead of letting
  // body collide with the marker. Previously folio returned `hanging`
  // unconditionally, which produced overlap for long markers like
  // "1.1.1.1." inside a 36 px hanging slot.
  test("hanging-indent marker that overflows the slot advances to next tab stop", () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        listBlock({
          listMarker: "1.1.1.1.",
          indent: { left: 60, hanging: 36 },
        }),
      );
      // Natural width = 8 chars * 10 = 80. markerStart = 60-36 = 24.
      // minBodyStart = 24+80 = 104. Hanging is consumed → search past
      // indentLeft=60. Next default-grid stop past max(104,60)=104 is
      // ceil(104/48)*48 = 144. marker = 144 - 24 = 120.
      const expectedBodyStart =
        Math.ceil(104 / DEFAULT_TAB_STOP_PX) * DEFAULT_TAB_STOP_PX;
      expect(width).toBeCloseTo(expectedBodyStart - 24, 5);
    }, fakeMeasure);
  });

  // Regression for bot review #460 (codex): when `minBodyStart` lands
  // exactly on a default-grid stop, the old `Math.floor(...)+1` rolled
  // forward by a full tab interval. The surrounding comment already
  // states equality must be preserved (§17.9.27); fix the default-grid
  // arithmetic to match.
  test("default-grid stop landing exactly on minBodyStart is used as-is", () => {
    withFakeTextMeasure(() => {
      // Marker "12345" with default font: 5 chars * 10 = 50 px — exceeds
      // 48 px so it doesn't land exactly. Use a 24 px firstLine to push
      // markerStart to 24, so minBodyStart = 24 + 24 (natural for "12.")
      // = 48 EXACTLY on the default grid.
      const width = getListMarkerInlineWidth(
        listBlock({
          listMarker: "12.",
          // 480 twips = 32 px; markerStart shifts by 16 px (~ish). Use
          // a clean firstLine = 18 px in twips (270) → markerStart=18,
          // natural=30, minBodyStart=48 EXACTLY.
          indent: { left: 0, firstLine: 18 },
        }),
      );
      // minBodyStart = 18 + 30 = 48 = default-grid stop exactly.
      // bodyStart MUST be 48, not 96. marker = 48 - 18 = 30.
      expect(width).toBeCloseTo(DEFAULT_TAB_STOP_PX - 18, 5);
    }, fakeMeasure);
  });

  test("first-line indent shifts marker start: bodyStart adjusts", () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        listBlock({
          listMarker: "1.",
          indent: { left: 0, firstLine: 24 },
        }),
      );
      // markerStartPx = 24. Natural width = 20 → minBodyStart = 44.
      // Next default-grid stop past 44 is 48. marker = 48 - 24 = 24.
      expect(width).toBeCloseTo(DEFAULT_TAB_STOP_PX - 24, 5);
    }, fakeMeasure);
  });
});

describe("numbering suffix tab with custom stops (w:suff=tab)", () => {
  // Hanging slot: left 60 px, hanging 36 px → marker starts at 24 px.
  // "1." is 20 px wide, so the marker ends at 44 px, inside the slot.
  const hangingList = (overrides: ParagraphBlock["attrs"]): ParagraphBlock =>
    listBlock({
      listMarker: "1.",
      indent: { left: 60, hanging: 36 },
      ...overrides,
    });

  test("a stop between the marker end and w:ind@left wins over the hanging indent", () => {
    withFakeTextMeasure(() => {
      // 750 twips = 50 px.
      const width = getListMarkerInlineWidth(
        hangingList({ tabs: [{ val: "start", pos: 750 }] }),
      );
      expect(width).toBeCloseTo(50 - 24, 5);
    }, fakeMeasure);
  });

  test("a legacy num stop inside the slot is used by the number", () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        hangingList({ tabs: [{ val: "num", pos: 750 }] }),
      );
      expect(width).toBeCloseTo(50 - 24, 5);
    }, fakeMeasure);
  });

  test("a stop before the marker end is skipped", () => {
    withFakeTextMeasure(() => {
      // 600 twips = 40 px, left of the marker end at 44 px.
      const width = getListMarkerInlineWidth(
        hangingList({ tabs: [{ val: "start", pos: 600 }] }),
      );
      expect(width).toBeCloseTo(36, 5);
    }, fakeMeasure);
  });

  test("a stop past w:ind@left leaves the hanging indent as the number's tab", () => {
    withFakeTextMeasure(() => {
      // 1080 twips = 72 px.
      const width = getListMarkerInlineWidth(
        hangingList({ tabs: [{ val: "start", pos: 1080 }] }),
      );
      expect(width).toBeCloseTo(36, 5);
    }, fakeMeasure);
  });

  test("w:doNotUseIndentAsNumberingTabStop sends the number to the first stop past it", () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        hangingList({
          tabs: [{ val: "start", pos: 1080 }],
          listNumberingTabIgnoresIndent: true,
        }),
      );
      expect(width).toBeCloseTo(72 - 24, 5);
    }, fakeMeasure);
  });

  test("w:doNotUseIndentAsNumberingTabStop without stops falls back to the indent", () => {
    withFakeTextMeasure(() => {
      const width = getListMarkerInlineWidth(
        hangingList({ listNumberingTabIgnoresIndent: true }),
      );
      expect(width).toBeCloseTo(36, 5);
    }, fakeMeasure);
  });
});

describe("resolveListMarkerFont", () => {
  test("selects independent CS typography for an Arabic marker", () => {
    const block = listBlock({
      listMarker: "ا.",
      listMarkerFormatting: {
        fontFamily: "Arial",
        complexScriptFontFamily: "Traditional Arabic",
        fontSize: 10,
        complexScriptFontSize: 16,
        bold: true,
        complexScriptBold: false,
        italic: false,
        complexScriptItalic: true,
        forceComplexScript: false,
      },
    });

    expect(resolveListMarkerFont(block)).toEqual({
      fontFamily: "Traditional Arabic",
      fontSize: 16,
      bold: false,
      italic: true,
    });
  });

  test("force-CS selects the complex slot for a Latin marker", () => {
    const block = listBlock({
      listMarker: "A.",
      listMarkerFormatting: {
        fontFamily: "Arial",
        complexScriptFontFamily: "Arabic Typesetting",
        fontSize: 10,
        complexScriptFontSize: 15,
        forceComplexScript: true,
      },
    });

    expect(resolveListMarkerFont(block)).toMatchObject({
      fontFamily: "Arabic Typesetting",
      fontSize: 15,
    });
  });

  test("keeps an alternate paired with the source that selected the primary", () => {
    const block = listBlock({
      listMarker: "1.",
      defaultAlternateFontFamily: "Default Alternate",
      listMarkerFormatting: { fontFamily: "Marker Face" },
    });
    block.runs = [
      {
        kind: "text",
        text: "body",
        fontFamily: "Body Face",
        alternateFontFamily: "Body Alternate",
      },
    ];

    expect(resolveListMarkerFont(block)).toMatchObject({
      fontFamily: "Marker Face",
    });
    expect(resolveListMarkerFont(block).alternateFontFamily).toBeUndefined();
  });

  test("preserves an independent hAnsi marker font slot", () => {
    const block = listBlock({
      listMarker: "é.",
      listMarkerFormatting: {
        fontFamily: "Arial",
        hAnsiFontFamily: "Times New Roman",
        hAnsiAlternateFontFamily: "Liberation Serif",
      },
    });

    expect(resolveListMarkerFont(block)).toMatchObject({
      fontFamily: "Arial",
      hAnsiFontFamily: "Times New Roman",
      hAnsiAlternateFontFamily: "Liberation Serif",
    });
  });

  test("selects CS typography when marker formatting sets w:rtl", () => {
    for (const listMarker of ["1.", "A.", "•", ""]) {
      const block = listBlock({
        listMarker,
        listMarkerFormatting: {
          fontFamily: "Arial",
          hAnsiFontFamily: "Times New Roman",
          hAnsiAlternateFontFamily: "Liberation Serif",
          complexScriptFontFamily: "Traditional Arabic",
          fontSize: 10,
          complexScriptFontSize: 14,
          rtl: true,
        },
      });

      const resolved = resolveListMarkerFont(block);
      expect(resolved).toMatchObject({
        fontFamily: "Traditional Arabic",
        fontSize: 14,
        rtl: true,
      });
      expect(resolved.hAnsiFontFamily).toBeUndefined();
      expect(resolved.hAnsiAlternateFontFamily).toBeUndefined();
    }
  });

  test("keeps western, CJK, and symbol fonts when CS does not apply", () => {
    const bidiOnly = listBlock({
      bidi: true,
      listMarker: "1.",
      listMarkerFormatting: {
        fontFamily: "Arial",
        complexScriptFontFamily: "Traditional Arabic",
        fontSize: 10,
        complexScriptFontSize: 14,
      },
    });
    expect(resolveListMarkerFont(bidiOnly)).toMatchObject({
      fontFamily: "Arial",
      fontSize: 10,
    });

    const symbolBullet = listBlock({
      bidi: true,
      listMarker: "•",
      listMarkerFormatting: {
        fontFamily: "Symbol",
        complexScriptFontFamily: "Traditional Arabic",
        fontSize: 10,
        complexScriptFontSize: 14,
        rtl: true,
      },
    });
    expect(resolveListMarkerFont(symbolBullet)).toMatchObject({
      fontFamily: "Symbol",
      fontSize: 10,
    });

    const cjkMarker = listBlock({
      listMarker: "一.",
      listMarkerFormatting: {
        fontFamily: "Arial",
        eastAsiaFontFamily: "Noto Serif CJK JP",
        complexScriptFontFamily: "Traditional Arabic",
        fontSize: 10,
        complexScriptFontSize: 14,
      },
    });
    expect(resolveListMarkerFont(cjkMarker)).toMatchObject({
      fontFamily: "Noto Serif CJK JP",
      fontSize: 10,
    });

    const explicitLtr = listBlock({
      bidi: true,
      listMarker: "1.",
      listMarkerFormatting: {
        fontFamily: "Arial",
        complexScriptFontFamily: "Traditional Arabic",
        fontSize: 10,
        complexScriptFontSize: 14,
        rtl: false,
      },
    });
    expect(resolveListMarkerFont(explicitLtr)).toMatchObject({
      fontFamily: "Arial",
      fontSize: 10,
    });
  });
});
