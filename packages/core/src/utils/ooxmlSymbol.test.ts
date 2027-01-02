import { describe, expect, test } from "bun:test";

import type { TextRun } from "../layout-engine/types";
import { splitCollapsibleLineEdgeSpaces } from "../layout-painter/renderParagraph";
import {
  decodeOoxmlSymbolCharacter,
  displayOoxmlSymbolCharacter,
  displayOoxmlSymbolText,
} from "./ooxmlSymbol";

test.each([
  {
    font: "Wingdings",
    codes: [
      { hex: "006F", codePoint: 0x00_6f },
      { hex: "F06F", codePoint: 0xf0_6f },
      { hex: "00A8", codePoint: 0x00_a8 },
      { hex: "f0a8", codePoint: 0xf0_a8 },
      { hex: "F0A8", codePoint: 0xf0_a8 },
    ],
    otherFonts: ["Wingdings 2", "Wingdings 3", "Symbol", "Webdings"],
  },
  {
    font: "Wingdings 2",
    codes: [
      { hex: "00A3", codePoint: 0x00_a3 },
      { hex: "f0a3", codePoint: 0xf0_a3 },
      { hex: "F0A3", codePoint: 0xf0_a3 },
    ],
    otherFonts: ["Wingdings", "Wingdings 3", "Symbol", "Webdings"],
  },
])(
  "keeps the empty square specific to $font",
  ({ font, codes, otherFonts }) => {
    for (const { hex, codePoint } of codes) {
      expect(displayOoxmlSymbolCharacter(` ${font} `, hex)).toBe("\u25fb");
      expect(decodeOoxmlSymbolCharacter(hex)).toBe(
        String.fromCodePoint(codePoint),
      );
      const raw = String.fromCodePoint(codePoint);
      const mixed = "o " + raw + "\uf088";
      expect(displayOoxmlSymbolText(font, mixed)).toBe(
        "o\u2001" + (codePoint >= 0xf0_00 ? "\u25fb" : raw) + "\uf088",
      );
      for (const otherFont of otherFonts) {
        expect(displayOoxmlSymbolText(otherFont, raw)).toBe(raw);
        expect(displayOoxmlSymbolCharacter(otherFont, hex)).toBe(
          decodeOoxmlSymbolCharacter(hex),
        );
      }
    }
  },
);

describe("ooxmlSymbol space mapping", () => {
  test("maps Wingdings family spaces (0x20 / 0xF020) to EM QUAD U+2001", () => {
    for (const font of [
      "Wingdings",
      "wingdings",
      " Wingdings 2 ",
      "Wingdings 3",
    ]) {
      expect(displayOoxmlSymbolCharacter(font, "0020")).toBe("\u2001");
      expect(displayOoxmlSymbolCharacter(font, "F020")).toBe("\u2001");
      expect(displayOoxmlSymbolText(font, " ")).toBe("\u2001");
      expect(displayOoxmlSymbolText(font, "\uF020")).toBe("\u2001");
      expect(displayOoxmlSymbolText(font, " \uF020")).toBe("\u2001\u2001");
    }
  });

  test("maps Webdings spaces (0x20 / 0xF020) to EN QUAD U+2000", () => {
    for (const font of ["Webdings", " webdings "]) {
      expect(displayOoxmlSymbolCharacter(font, "0020")).toBe("\u2000");
      expect(displayOoxmlSymbolCharacter(font, "F020")).toBe("\u2000");
      expect(displayOoxmlSymbolText(font, " ")).toBe("\u2000");
      expect(displayOoxmlSymbolText(font, "\uF020")).toBe("\u2000");
    }
  });

  test("leaves ordinary text runs, Symbol font spaces, and raw decoding untouched", () => {
    expect(displayOoxmlSymbolText(undefined, " ")).toBe(" ");
    expect(displayOoxmlSymbolText("Calibri", " a ")).toBe(" a ");
    expect(displayOoxmlSymbolText("Symbol", " ")).toBe(" ");
    expect(displayOoxmlSymbolCharacter("Symbol", "0020")).toBe(" ");
    expect(decodeOoxmlSymbolCharacter("0020")).toBe(" ");
    expect(decodeOoxmlSymbolCharacter("F020")).toBe("\uF020");
  });

  test("mapped symbol quad spaces do not collapse as trailing whitespace and retain strikethrough", () => {
    const wingdingsRun: TextRun = {
      kind: "text",
      text: displayOoxmlSymbolText("Wingdings", " "),
      fontFamily: "Wingdings",
      strike: true,
    };
    const webdingsRun: TextRun = {
      kind: "text",
      text: displayOoxmlSymbolText("Webdings", "\uF020"),
      fontFamily: "Webdings",
      strike: true,
    };

    const wingdingsResult = splitCollapsibleLineEdgeSpaces([wingdingsRun], {
      collapseLeading: false,
    });
    expect(wingdingsResult.runs).toEqual([wingdingsRun]);
    expect(wingdingsResult.collapsedTrailingRuns.size).toBe(0);

    const webdingsResult = splitCollapsibleLineEdgeSpaces([webdingsRun], {
      collapseLeading: false,
    });
    expect(webdingsResult.runs).toEqual([webdingsRun]);
    expect(webdingsResult.collapsedTrailingRuns.size).toBe(0);
  });
});
