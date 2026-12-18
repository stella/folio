import { describe, expect, test } from "bun:test";

import type { TextRun } from "../layout-engine/types";
import { splitCollapsibleLineEdgeSpaces } from "../layout-painter/renderParagraph";
import {
  decodeOoxmlSymbolCharacter,
  displayOoxmlSymbolCharacter,
  displayOoxmlSymbolText,
} from "./ooxmlSymbol";

test("keeps the empty box specific to the authored symbol face", () => {
  for (const code of ["00A8", "f0a8"]) {
    expect(displayOoxmlSymbolCharacter(" Wingdings ", code)).toBe("◻");
    for (const font of ["Wingdings 2", "Symbol", "Webdings"]) {
      expect(displayOoxmlSymbolCharacter(font, code)).toBe(
        decodeOoxmlSymbolCharacter(code),
      );
    }
  }
  expect(decodeOoxmlSymbolCharacter("F0A8")).toBe(
    String.fromCodePoint(0xf0_a8),
  );
});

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

    const wingdingsResult = splitCollapsibleLineEdgeSpaces(
      [wingdingsRun],
      false,
    );
    expect(wingdingsResult.runs).toEqual([wingdingsRun]);
    expect(wingdingsResult.collapsedTrailingRuns.size).toBe(0);

    const webdingsResult = splitCollapsibleLineEdgeSpaces([webdingsRun], false);
    expect(webdingsResult.runs).toEqual([webdingsRun]);
    expect(webdingsResult.collapsedTrailingRuns.size).toBe(0);
  });
});
