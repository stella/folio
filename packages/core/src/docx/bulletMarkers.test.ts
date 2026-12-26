import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { toFlowBlocks } from "../layout-bridge/convert/toFlowBlocks";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document, Paragraph } from "../types/document";
import {
  lookupOoxmlSymbolUnicodeTwin,
  SYMBOL_BULLET_ENTRIES_BY_FONT,
} from "../utils/ooxmlSymbol";
import { parseBlockContent } from "./blockContentParser";
import { convertBulletToUnicode } from "./bulletMarkers";
import { parseNumbering } from "./numberingParser";
import type { XmlElement } from "./xmlParser";
import { parseXmlDocument } from "./xmlParser";

setDefaultTimeout(propertyTestTimeout(15_000));

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

const bulletLevel = (ilvl: number, text: string, font?: string): string =>
  `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="bullet"/>` +
  `<w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/>` +
  (font === undefined
    ? ""
    : `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:hint="default"/></w:rPr>`) +
  `</w:lvl>`;

const NUMBERING = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="${W}">
  <w:abstractNum w:abstractNumId="0">
    ${bulletLevel(0, "o", "Courier New")}
    ${bulletLevel(1, "o", "Wingdings")}
    ${bulletLevel(2, "o")}
    ${bulletLevel(3, "§", "Arial")}
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
</w:numbering>`;

const parseListParagraphs = (levels: number[]): Paragraph[] => {
  const numbering = parseNumbering(NUMBERING);
  const body = levels
    .map(
      (ilvl) =>
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr></w:pPr>` +
        `<w:r><w:t>Item</w:t></w:r></w:p>`,
    )
    .join("");
  const root = parseXmlDocument(
    `<w:body xmlns:w="${W}">${body}</w:body>`,
  ) as XmlElement | null;
  if (!root) {
    throw new Error("Failed to parse body XML");
  }
  return parseBlockContent(root, null, null, numbering, null, null).filter(
    (block): block is Paragraph => block.type === "paragraph",
  );
};

const layoutMarkers = (paragraphs: Paragraph[]): (string | undefined)[] => {
  const document: Document = { package: { document: { content: paragraphs } } };
  return toFlowBlocks(toProseDoc(document))
    .filter((block) => block.kind === "paragraph")
    .map((block) => block.attrs?.listMarker);
};

describe("bullet w:lvlText characters", () => {
  test("paint a Latin character in a text font as the character itself", () => {
    const paragraphs = parseListParagraphs([0, 3]);

    expect(
      paragraphs.map((paragraph) => paragraph.listRendering?.marker),
    ).toEqual(["o", "§"]);
    expect(layoutMarkers(paragraphs)).toEqual(["o", "§"]);
  });

  test("read the same character as a symbol-font code in a symbol face or without a face", () => {
    const paragraphs = parseListParagraphs([1, 2]);

    // In Wingdings, 0x6F ("o") is `box3` (□); without a named face, legacy
    // default maps bare "o" to ○.
    expect(
      paragraphs.map((paragraph) => paragraph.listRendering?.marker),
    ).toEqual(["□", "○"]);
    expect(layoutMarkers(paragraphs)).toEqual(["□", "○"]);
  });

  test("keeps symbol-font private-use codes mapped whatever face is named", () => {
    expect(convertBulletToUnicode("", "Courier New")).toBe("•");
    expect(convertBulletToUnicode("", "Wingdings")).toBe("■");
  });

  test("maps every code in each symbol font table for both low-byte and 0xF0xx forms", () => {
    for (const [font, entries] of Object.entries(
      SYMBOL_BULLET_ENTRIES_BY_FONT,
    )) {
      for (const [low, expected] of entries) {
        expect(convertBulletToUnicode(String.fromCodePoint(low), font)).toBe(
          expected,
        );
        expect(
          convertBulletToUnicode(String.fromCodePoint(0xf0_00 + low), font),
        ).toBe(expected);
      }
    }
  });

  test("does not leak one symbol font's code table into another symbol font", async () => {
    const fonts = Object.keys(SYMBOL_BULLET_ENTRIES_BY_FONT) as Array<
      keyof typeof SYMBOL_BULLET_ENTRIES_BY_FONT
    >;
    const mapsByFont = new Map(
      fonts.map((font) => [
        font,
        new Map<number, string>(SYMBOL_BULLET_ENTRIES_BY_FONT[font]),
      ]),
    );

    // Explicit check: Symbol 0x6C–0x77 are Greek letters, never Wingdings boxes.
    for (const greekCode of [0x6c, 0x6d, 0x70, 0x71]) {
      expect(lookupOoxmlSymbolUnicodeTwin(greekCode, "Symbol")).toBeUndefined();
      expect(
        lookupOoxmlSymbolUnicodeTwin(0xf0_00 + greekCode, "Symbol"),
      ).toBeUndefined();
    }

    await fc.assert(
      fc.property(
        fc.constantFrom(...fonts),
        fc.constantFrom(...fonts),
        fc.boolean(),
        (fontX, fontY, usePua) => {
          const mapX = mapsByFont.get(fontX)!;
          const mapY = mapsByFont.get(fontY)!;
          for (const [low, glyphY] of mapY) {
            const code = usePua ? 0xf0_00 + low : low;
            const resolvedX = lookupOoxmlSymbolUnicodeTwin(code, fontX);
            const expectedX = mapX.get(low);
            expect(resolvedX).toBe(expectedX);
            if (expectedX === undefined) {
              expect(resolvedX).not.toBe(glyphY);
            }
          }
        },
      ),
      propertyConfig(),
    );
  });

  test("shows an unmapped symbol-font code as a round bullet", async () => {
    await fc.assert(
      fc.property(
        fc.constantFrom(...Object.keys(SYMBOL_BULLET_ENTRIES_BY_FONT)),
        fc.oneof(
          fc.integer({ min: 0x21, max: 0x7e }),
          fc.integer({ min: 0xa1, max: 0xff }),
        ),
        (font, code) => {
          fc.pre(lookupOoxmlSymbolUnicodeTwin(code, font) === undefined);
          const char = String.fromCodePoint(code);
          const keepsAscii =
            font === "symbol" && code < 0x7f && !/[A-Za-z]/u.test(char);
          expect(convertBulletToUnicode(char, font)).toBe(
            keepsAscii ? char : "\u2022",
          );
          expect(
            convertBulletToUnicode(String.fromCodePoint(0xf0_00 + code), font),
          ).toBe("\u2022");
        },
      ),
      propertyConfig(),
    );
  });

  test("keeps the letter U+00D8 when no face is named", () => {
    expect(convertBulletToUnicode("\u00d8")).toBe("\u00d8");
    expect(convertBulletToUnicode("\uf0d8")).toBe("\u27a2");
  });
});
