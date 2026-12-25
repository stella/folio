import { describe, expect, test } from "bun:test";

import { resolveListTemplate } from "../prosemirror/listMarker";
import {
  computeListRendering,
  formatNumber,
  parseNumbering,
} from "./numberingParser";

const W =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const MC =
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';

// Word emits custom number formats (here: zero-padded to 4 digits) wrapped in
// mc:AlternateContent — the Choice carries the custom format, the Fallback a
// plain decimal for pre-w14 readers. Mirrors the numbering.xml from #765.
const NUMBERING_CUSTOM = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering ${W} ${MC}>
  <w:abstractNum w:abstractNumId="6">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <mc:AlternateContent>
        <mc:Choice Requires="w14">
          <w:numFmt w:val="custom" w:format="0001, 0002, 0003, ..."/>
        </mc:Choice>
        <mc:Fallback>
          <w:numFmt w:val="decimal"/>
        </mc:Fallback>
      </mc:AlternateContent>
      <w:lvlText w:val="[%1]"/>
      <w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="6"/></w:num>
</w:numbering>`;

describe("custom numFmt inside mc:AlternateContent (#765)", () => {
  const numbering = parseNumbering(NUMBERING_CUSTOM);

  test('reads w:numFmt val="custom" format="0001, ..." as custom, format and all', () => {
    expect(numbering.getLevel(1, 0)?.numFmt).toBe("custom");
    expect(numbering.getLevel(1, 0)?.numFmtFormat).toBe(
      "0001, 0002, 0003, ...",
    );
  });

  test("counts a 4-digit custom format in decimalZero4", () => {
    expect(computeListRendering({ numId: 1, ilvl: 0 }, numbering)?.numFmt).toBe(
      "decimalZero4",
    );
  });

  test("renders zero-padded markers through the lvlText template", () => {
    expect(
      resolveListTemplate({
        language: () => undefined,
        template: "[%1]",
        counters: [1],
        levelFormats: ["decimalZero4"],
      }),
    ).toBe("[0001]");
    expect(
      resolveListTemplate({
        language: () => undefined,
        template: "[%1]",
        counters: [12],
        levelFormats: ["decimalZero4"],
      }),
    ).toBe("[0012]");
    expect(
      resolveListTemplate({
        language: () => undefined,
        template: "[%1]",
        counters: [12_345],
        levelFormats: ["decimalZero4"],
      }),
    ).toBe("[12345]");
  });

  test("uses the mc:Fallback when the Choice format is not implemented", () => {
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering ${W} ${MC}>
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <mc:AlternateContent>
        <mc:Choice Requires="w16du">
          <w:numFmt w:val="futureFmt"/>
        </mc:Choice>
        <mc:Fallback>
          <w:numFmt w:val="lowerRoman"/>
        </mc:Fallback>
      </mc:AlternateContent>
      <w:lvlText w:val="%1."/>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
</w:numbering>`;
    expect(parseNumbering(xml).getLevel(1, 0)?.numFmt).toBe("lowerRoman");
  });

  test("custom 3- and 5-digit pad widths count in decimalZero3/5", () => {
    const xml = (
      format: string,
    ) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering ${W} ${MC}>
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <mc:AlternateContent>
        <mc:Choice Requires="w14">
          <w:numFmt w:val="custom" w:format="${format}"/>
        </mc:Choice>
        <mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback>
      </mc:AlternateContent>
      <w:lvlText w:val="%1."/>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
</w:numbering>`;
    const counterFormat = (format: string) =>
      computeListRendering({ numId: 1, ilvl: 0 }, parseNumbering(xml(format)))
        ?.numFmt;
    expect(counterFormat("001, 002, ...")).toBe("decimalZero3");
    expect(counterFormat("00001, ...")).toBe("decimalZero5");
    // 6+ digits clamp to 5.
    expect(counterFormat("0000001, ...")).toBe("decimalZero5");
  });

  test("an unrenderable custom format is kept verbatim and counts in decimal", () => {
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering ${W} ${MC}>
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0">
      <w:numFmt w:val="custom" w:format="ABC, DEF, ..."/>
      <w:lvlText w:val="%1."/>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
</w:numbering>`;
    expect(parseNumbering(xml).getLevel(1, 0)?.numFmt).toBe("custom");
    expect(parseNumbering(xml).getLevel(1, 0)?.numFmtFormat).toBe(
      "ABC, DEF, ...",
    );
    expect(
      computeListRendering({ numId: 1, ilvl: 0 }, parseNumbering(xml))?.numFmt,
    ).toBe("custom");
    expect(formatNumber(7, "custom")).toBe("7");
  });

  test("formatNumber pads the decimalZero family", () => {
    expect(formatNumber(7, "decimalZero")).toBe("07");
    expect(formatNumber(7, "decimalZero3")).toBe("007");
    expect(formatNumber(7, "decimalZero4")).toBe("0007");
    expect(formatNumber(7, "decimalZero5")).toBe("00007");
  });
});

test("computeListRendering carries parent and current level starts", () => {
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering ${W}>
  <w:abstractNum w:abstractNumId="8">
    <w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2."/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="3"><w:abstractNumId w:val="8"/></w:num>
</w:numbering>`;
  const numbering = parseNumbering(xml);

  expect(
    computeListRendering({ numId: 3, ilvl: 1 }, numbering)?.levelStarts,
  ).toEqual([3, 3]);
});

test("computeListRendering preserves explicit marker bold states", () => {
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering ${W}>
  <w:abstractNum w:abstractNumId="9">
    <w:lvl w:ilvl="0">
      <w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:rPr><w:b/></w:rPr>
    </w:lvl>
    <w:lvl w:ilvl="1">
      <w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2."/><w:rPr><w:b w:val="0"/></w:rPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="4"><w:abstractNumId w:val="9"/></w:num>
</w:numbering>`;
  const numbering = parseNumbering(xml);

  expect(
    computeListRendering({ numId: 4, ilvl: 0 }, numbering)?.markerFormatting
      ?.bold,
  ).toBe(true);
  expect(
    computeListRendering({ numId: 4, ilvl: 1 }, numbering)?.markerFormatting
      ?.bold,
  ).toBe(false);
});
