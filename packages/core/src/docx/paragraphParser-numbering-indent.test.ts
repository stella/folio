import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { listAttrsFromResolvedStyle } from "../prosemirror/styles/resolvedStyleAttrs";
import { createStyleResolver } from "../prosemirror/styles/styleResolver";
import { parseNumbering } from "./numberingParser";
import { parseParagraph } from "./paragraphParser";
import { serializeStylesXml } from "./serializer/stylesSerializer";
import { parseStyles } from "./styleParser";
import type { XmlElement } from "./xmlParser";
import { parseXmlDocument } from "./xmlParser";

// abstractNum 0 / numId 1 — level 0 carries the canonical numbered-list
// indent: left=720, hanging=360 (a half-inch hanging slot).
const NUMBERING_WITH_HANGING = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1."/>
      <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
</w:numbering>`;

const NUMBERING_WITHOUT_MARKER = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="4">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="none"/>
      <w:lvlText w:val=""/>
      <w:pPr><w:ind w:left="700" w:hanging="700"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="5"><w:abstractNumId w:val="4"/></w:num>
</w:numbering>`;

function parseParagraphXml(
  xml: string,
  numbering: ReturnType<typeof parseNumbering>,
) {
  const root = parseXmlDocument(xml) as XmlElement | null;
  if (!root) {
    throw new Error("Failed to parse paragraph XML");
  }
  return parseParagraph(root, null, null, numbering, null, null);
}

describe("paragraphParser direct ind vs numbering level indent", () => {
  const numbering = parseNumbering(NUMBERING_WITH_HANGING);

  test('w:firstLine="0" on a numbered paragraph cancels the level hanging', () => {
    // ECMA-376 §17.3.1.12: w:firstLine and w:hanging are one first-line
    // offset, so a direct zero replaces the level's hanging slot while the
    // level's w:left still applies.
    const paragraph = parseParagraphXml(
      `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr>
          <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
          <w:ind w:firstLine="0"/>
        </w:pPr>
        <w:r><w:t>Item</w:t></w:r>
      </w:p>`,
      numbering,
    );

    expect(paragraph.formatting?.indentLeft).toBe(720);
    expect(paragraph.formatting?.indentFirstLine ?? 0).toBeCloseTo(0);
    expect(paragraph.formatting?.hangingIndent ?? false).toBe(false);
  });

  test('w:hanging="0" on a numbered paragraph cancels the level hanging', () => {
    const paragraph = parseParagraphXml(
      `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr>
          <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
          <w:ind w:hanging="0"/>
        </w:pPr>
        <w:r><w:t>Item</w:t></w:r>
      </w:p>`,
      numbering,
    );

    expect(paragraph.formatting?.indentLeft).toBe(720);
    expect(paragraph.formatting?.indentFirstLine ?? 0).toBeCloseTo(0);
  });

  test('a direct w:left="0" w:firstLine="0" places the marker at the paragraph edge', () => {
    const paragraph = parseParagraphXml(
      `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr>
          <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
          <w:ind w:left="0" w:firstLine="0"/>
        </w:pPr>
        <w:r><w:t>Item</w:t></w:r>
      </w:p>`,
      numbering,
    );

    expect(paragraph.formatting?.indentLeft).toBe(0);
    expect(paragraph.formatting?.indentFirstLine ?? 0).toBeCloseTo(0);
    expect(paragraph.formatting?.hangingIndent ?? false).toBe(false);
  });

  test("non-zero w:firstLine overrides the level hanging", () => {
    const paragraph = parseParagraphXml(
      `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr>
          <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
          <w:ind w:firstLine="200"/>
        </w:pPr>
        <w:r><w:t>Item</w:t></w:r>
      </w:p>`,
      numbering,
    );

    expect(paragraph.formatting?.indentFirstLine).toBe(200);
    expect(paragraph.formatting?.hangingIndent).toBeUndefined();
  });

  test("non-zero w:hanging overrides the level hanging", () => {
    const paragraph = parseParagraphXml(
      `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr>
          <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
          <w:ind w:hanging="180"/>
        </w:pPr>
        <w:r><w:t>Item</w:t></w:r>
      </w:p>`,
      numbering,
    );

    expect(paragraph.formatting?.indentFirstLine).toBe(-180);
    expect(paragraph.formatting?.hangingIndent).toBe(true);
  });
});

describe("markerless numbering indentation", () => {
  const numbering = parseNumbering(NUMBERING_WITHOUT_MARKER);

  test("keeps the level left indent without creating an empty hanging slot", () => {
    const paragraph = parseParagraphXml(
      `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr></w:pPr>
        <w:r><w:t>Synthetic paragraph content.</w:t></w:r>
      </w:p>`,
      numbering,
    );

    expect(paragraph.listRendering?.numFmt).toBe("none");
    expect(paragraph.formatting?.indentLeft).toBe(700);
    expect(paragraph.formatting?.indentFirstLine).toBeUndefined();
    expect(paragraph.formatting?.hangingIndent).toBeUndefined();
  });

  test("preserves an explicitly authored hanging indent", () => {
    const paragraph = parseParagraphXml(
      `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:pPr>
          <w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr>
          <w:ind w:hanging="180"/>
        </w:pPr>
        <w:r><w:t>Synthetic paragraph content.</w:t></w:r>
      </w:p>`,
      numbering,
    );

    expect(paragraph.formatting?.indentFirstLine).toBe(-180);
    expect(paragraph.formatting?.hangingIndent).toBe(true);
  });
});

test("carries every relevant numbering-level start into list rendering", () => {
  const numbering =
    parseNumbering(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="8">
    <w:lvl w:ilvl="0"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2."/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="3"><w:abstractNumId w:val="8"/></w:num>
</w:numbering>`);
  const paragraph = parseParagraphXml(
    `<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr></w:pPr>
      <w:r><w:t>First visible child</w:t></w:r>
    </w:p>`,
    numbering,
  );

  expect(paragraph.listRendering).toHaveProperty("levelStarts", [3, 3]);
});

const W =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

// abstractNum 10 / numId 2 — level 0 carries a 360/360 hanging slot, the same
// level a style with its own wider indent references (#765 AppBody-Claim).
const NUMBERING_360 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering ${W}>
  <w:abstractNum w:abstractNumId="10">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="[Claim %1]"/>
      <w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="12">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:pStyle w:val="InheritedIndentNumbered"/>
      <w:lvlText w:val="%1."/>
      <w:pPr><w:ind w:left="586" w:hanging="432"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="2"><w:abstractNumId w:val="10"/></w:num>
  <w:num w:numId="4"><w:abstractNumId w:val="12"/></w:num>
</w:numbering>`;

// AppBody-Claim attaches numbering via the style pPr and defines its own wider
// indent (1134/1134); NoIndentNumbered attaches the same numbering but defines
// no indent of its own.
const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles ${W}>
  <w:style w:type="paragraph" w:styleId="ListParagraph">
    <w:name w:val="List Paragraph"/>
    <w:pPr><w:ind w:left="720"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="AppBody-Claim">
    <w:name w:val="AppBody-Claim"/>
    <w:basedOn w:val="ListParagraph"/>
    <w:pPr>
      <w:numPr><w:numId w:val="2"/></w:numPr>
      <w:ind w:left="1134" w:hanging="1134"/>
    </w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="NoIndentNumbered">
    <w:name w:val="NoIndentNumbered"/>
    <w:pPr>
      <w:numPr><w:numId w:val="2"/></w:numPr>
    </w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="InheritedIndentNumbered">
    <w:basedOn w:val="ListParagraph"/>
    <w:pPr><w:numPr><w:numId w:val="4"/></w:numPr></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="IndentInheritingChild">
    <w:basedOn w:val="InheritedIndentNumbered"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="ChildWithOwnIndent">
    <w:basedOn w:val="IndentInheritingChild"/>
    <w:pPr><w:ind w:left="1134"/></w:pPr>
  </w:style>
</w:styles>`;

function parseStyledParagraph(
  inner: string,
  styles: ReturnType<typeof parseStyles>,
  numbering: ReturnType<typeof parseNumbering>,
) {
  const root = parseXmlDocument(
    `<w:p ${W}>${inner}</w:p>`,
  ) as XmlElement | null;
  if (!root) {
    throw new Error("Failed to parse paragraph XML");
  }
  return parseParagraph(root, styles, null, numbering, null, null);
}

describe("style-attached numbering and indentation (#765)", () => {
  const numbering = parseNumbering(NUMBERING_360);
  const styles = parseStyles(STYLES_XML, null);

  test("style ind wins over numbering level ind when numPr comes from the style", () => {
    const para = parseStyledParagraph(
      '<w:pPr><w:pStyle w:val="AppBody-Claim"/></w:pPr>',
      styles,
      numbering,
    );
    expect(para.listRendering?.marker).toBe("[Claim %1]");
    // The level's 360/360 must NOT be baked into the paragraph formatting;
    // the style's 1134/1134 flows in via the style fallback downstream.
    expect(para.formatting?.indentLeft).toBeUndefined();
    expect(para.formatting?.indentFirstLine).toBeUndefined();
  });

  test("numbering level ind still applies when the style chain defines none", () => {
    const para = parseStyledParagraph(
      '<w:pPr><w:pStyle w:val="NoIndentNumbered"/></w:pPr>',
      styles,
      numbering,
    );
    expect(para.formatting?.indentLeft).toBe(360);
    expect(para.formatting?.indentFirstLine).toBe(-360);
  });

  test("a binding style's numbering level takes precedence over its base indent", () => {
    const para = parseStyledParagraph(
      '<w:pPr><w:pStyle w:val="InheritedIndentNumbered"/></w:pPr>',
      styles,
      numbering,
    );
    expect(para.formatting?.indentLeft).toBe(586);
    expect(para.formatting?.indentFirstLine).toBe(-432);

    const resolver = createStyleResolver({ styles: [...styles.values()] });
    const resolved = resolver.resolveParagraphStyle("InheritedIndentNumbered");
    expect(resolved.paragraphFormatting?.indentLeft).toBe(720);
    expect(listAttrsFromResolvedStyle(resolved, numbering)).toMatchObject({
      indentLeft: 586,
      indentFirstLine: -432,
      hangingIndent: true,
    });

    const reopenedStyles = parseStyles(
      serializeStylesXml({ styles: [...styles.values()] }),
      null,
    );
    const reopened = parseStyledParagraph(
      '<w:pPr><w:pStyle w:val="InheritedIndentNumbered"/></w:pPr>',
      reopenedStyles,
      numbering,
    );
    expect(reopened.formatting?.indentLeft).toBe(586);
  });

  test.each([
    ["IndentInheritingChild", 586, 586],
    ["ChildWithOwnIndent", undefined, 1134],
  ] as const)(
    "keeps the indent tier when %s inherits numbering",
    (styleId, modelIndent, effectiveIndent) => {
      const xml = `<w:pPr><w:pStyle w:val="${styleId}"/></w:pPr>`;
      const reopened = parseStyles(
        serializeStylesXml({ styles: [...styles.values()] }),
        null,
      );
      for (const definitions of [styles, reopened]) {
        expect(
          parseStyledParagraph(xml, definitions, numbering).formatting
            ?.indentLeft,
        ).toBe(modelIndent);
        const resolver = createStyleResolver({
          styles: [...definitions.values()],
        });
        expect(
          listAttrsFromResolvedStyle(
            resolver.resolveParagraphStyle(styleId),
            numbering,
          )?.indentLeft,
        ).toBe(effectiveIndent);
      }
    },
  );

  test("keeps an inherited indent below the numbering level after renaming a style", () => {
    const style = styles.get("InheritedIndentNumbered");
    if (!style) throw new Error("Expected the numbered style");
    const reopened = parseStyles(
      serializeStylesXml({
        styles: [...styles.values(), { ...style, styleId: "Alias" }],
      }),
      null,
    );
    const para = parseStyledParagraph(
      '<w:pPr><w:pStyle w:val="Alias"/></w:pPr>',
      reopened,
      numbering,
    );
    expect(para.formatting?.indentLeft).toBe(586);
  });

  test("numbering level ind still applies for direct (non-style) numPr", () => {
    const root = parseXmlDocument(
      `<w:p ${W}><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr></w:p>`,
    ) as XmlElement | null;
    if (!root) {
      throw new Error("Failed to parse paragraph XML");
    }
    const para = parseParagraph(root, null, null, numbering, null, null);
    expect(para.formatting?.indentLeft).toBe(360);
  });

  test("style-attached numbering records numPrFromStyle provenance", () => {
    const para = parseStyledParagraph(
      '<w:pPr><w:pStyle w:val="AppBody-Claim"/></w:pPr>',
      styles,
      numbering,
    );
    expect(para.formatting?.numPr).toBeUndefined();
    expect(para.formatting?.numPrFromStyle).toEqual(
      paragraphNumberingReference({ numId: 2 }),
    );
  });

  test("direct numPr records no provenance", () => {
    const para = parseStyledParagraph(
      '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr>',
      styles,
      numbering,
    );
    expect(para.formatting?.numPrFromStyle).toBeUndefined();
  });
});

// abstractNum 20 / numId 3 — two levels, so a level-only `w:numPr` has a level
// to move to and a marker that proves which one resolved.
const NUMBERING_TWO_LEVEL = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering ${W}>
  <w:abstractNum w:abstractNumId="20">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1."/>
    </w:lvl>
    <w:lvl w:ilvl="1">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1.%2."/>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="3"><w:abstractNumId w:val="20"/></w:num>
</w:numbering>`;

// LegalHeading1 names the `w:num`; LegalHeading2 states only the level and
// inherits the id through `w:basedOn` — the shape Word writes for a numbered
// heading family.
const LEVEL_ONLY_STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles ${W}>
  <w:style w:type="paragraph" w:styleId="LegalHeading1">
    <w:name w:val="LegalHeading1"/>
    <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="LegalHeading2">
    <w:name w:val="LegalHeading2"/>
    <w:basedOn w:val="LegalHeading1"/>
    <w:pPr><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr>
  </w:style>
</w:styles>`;

describe("w:numId and w:ilvl inherit independently", () => {
  const numbering = parseNumbering(NUMBERING_TWO_LEVEL);
  const styles = parseStyles(LEVEL_ONLY_STYLES_XML, null);

  test("a style that states only w:ilvl keeps the id from its basedOn chain", () => {
    const para = parseStyledParagraph(
      '<w:pPr><w:pStyle w:val="LegalHeading2"/></w:pPr>',
      styles,
      numbering,
    );

    expect(para.listRendering?.numId).toBe(3);
    expect(para.listRendering?.level).toBe(1);
    expect(para.listRendering?.marker).toBe("%1.%2.");
  });

  test("a direct level-only w:numPr keeps the id the style supplies", () => {
    // Demoting a styled list paragraph in Word writes the level alone into
    // w:pPr. Reading that as a whole replacement dropped the id and left the
    // paragraph unnumbered.
    const para = parseStyledParagraph(
      '<w:pPr><w:pStyle w:val="LegalHeading1"/><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr>',
      styles,
      numbering,
    );

    expect(para.listRendering?.numId).toBe(3);
    expect(para.listRendering?.level).toBe(1);
    expect(para.listRendering?.marker).toBe("%1.%2.");
  });

  test("a direct level-only w:numPr still records the style as the id's source", () => {
    const para = parseStyledParagraph(
      '<w:pPr><w:pStyle w:val="LegalHeading1"/><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr>',
      styles,
      numbering,
    );

    expect(para.formatting?.numPr).toEqual({ kind: "levelOnly", ilvl: 1 });
    // The style tier, not the merged value: the serializer drops only a numPr
    // the paragraph never stated.
    expect(para.formatting?.numPrFromStyle).toEqual(
      paragraphNumberingReference({ numId: 3, ilvl: 0 }),
    );
  });

  test('a direct w:numId w:val="0" switches the style numbering off', () => {
    // ECMA-376 §17.9.18: numId 0 is the null numbering definition.
    const para = parseStyledParagraph(
      '<w:pPr><w:pStyle w:val="LegalHeading1"/><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr>',
      styles,
      numbering,
    );

    expect(para.listRendering).toBeUndefined();
    expect(para.formatting?.numPrFromStyle).toBeUndefined();
  });
});

test(
  "numbering defaults omit neutral zeros and preserve indentation overrides",
  async () => {
    await assertProperty(
      fc.property(
        fc.record({
          left: fc.constantFrom(0, 360, 720),
          firstLine: fc.constantFrom(0, 180, 360),
          styled: fc.boolean(),
          styleLeft: fc.boolean(),
          styleFirstLine: fc.boolean(),
          directZero: fc.boolean(),
          explicitStyle: fc.boolean(),
        }),
        ({
          left,
          firstLine,
          styled,
          styleLeft,
          styleFirstLine,
          directZero,
          explicitStyle,
        }) => {
          const numPr =
            '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
          const styles = parseStyles(
            `<w:styles ${W}><w:style w:type="paragraph" w:styleId="Numbered" w:default="1"><w:name w:val="Numbered"/><w:pPr>${styled ? numPr : ""}<w:ind ${styleLeft ? 'w:left="720"' : ""} ${styleFirstLine ? 'w:hanging="360"' : ""}/></w:pPr></w:style></w:styles>`,
            null,
          );
          const numbering = parseNumbering(
            NUMBERING_WITH_HANGING.replace(
              'w:left="720" w:hanging="360"',
              `w:left="${left}" w:firstLine="${firstLine}"`,
            ),
          );
          const paragraph = parseStyledParagraph(
            `<w:pPr>${styled || explicitStyle ? '<w:pStyle w:val="Numbered"/>' : ""}${styled ? "" : numPr}${directZero ? '<w:ind w:left="0" w:firstLine="0"/>' : ""}</w:pPr>`,
            styles,
            numbering,
          );
          let expectedLeft: number | undefined;
          let expectedFirstLine: number | undefined;
          if (directZero) {
            expectedLeft = 0;
            expectedFirstLine = 0;
          } else {
            if (!(styled && styleLeft) && (left !== 0 || styleLeft))
              expectedLeft = left;
            if (
              !(styled && styleFirstLine) &&
              (firstLine !== 0 || styleFirstLine)
            )
              expectedFirstLine = firstLine;
          }
          expect(paragraph.formatting?.indentLeft).toBe(expectedLeft);
          expect(paragraph.formatting?.indentFirstLine).toBe(expectedFirstLine);
        },
      ),
      {
        numRuns: 100,
        id: "numbering defaults omit neutral zeros and preserve indentation overrides",
      },
    );
  },
  propertyTestTimeout(10_000),
);
