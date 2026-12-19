import { describe, expect, test } from "bun:test";

import { XmlResourceLimitError } from "@stll/docx-core/xml/limits";

import { withFakeTextMeasure } from "../layout-engine/measure/__tests__/fakeTextMeasure";
import {
  measureParagraph,
  NO_FIELD_VALUES,
} from "../layout-engine/measure/measureParagraph";
import {
  ommlToMathml,
  projectMathLayout,
  sharedMathRunFontSize,
} from "./mathToMathml";
import { parseXmlDocument } from "./xmlParser";

const MATH_NS =
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';

test("fits a stacked radical using its painted math font and visible tokens", () => {
  const ommlXml = `<m:oMath ${MATH_NS}><m:rad><m:e><m:nary>
    <m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr>
    <m:sub><m:r><m:t>k=0</m:t></m:r></m:sub>
    <m:sup><m:r><m:t>n</m:t></m:r></m:sup>
    <m:e><m:r><m:t>x</m:t></m:r></m:e>
  </m:nary></m:e></m:rad></m:oMath>`;
  const mathLayout = projectMathLayout(ommlXml);
  const measure = (fontFamily: string, plainText: string) =>
    measureParagraph(
      {
        kind: "paragraph",
        id: "equation",
        runs: [
          { kind: "text", text: "See " },
          {
            kind: "math",
            display: "inline",
            ommlXml,
            plainText,
            fontFamily,
            mathLayout,
          },
        ],
      },
      45,
      { fieldValues: NO_FIELD_VALUES },
    );

  withFakeTextMeasure(
    () => {
      const narrow = measure("Compact Math Face", "∑");
      const wide = measure("Wide Math Face", "∑");
      expect(narrow.lines).toHaveLength(1);
      expect(wide.lines).toHaveLength(2);
      expect(wide.lines.at(1)?.lineHeight).toBeGreaterThan(35);
      expect(measure("Wide Math Face", "radical with limits over x")).toEqual(
        wide,
      );
    },
    {
      charWidth: (_char, font) => {
        if (font.includes("Wide Math Face")) return 12;
        return font.includes("Compact Math Face") ? 3 : 5;
      },
    },
  );
});

function parse(xml: string) {
  const root = parseXmlDocument(xml);
  if (!root) {
    throw new Error("Failed to parse OMML fixture");
  }
  return root;
}

describe("sharedMathRunFontSize", () => {
  test("returns a common explicit size for every math run", () => {
    const omml =
      `<m:oMath ${MATH_NS} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `<m:r><w:rPr><w:sz w:val="24"/></w:rPr><m:t>x</m:t></m:r>` +
      `<m:r><w:rPr><w:sz w:val="24"/></w:rPr><m:t>y</m:t></m:r></m:oMath>`;

    expect(sharedMathRunFontSize(omml)).toBe(12);
  });

  test("recognizes strict OOXML math and run namespaces", () => {
    const omml =
      '<q:oMath xmlns:q="http://purl.oclc.org/ooxml/officeDocument/math" ' +
      'xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main">' +
      '<q:r><w:rPr><w:sz w:val="30"/></w:rPr><q:t>x</q:t></q:r></q:oMath>';

    expect(sharedMathRunFontSize(omml)).toBe(15);
  });

  test("bounds model-provided OMML before parsing", () => {
    const deeplyNested =
      `<m:oMath ${MATH_NS}>` +
      "<m:r>".repeat(100) +
      "<m:t>x</m:t>" +
      "</m:r>".repeat(100) +
      "</m:oMath>";

    expect(() => sharedMathRunFontSize(deeplyNested)).toThrow(
      XmlResourceLimitError,
    );
  });

  test("leaves mixed, partially sized, and wrong-namespace runs inherited", () => {
    const mathStart = `<m:oMath ${MATH_NS} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">`;
    expect(
      sharedMathRunFontSize(
        `${mathStart}<m:r><w:rPr><w:sz w:val="24"/></w:rPr><m:t>x</m:t></m:r>` +
          `<m:r><w:rPr><w:sz w:val="28"/></w:rPr><m:t>y</m:t></m:r></m:oMath>`,
      ),
    ).toBeUndefined();
    expect(
      sharedMathRunFontSize(
        `${mathStart}<m:r><w:rPr><w:sz w:val="24"/></w:rPr><m:t>x</m:t></m:r>` +
          `<m:r><m:t>y</m:t></m:r></m:oMath>`,
      ),
    ).toBeUndefined();
    expect(
      sharedMathRunFontSize(
        `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="urn:wrong">` +
          `<m:r><w:rPr><w:sz w:val="24"/></w:rPr><m:t>x</m:t></m:r></m:oMath>`,
      ),
    ).toBeUndefined();
  });
});

describe("ommlToMathml — root + display", () => {
  test("returns null for a non-OMML element", () => {
    const root = parse(`<w:p xmlns:w="urn"/>`);
    expect(ommlToMathml(root)).toBeNull();
  });

  test("emits inline <math> for <m:oMath>", () => {
    const omml = parse(`<m:oMath ${MATH_NS}><m:r><m:t>x</m:t></m:r></m:oMath>`);
    const mml = ommlToMathml(omml);
    expect(mml).toContain('<math xmlns="http://www.w3.org/1998/Math/MathML">');
    expect(mml).not.toContain('display="block"');
    expect(mml).toContain("<mi>x</mi>");
  });

  test("emits display=block for <m:oMathPara>", () => {
    const omml = parse(
      `<m:oMathPara ${MATH_NS}><m:oMath><m:r><m:t>y</m:t></m:r></m:oMath></m:oMathPara>`,
    );
    const mml = ommlToMathml(omml);
    expect(mml).toContain('display="block"');
    expect(mml).toContain("<mi>y</mi>");
  });

  test("returns null when conversion yields no body content", () => {
    const omml = parse(`<m:oMath ${MATH_NS}/>`);
    expect(ommlToMathml(omml)).toBeNull();
  });
});

describe("ommlToMathml — run tokenisation", () => {
  test("classifies digits into <mn>", () => {
    const omml = parse(
      `<m:oMath ${MATH_NS}><m:r><m:t>123</m:t></m:r></m:oMath>`,
    );
    expect(ommlToMathml(omml)).toContain("<mn>123</mn>");
  });

  test("classifies letters into per-character <mi>", () => {
    const omml = parse(
      `<m:oMath ${MATH_NS}><m:r><m:t>ab</m:t></m:r></m:oMath>`,
    );
    const mml = ommlToMathml(omml);
    expect(mml).toContain("<mi>a</mi>");
    expect(mml).toContain("<mi>b</mi>");
  });

  test("classifies operators into <mo>", () => {
    const omml = parse(
      `<m:oMath ${MATH_NS}><m:r><m:t>x+1</m:t></m:r></m:oMath>`,
    );
    const mml = ommlToMathml(omml);
    expect(mml).toContain("<mi>x</mi>");
    expect(mml).toContain("<mo>+</mo>");
    expect(mml).toContain("<mn>1</mn>");
  });

  test("treats decimal points as part of the digit cluster", () => {
    const omml = parse(
      `<m:oMath ${MATH_NS}><m:r><m:t>3.14</m:t></m:r></m:oMath>`,
    );
    expect(ommlToMathml(omml)).toContain("<mn>3.14</mn>");
  });

  test("escapes XML metacharacters in math text", () => {
    const omml = parse(
      `<m:oMath ${MATH_NS}><m:r><m:t>a&lt;b</m:t></m:r></m:oMath>`,
    );
    const mml = ommlToMathml(omml);
    expect(mml).toContain("&lt;");
    expect(mml).not.toContain("<b>");
  });

  test("handles Greek letters as identifiers", () => {
    const omml = parse(`<m:oMath ${MATH_NS}><m:r><m:t>α</m:t></m:r></m:oMath>`);
    expect(ommlToMathml(omml)).toContain("<mi>α</mi>");
  });

  test("handles Letterlike and Mathematical Alphanumeric Symbols as identifiers", () => {
    const omml = parse(
      `<m:oMath ${MATH_NS}><m:r><m:t>ℏ𝑥</m:t></m:r></m:oMath>`,
    );
    const mml = ommlToMathml(omml);
    expect(mml).toContain("<mi>ℏ</mi>");
    expect(mml).toContain("<mi>𝑥</mi>");
  });
});

describe("ommlToMathml — fractions and scripts", () => {
  test("converts <m:f> into <mfrac>", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:f>
          <m:num><m:r><m:t>1</m:t></m:r></m:num>
          <m:den><m:r><m:t>2</m:t></m:r></m:den>
        </m:f>
      </m:oMath>
    `);
    const mml = ommlToMathml(omml);
    expect(mml).toContain("<mfrac>");
    expect(mml).toContain("<mn>1</mn>");
    expect(mml).toContain("<mn>2</mn>");
  });

  test("converts no-bar fractions into mfrac linethickness=0", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:f>
          <m:fPr><m:type m:val="noBar"/></m:fPr>
          <m:num><m:r><m:t>1</m:t></m:r></m:num>
          <m:den><m:r><m:t>2</m:t></m:r></m:den>
        </m:f>
      </m:oMath>
    `);
    expect(ommlToMathml(omml)).toContain('<mfrac linethickness="0">');
  });

  test("converts <m:sSup> into <msup>", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:sSup>
          <m:e><m:r><m:t>x</m:t></m:r></m:e>
          <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
        </m:sSup>
      </m:oMath>
    `);
    const mml = ommlToMathml(omml);
    expect(mml).toContain("<msup>");
    expect(mml).toContain("<mi>x</mi>");
    expect(mml).toContain("<mn>2</mn>");
  });

  test("converts <m:sSub> into <msub>", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:sSub>
          <m:e><m:r><m:t>x</m:t></m:r></m:e>
          <m:sub><m:r><m:t>i</m:t></m:r></m:sub>
        </m:sSub>
      </m:oMath>
    `);
    expect(ommlToMathml(omml)).toContain("<msub>");
  });

  test("converts <m:sSubSup> into <msubsup>", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:sSubSup>
          <m:e><m:r><m:t>x</m:t></m:r></m:e>
          <m:sub><m:r><m:t>i</m:t></m:r></m:sub>
          <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
        </m:sSubSup>
      </m:oMath>
    `);
    expect(ommlToMathml(omml)).toContain("<msubsup>");
  });
});

describe("ommlToMathml — radicals", () => {
  test("converts a degree-less <m:rad> into <msqrt>", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:rad>
          <m:deg/>
          <m:e><m:r><m:t>2</m:t></m:r></m:e>
        </m:rad>
      </m:oMath>
    `);
    expect(ommlToMathml(omml)).toContain("<msqrt>");
  });

  test("converts a <m:rad> with explicit degree into <mroot>", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:rad>
          <m:deg><m:r><m:t>3</m:t></m:r></m:deg>
          <m:e><m:r><m:t>x</m:t></m:r></m:e>
        </m:rad>
      </m:oMath>
    `);
    const mml = ommlToMathml(omml);
    expect(mml).toContain("<mroot>");
    expect(mml).toContain("<mn>3</mn>");
  });
});

describe("ommlToMathml — n-ary operators", () => {
  test("converts a summation with sub+sup into <msubsup>", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:nary>
          <m:naryPr><m:chr m:val="∑"/></m:naryPr>
          <m:sub><m:r><m:t>i=1</m:t></m:r></m:sub>
          <m:sup><m:r><m:t>n</m:t></m:r></m:sup>
          <m:e><m:r><m:t>i</m:t></m:r></m:e>
        </m:nary>
      </m:oMath>
    `);
    const mml = ommlToMathml(omml);
    expect(mml).toContain("<mo>∑</mo>");
    expect(mml).toContain("<msubsup>");
  });

  test("converts an integral using limLoc=undOvr into <munderover>", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:nary>
          <m:naryPr><m:chr m:val="∫"/><m:limLoc m:val="undOvr"/></m:naryPr>
          <m:sub><m:r><m:t>0</m:t></m:r></m:sub>
          <m:sup><m:r><m:t>1</m:t></m:r></m:sup>
          <m:e><m:r><m:t>x</m:t></m:r></m:e>
        </m:nary>
      </m:oMath>
    `);
    const mml = ommlToMathml(omml);
    expect(mml).toContain("<mo>∫</mo>");
    expect(mml).toContain("<munderover>");
  });
});

describe("ommlToMathml — delimiters, matrices, accents", () => {
  test("wraps <m:d> children in begChr/endChr operators", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:d>
          <m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr>
          <m:e><m:r><m:t>x</m:t></m:r></m:e>
        </m:d>
      </m:oMath>
    `);
    const mml = ommlToMathml(omml);
    expect(mml).toContain("<mo>[</mo>");
    expect(mml).toContain("<mo>]</mo>");
  });

  test("converts <m:m>/<m:mr>/<m:e> into <mtable>/<mtr>/<mtd>", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:m>
          <m:mr>
            <m:e><m:r><m:t>a</m:t></m:r></m:e>
            <m:e><m:r><m:t>b</m:t></m:r></m:e>
          </m:mr>
          <m:mr>
            <m:e><m:r><m:t>c</m:t></m:r></m:e>
            <m:e><m:r><m:t>d</m:t></m:r></m:e>
          </m:mr>
        </m:m>
      </m:oMath>
    `);
    const mml = ommlToMathml(omml);
    expect(mml).toContain("<mtable>");
    expect((mml ?? "").match(/<mtr>/gu)?.length).toBe(2);
    expect((mml ?? "").match(/<mtd>/gu)?.length).toBe(4);
  });

  test('converts <m:acc> into <mover accent="true">', () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:acc>
          <m:accPr><m:chr m:val="̂"/></m:accPr>
          <m:e><m:r><m:t>x</m:t></m:r></m:e>
        </m:acc>
      </m:oMath>
    `);
    const mml = ommlToMathml(omml);
    expect(mml).toContain('<mover accent="true">');
  });

  test("defaults an unpositioned bar below its body", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:bar><m:e><m:r><m:t>x</m:t></m:r></m:e></m:bar>
      </m:oMath>
    `);

    expect(ommlToMathml(omml)).toContain("<munder>");
  });

  test("defaults top group characters to the overbrace glyph", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:groupChr>
          <m:groupChrPr><m:pos m:val="top"/></m:groupChrPr>
          <m:e><m:r><m:t>x</m:t></m:r></m:e>
        </m:groupChr>
      </m:oMath>
    `);
    const mml = ommlToMathml(omml);
    expect(mml).toContain("<mover>");
    expect(mml).toContain('<mo stretchy="true">⏞</mo>');
  });
});

describe("ommlToMathml — graceful degradation", () => {
  test("degrades unknown OMML elements to their children", () => {
    // `<m:unknownThing>` isn't an OMML element we model — wrap the run
    // anyway so its text survives.
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:unknownThing>
          <m:r><m:t>z</m:t></m:r>
        </m:unknownThing>
      </m:oMath>
    `);
    const mml = ommlToMathml(omml);
    expect(mml).toContain("<mi>z</mi>");
  });

  test("drops property-only elements without emitting output", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:r><m:rPr><m:nor/></m:rPr><m:t>k</m:t></m:r>
      </m:oMath>
    `);
    const mml = ommlToMathml(omml);
    // `<m:rPr>` should not bleed into MathML output.
    expect(mml).not.toContain("rPr");
    expect(mml).not.toContain("<nor");
    expect(mml).toContain('<mi mathvariant="normal">k</mi>');
  });

  test("preserves explicit OMML run styles", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>x</m:t></m:r>
        <m:r><m:rPr><m:sty m:val="b"/></m:rPr><m:t>y</m:t></m:r>
        <m:r><m:rPr><m:sty m:val="bi"/></m:rPr><m:t>z</m:t></m:r>
      </m:oMath>
    `);
    const mml = ommlToMathml(omml);
    expect(mml).toContain('<mi mathvariant="normal">x</mi>');
    expect(mml).toContain('<mi mathvariant="bold">y</mi>');
    expect(mml).toContain('<mi mathvariant="bold-italic">z</mi>');
  });

  test("preserves normal OMML run styling", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:r><m:rPr><m:nor/></m:rPr><m:t>k</m:t></m:r>
      </m:oMath>
    `);
    expect(ommlToMathml(omml)).toContain('<mi mathvariant="normal">k</mi>');
  });

  test("applies run styles to numbers and operators", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:r><m:rPr><m:sty m:val="b"/></m:rPr><m:t>x+2</m:t></m:r>
      </m:oMath>
    `);
    const mathml = ommlToMathml(omml);
    expect(mathml).toContain('<mi mathvariant="bold">x</mi>');
    expect(mathml).toContain('<mo mathvariant="bold">+</mo>');
    expect(mathml).toContain('<mn mathvariant="bold">2</mn>');
  });

  test("ignores a normal-style property explicitly disabled by value", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:r><m:rPr><m:nor m:val="0"/></m:rPr><m:t>k</m:t></m:r>
      </m:oMath>
    `);
    expect(ommlToMathml(omml)).toContain("<mi>k</mi>");
    expect(ommlToMathml(omml)).not.toContain('mathvariant="normal"');
  });

  test("a disabled normal-text switch keeps the explicit math style", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS}>
        <m:r><m:rPr><m:nor m:val="0"/><m:sty m:val="b"/></m:rPr><m:t>k</m:t></m:r>
      </m:oMath>
    `);
    expect(ommlToMathml(omml)).toContain('<mi mathvariant="bold">k</mi>');
  });

  test("ignores same-named run properties from a foreign namespace", () => {
    const omml = parse(`
      <m:oMath ${MATH_NS} xmlns:x="urn:foreign">
        <m:r><m:rPr><x:sty m:val="p"/></m:rPr><m:t>k</m:t></m:r>
      </m:oMath>
    `);
    expect(ommlToMathml(omml)).toContain("<mi>k</mi>");
    expect(ommlToMathml(omml)).not.toContain('mathvariant="normal"');
  });
});

const WORD_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

function convert(body: string): string {
  const mathml = ommlToMathml(
    parse(`<m:oMath ${MATH_NS} ${WORD_NS}>${body}</m:oMath>`),
  );
  if (mathml === null) {
    throw new Error("OMML fixture produced no MathML");
  }
  return mathml;
}

describe("ommlToMathml — run color and background", () => {
  test("paints every token of a run in its w:color", () => {
    const mathml = convert(
      '<m:r><w:rPr><w:color w:val="c00000"/></w:rPr><m:t>x+2</m:t></m:r>',
    );
    expect(mathml).toContain('<mi mathcolor="#C00000">x</mi>');
    expect(mathml).toContain('<mo mathcolor="#C00000">+</mo>');
    expect(mathml).toContain('<mn mathcolor="#C00000">2</mn>');
  });

  test("an automatic or malformed w:color paints no color", () => {
    expect(
      convert('<m:r><w:rPr><w:color w:val="auto"/></w:rPr><m:t>x</m:t></m:r>'),
    ).toContain("<mi>x</mi>");
    expect(
      convert('<m:r><w:rPr><w:color w:val="F00"/></w:rPr><m:t>x</m:t></m:r>'),
    ).not.toContain("mathcolor");
  });

  test("keeps the math style beside the color", () => {
    expect(
      convert(
        '<m:r><m:rPr><m:sty m:val="b"/></m:rPr>' +
          '<w:rPr><w:color w:val="0070C0"/></w:rPr><m:t>y</m:t></m:r>',
      ),
    ).toContain('<mi mathvariant="bold" mathcolor="#0070C0">y</mi>');
  });

  test("highlights a run, spaces included", () => {
    const mathml = convert(
      '<m:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><m:t>a b</m:t></m:r>',
    );
    expect(mathml).toContain('<mi mathbackground="#FFFF00">a</mi>');
    expect(mathml).toContain(
      '<mspace width="0.2em" mathbackground="#FFFF00"/>',
    );
    expect(mathml).toContain('<mi mathbackground="#FFFF00">b</mi>');
  });

  test("a highlight draws over the run shading", () => {
    expect(
      convert(
        '<m:r><w:rPr><w:highlight w:val="cyan"/>' +
          '<w:shd w:val="clear" w:color="auto" w:fill="FFC000"/></w:rPr>' +
          "<m:t>z</m:t></m:r>",
      ),
    ).toContain('<mi mathbackground="#00FFFF">z</mi>');
  });

  test("a highlight of none leaves the shading fill", () => {
    expect(
      convert(
        '<m:r><w:rPr><w:highlight w:val="none"/>' +
          '<w:shd w:val="clear" w:color="auto" w:fill="FFC000"/></w:rPr>' +
          "<m:t>z</m:t></m:r>",
      ),
    ).toContain('<mi mathbackground="#FFC000">z</mi>');
  });

  test("solid shading shows its pattern color", () => {
    expect(
      convert(
        '<m:r><w:rPr><w:shd w:val="solid" w:color="00B050" w:fill="auto"/></w:rPr>' +
          "<m:t>z</m:t></m:r>",
      ),
    ).toContain('<mi mathbackground="#00B050">z</mi>');
  });

  test("nil, automatic and white shading paint no background", () => {
    for (const shading of [
      '<w:shd w:val="nil" w:fill="FFC000"/>',
      '<w:shd w:val="clear" w:fill="auto"/>',
      '<w:shd w:val="clear" w:fill="FFFFFF"/>',
    ]) {
      expect(
        convert(`<m:r><w:rPr>${shading}</w:rPr><m:t>z</m:t></m:r>`),
      ).toContain("<mi>z</mi>");
    }
  });
});

describe("ommlToMathml — normal-text runs", () => {
  test("a normal-text run takes its face from w:b and w:i", () => {
    const run = (props: string) =>
      convert(
        `<m:r><m:rPr><m:nor/></m:rPr><w:rPr>${props}</w:rPr><m:t>k</m:t></m:r>`,
      );
    expect(run("<w:b/>")).toContain('<mi mathvariant="bold">k</mi>');
    expect(run("<w:i/>")).toContain('<mi mathvariant="italic">k</mi>');
    expect(run("<w:b/><w:i/>")).toContain(
      '<mi mathvariant="bold-italic">k</mi>',
    );
    expect(run('<w:b w:val="0"/><w:i w:val="false"/>')).toContain(
      '<mi mathvariant="normal">k</mi>',
    );
  });

  test("w:b on a math run leaves the math style to m:sty", () => {
    expect(convert("<m:r><w:rPr><w:b/></w:rPr><m:t>k</m:t></m:r>")).toContain(
      "<mi>k</mi>",
    );
  });
});

describe("ommlToMathml — n-ary limits and control characters", () => {
  const nary = (properties: string) =>
    convert(
      `<m:nary><m:naryPr><m:chr m:val="∑"/>${properties}</m:naryPr>` +
        "<m:sub><m:r><m:t>i</m:t></m:r></m:sub>" +
        "<m:sup><m:r><m:t>n</m:t></m:r></m:sup>" +
        "<m:e><m:r><m:t>a</m:t></m:r></m:e></m:nary>",
    );

  test("a hidden lower limit leaves only the upper one", () => {
    const mathml = nary("<m:subHide/>");
    expect(mathml).toContain("<msup><mo>∑</mo><mrow><mi>n</mi></mrow></msup>");
    expect(mathml).not.toContain("<mi>i</mi>");
  });

  test("a hidden upper limit leaves only the lower one", () => {
    const mathml = nary('<m:supHide m:val="1"/><m:limLoc m:val="undOvr"/>');
    expect(mathml).toContain(
      "<munder><mo>∑</mo><mrow><mi>i</mi></mrow></munder>",
    );
    expect(mathml).not.toContain("<mi>n</mi>");
  });

  test("hiding both limits leaves the bare operator", () => {
    const mathml = nary("<m:subHide/><m:supHide/>");
    expect(mathml).toContain("<mrow><mo>∑</mo><mrow><mi>a</mi></mrow></mrow>");
  });

  test("a switched-off hide flag keeps the limit", () => {
    expect(nary('<m:subHide m:val="0"/>')).toContain("<msubsup><mo>∑</mo>");
  });

  test("the n-ary operator takes the color of its control properties", () => {
    expect(
      nary('<m:ctrlPr><w:rPr><w:color w:val="FF0000"/></w:rPr></m:ctrlPr>'),
    ).toContain('<mo mathcolor="#FF0000">∑</mo>');
  });

  test("delimiter brackets and separators take the control color", () => {
    const mathml = convert(
      '<m:d><m:dPr><m:begChr m:val="["/><m:sepChr m:val=";"/>' +
        '<m:ctrlPr><w:rPr><w:color w:val="7030A0"/></w:rPr></m:ctrlPr></m:dPr>' +
        "<m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:d>",
    );
    expect(mathml).toContain('<mo mathcolor="#7030A0">[</mo>');
    expect(mathml).toContain('<mo mathcolor="#7030A0">;</mo>');
    expect(mathml).toContain('<mo mathcolor="#7030A0">)</mo>');
    expect(mathml).toContain("<mi>a</mi>");
  });
});
