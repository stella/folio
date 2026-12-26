import { describe, expect, spyOn, test } from "bun:test";
import * as fc from "fast-check";

import { DRAWING_RAW_XML_MODES } from "@stll/docx-core/model";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import { fixtureRelationshipId } from "../../../../../test/relationshipId";
import type { Paragraph, Run } from "../../types/document";
import { EMPHASIS_MARK_VALUES } from "../../types/documentEnumValues";
import { captureDocumentSourceBaseline } from "../headerFooterVerbatim";
import { refingerprintShapeAlternateContent } from "../shapeAlternateContent";
import { createSimpleDocument, serializeDocument } from "./documentSerializer";
import {
  allocatesDrawingId,
  resetAutoIdCounter,
  serializeRun,
} from "./runSerializer";
import * as fields from "./trackedSimpleField";

// Issue #417 (eigenpal): image and shape dimension/offset attributes leaked
// floating-point IEEE-754 drift (e.g. cy="495299.99999999994") which Word
// rejects as a corrupt document. The model layer rounds via pixelsToEmu, but
// the serializer must also coerce so a caller that hands us a float can never
// produce an unopenable file.

const FLOAT_INLINE_IMAGE: Run = {
  type: "run",
  content: [
    {
      type: "drawing",
      image: {
        type: "image",
        rId: fixtureRelationshipId("rId7"),
        size: { width: 5_610_225, height: 495_299.99999999994 },
        wrap: { type: "inline" },
        padding: { top: 0.4, bottom: 0.6, left: 0, right: 0 },
      },
    },
  ],
};

const FLOAT_FLOATING_IMAGE: Run = {
  type: "run",
  content: [
    {
      type: "drawing",
      image: {
        type: "image",
        rId: fixtureRelationshipId("rId8"),
        size: { width: 1_905_000.0000000002, height: 933_449.9999999999 },
        wrap: {
          type: "square",
          distT: 114_299.99999999,
          distB: 0,
          distL: 0,
          distR: 0,
        },
        position: {
          horizontal: {
            relativeTo: "column",
            posOffset: 238_125.00000000003,
          },
          vertical: {
            relativeTo: "paragraph",
            posOffset: 962_024.9999999999,
          },
        },
      },
    },
  ],
};

const FLOAT_BEHIND_IMAGE: Run = {
  type: "run",
  content: [
    {
      type: "drawing",
      image: {
        type: "image",
        rId: fixtureRelationshipId("rId9"),
        size: { width: 495_299.99999999994, height: 495_299.99999999994 },
        wrap: { type: "behind" },
        position: {
          horizontal: { relativeTo: "page", posOffset: -50.7 },
          vertical: { relativeTo: "page", posOffset: 0 },
        },
      },
    },
  ],
};

const FLOAT_INLINE_SHAPE: Run = {
  type: "run",
  content: [
    {
      type: "shape",
      shape: {
        type: "shape",
        shapeType: "rect",
        size: { width: 1_234_567.89, height: 987_654.321 },
      },
    },
  ],
};

const FLOAT_FLOATING_TEXTBOX: Run = {
  type: "run",
  content: [
    {
      type: "shape",
      shape: {
        type: "shape",
        shapeType: "textBox",
        size: { width: 2_540_000.0000001, height: 1_270_000.5 },
        wrap: {
          type: "square",
          distT: 91_440.7,
          distB: 91_440.3,
          distL: 0,
          distR: 0,
        },
        position: {
          horizontal: { relativeTo: "margin", posOffset: 100_000.5 },
          vertical: { relativeTo: "paragraph", posOffset: 200_000.5 },
        },
        textBody: {
          content: [{ type: "paragraph", content: [] }],
          margins: {
            left: 91_440.5,
            top: 45_720.3,
            right: 91_440.5,
            bottom: 45_720.3,
          },
        },
      },
    },
  ],
};

const ANY_DECIMAL_IN_EMU_ATTR =
  /(?:cx|cy|distT|distB|distL|distR|lIns|tIns|rIns|bIns)="-?\d+\.\d+"/u;
const POSOFFSET_DECIMAL = /<wp:posOffset>-?\d+\.\d+<\/wp:posOffset>/u;

describe("runSerializer vertical alignment", () => {
  test("serializes explicit baseline vertical alignment", () => {
    const xml = serializeRun({
      type: "run",
      formatting: { vertAlign: "baseline" },
      content: [{ type: "footnoteRef", id: 1 }],
    });

    expect(xml).toContain('<w:vertAlign w:val="baseline"/>');
    expect(xml).toContain('<w:footnoteReference w:id="1"/>');
  });
});

describe("runSerializer relationship ids", () => {
  test("escapes image relationship ids", () => {
    const xml = serializeRun({
      type: "run",
      content: [
        {
          type: "drawing",
          image: {
            type: "image",
            rId: fixtureRelationshipId(
              'rId1"/><w:t>injected</w:t><a:blip r:embed="rId2',
            ),
            size: { width: 1, height: 1 },
            wrap: { type: "inline" },
          },
        },
      ],
    });

    expect(xml).not.toContain("<w:t>injected</w:t>");
    expect(xml).toContain('r:embed="rId1&quot;/&gt;&lt;w:t&gt;injected');
  });
});

describe("runSerializer emphasis marks", () => {
  test.each(EMPHASIS_MARK_VALUES)(
    "serializes the explicit %s value",
    (emphasisMark) => {
      const xml = serializeRun({
        type: "run",
        formatting: { emphasisMark },
        content: [{ type: "text", text: "Text" }],
      });

      expect(xml).toContain(`<w:em w:val="${emphasisMark}"/>`);
    },
  );
});

describe("runSerializer property order", () => {
  test("emits language after the formatting properties that precede it in CT_RPr", () => {
    const xml = serializeRun({
      type: "run",
      formatting: {
        fontFamily: { ascii: "Aptos" },
        bold: true,
        italic: true,
        color: { rgb: "112233" },
        fontSize: 22,
        emphasisMark: "dot",
        language: { val: "en-US" },
      },
      content: [{ type: "text", text: "Text" }],
    });

    expect(xml).toMatch(
      /<w:rPr><w:rFonts [^>]+\/><w:b\/><w:i\/><w:color [^>]+\/><w:sz [^>]+\/><w:em [^>]+\/><w:lang [^>]+\/><\/w:rPr>/u,
    );
  });

  test("emits every supported run property in CT_RPr order", () => {
    const xml = serializeRun({
      type: "run",
      formatting: {
        styleId: "Emphasis",
        fontFamily: { ascii: "Aptos" },
        bold: true,
        boldCs: true,
        italic: true,
        italicCs: true,
        allCaps: true,
        smallCaps: true,
        strike: true,
        doubleStrike: true,
        outline: true,
        shadow: true,
        emboss: true,
        imprint: true,
        hidden: true,
        color: { rgb: "112233" },
        spacing: 1,
        scale: 100,
        kerning: 2,
        position: 1,
        fontSize: 22,
        fontSizeCs: 22,
        highlight: "yellow",
        underline: { style: "single" },
        effect: "blinkBackground",
        shading: { fill: { rgb: "445566" } },
        vertAlign: "superscript",
        rtl: true,
        cs: true,
        emphasisMark: "dot",
        language: { val: "en-US" },
      },
      content: [{ type: "text", text: "Text" }],
    });
    const propertyNames = [
      ...xml.matchAll(/<w:([A-Za-z]+)(?:\s[^>]*)?\/>/gu),
    ].map(([, name]) => name);

    expect(propertyNames).toEqual([
      "rStyle",
      "rFonts",
      "b",
      "bCs",
      "i",
      "iCs",
      "caps",
      "smallCaps",
      "strike",
      "dstrike",
      "outline",
      "shadow",
      "emboss",
      "imprint",
      "vanish",
      "color",
      "spacing",
      "w",
      "kern",
      "position",
      "sz",
      "szCs",
      "highlight",
      "u",
      "effect",
      "shd",
      "vertAlign",
      "rtl",
      "cs",
      "em",
      "lang",
    ]);
  });

  test("emits a custom highlight fallback at the shading position", () => {
    const xml = serializeRun({
      type: "run",
      formatting: {
        highlight: "#445566",
        underline: { style: "single" },
        vertAlign: "superscript",
      },
      content: [{ type: "text", text: "Text" }],
    });

    expect(xml).toMatch(/<w:u [^>]+\/><w:shd [^>]+\/><w:vertAlign [^>]+\/>/u);
  });
});

describe("image EMU attributes are integer-only (issue #417)", () => {
  test("inline image with float dimensions serializes integer cx/cy/effectExtent", () => {
    const xml = serializeRun(FLOAT_INLINE_IMAGE);

    expect(xml).not.toMatch(ANY_DECIMAL_IN_EMU_ATTR);
    expect(xml).toContain('<wp:extent cx="5610225" cy="495300"/>');
    expect(xml).toContain('<a:ext cx="5610225" cy="495300"/>');
    // Per ECMA-376 §20.4.2.5 / §20.4.2.8, image.padding (shadow/glow
    // reservation) belongs in <wp:effectExtent>; it no longer leaks into
    // wp:inline distT/B/L/R. With padding {top: 0.4, bottom: 0.6},
    // intAttr rounds → t="0" b="1" on the effectExtent element.
    expect(xml).toContain('<wp:effectExtent l="0" t="0" r="0" b="1"/>');
    expect(xml).not.toMatch(/\bdist[TLBR]=/u);
  });

  test("floating image with float position/extent serializes integer attrs", () => {
    const xml = serializeRun(FLOAT_FLOATING_IMAGE);

    expect(xml).not.toMatch(ANY_DECIMAL_IN_EMU_ATTR);
    expect(xml).not.toMatch(POSOFFSET_DECIMAL);
    expect(xml).toContain('<wp:extent cx="1905000" cy="933450"/>');
    expect(xml).toContain("<wp:posOffset>238125</wp:posOffset>");
    expect(xml).toContain("<wp:posOffset>962025</wp:posOffset>");
    expect(xml).toContain('distT="114300"');
  });

  test("behind-wrapped image with negative offset rounds correctly", () => {
    const xml = serializeRun(FLOAT_BEHIND_IMAGE);

    expect(xml).not.toMatch(ANY_DECIMAL_IN_EMU_ATTR);
    expect(xml).not.toMatch(POSOFFSET_DECIMAL);
    expect(xml).toContain('behindDoc="1"');
    expect(xml).toContain('<wp:extent cx="495300" cy="495300"/>');
    expect(xml).toContain("<wp:posOffset>-51</wp:posOffset>");
  });
});

describe("shape EMU attributes are integer-only (issue #417)", () => {
  test("inline shape with float size serializes integer cx/cy", () => {
    const xml = serializeRun(FLOAT_INLINE_SHAPE);

    expect(xml).not.toMatch(ANY_DECIMAL_IN_EMU_ATTR);
    expect(xml).toContain('<a:ext cx="1234568" cy="987654"/>');
    expect(xml).toContain('<wp:extent cx="1234568" cy="987654"/>');
  });

  test("floating textbox with float dimensions/position/margins is fully integer", () => {
    const xml = serializeRun(FLOAT_FLOATING_TEXTBOX);

    expect(xml).not.toMatch(ANY_DECIMAL_IN_EMU_ATTR);
    expect(xml).not.toMatch(POSOFFSET_DECIMAL);
    expect(xml).toContain('<wp:extent cx="2540000" cy="1270001"/>');
    expect(xml).toContain('<a:ext cx="2540000" cy="1270001"/>');
    expect(xml).toContain('distT="91441" distB="91440"');
    expect(xml).toContain("<wp:posOffset>100001</wp:posOffset>");
    expect(xml).toContain("<wp:posOffset>200001</wp:posOffset>");
    expect(xml).toContain('lIns="91441"');
    expect(xml).toContain('tIns="45720"');
    expect(xml).toContain('rIns="91441"');
    expect(xml).toContain('bIns="45720"');
    expect(xml.match(/<wps:wsp>/gu)).toHaveLength(1);
    expect(xml).toContain('<wps:cNvSpPr txBox="1"/>');
    expect(xml).toContain("<wps:txbx><w:txbxContent>");
  });
});

describe("text box fitting serialization", () => {
  test("serializes authored WordArt body properties", () => {
    const run: Run = {
      type: "run",
      content: [
        {
          type: "shape",
          shape: {
            type: "shape",
            shapeType: "textBox",
            size: { width: 914_400, height: 457_200 },
            textBody: {
              content: [{ type: "paragraph", content: [] }],
              wordArt: {
                fromWordArt: true,
                preset: "textWave1",
                adjustments: [{ name: "adj1", formula: "val 123" }],
              },
            },
          },
        },
      ],
    };

    const xml = serializeRun(run);
    expect(xml).toContain('fromWordArt="1"');
    expect(xml).toContain(
      '<a:prstTxWarp prst="textWave1"><a:avLst><a:gd name="adj1" fmla="val 123"/>',
    );
  });

  test("keeps nested tables in source order", () => {
    const run: Run = {
      type: "run",
      content: [
        {
          type: "shape",
          shape: {
            type: "shape",
            shapeType: "textBox",
            size: { width: 914_400, height: 457_200 },
            textBody: {
              content: [
                {
                  type: "paragraph",
                  content: [
                    {
                      type: "run",
                      content: [{ type: "text", text: "Before" }],
                    },
                  ],
                },
                {
                  type: "table",
                  rows: [
                    {
                      type: "tableRow",
                      cells: [
                        {
                          type: "tableCell",
                          content: [
                            {
                              type: "paragraph",
                              content: [
                                {
                                  type: "run",
                                  content: [
                                    { type: "text", text: "Cell value" },
                                  ],
                                },
                              ],
                            },
                          ],
                        },
                      ],
                    },
                  ],
                },
                {
                  type: "paragraph",
                  content: [
                    { type: "run", content: [{ type: "text", text: "After" }] },
                  ],
                },
              ],
            },
          },
        },
      ],
    };

    const xml = serializeRun(run);
    const before = xml.indexOf("Before");
    const table = xml.indexOf("<w:tbl>");
    const cell = xml.indexOf("Cell value");
    const after = xml.indexOf("After");

    expect(xml).toContain("<wps:txbx><w:txbxContent>");
    expect(before).toBeGreaterThan(-1);
    expect(table).toBeGreaterThan(before);
    expect(cell).toBeGreaterThan(table);
    expect(after).toBeGreaterThan(cell);
  });

  test.each([
    ["shape", "<a:spAutoFit/>", "<a:normAutofit/>", "<a:noAutofit/>"],
    ["normal", "<a:normAutofit/>", "<a:spAutoFit/>", "<a:noAutofit/>"],
    ["none", "<a:noAutofit/>", "<a:spAutoFit/>", "<a:normAutofit/>"],
  ] as const)(
    "writes only the %s fitting element",
    (autoFit, expected, absentA, absentB) => {
      const run: Run = {
        type: "run",
        content: [
          {
            type: "shape",
            shape: {
              type: "shape",
              shapeType: "textBox",
              size: { width: 914_400, height: 457_200 },
              textBody: {
                autoFit,
                textWrap: "none",
                content: [{ type: "paragraph", content: [] }],
              },
            },
          },
        ],
      };

      const xml = serializeRun(run);
      expect(xml).toContain(expected);
      expect(xml).toContain('wrap="none"');
      expect(xml).not.toContain(absentA);
      expect(xml).not.toContain(absentB);
    },
  );
});

describe("text box vertical alignment serialization", () => {
  test.each([
    ["top", "t"],
    ["middle", "ctr"],
    ["bottom", "b"],
    ["distributed", "dist"],
    ["justified", "just"],
  ] as const)("serializes %s as the %s anchor token", (anchor, token) => {
    const run: Run = {
      type: "run",
      content: [
        {
          type: "shape",
          shape: {
            type: "shape",
            shapeType: "textBox",
            size: { width: 914_400, height: 457_200 },
            textBody: {
              anchor,
              content: [{ type: "paragraph", content: [] }],
            },
          },
        },
      ],
    };

    expect(serializeRun(run)).toContain(`anchor="${token}"`);
  });
});

describe("run formatting integer attributes (issue #417)", () => {
  test("font size, character spacing, scale, kern, position render as integers", () => {
    const run: Run = {
      type: "run",
      content: [{ type: "text", text: "x" }],
      formatting: {
        fontSize: 22.0000001,
        fontSizeCs: 21.999999,
        spacing: 19.999999998,
        scale: 99.99999,
        kerning: 18.0000003,
        position: -6.0000001,
      },
    };

    const xml = serializeRun(run);

    expect(xml).not.toMatch(/w:val="-?\d+\.\d+"/u);
    expect(xml).toContain('<w:sz w:val="22"/>');
    expect(xml).toContain('<w:szCs w:val="22"/>');
    expect(xml).toContain('<w:spacing w:val="20"/>');
    expect(xml).toContain('<w:w w:val="100"/>');
    expect(xml).toContain('<w:kern w:val="18"/>');
    expect(xml).toContain('<w:position w:val="-6"/>');
  });

  test.each([
    -50,
    601,
    Number.NaN,
    Number.POSITIVE_INFINITY,
    Number.NEGATIVE_INFINITY,
  ])("omits malformed horizontal scale %p", (scale) => {
    const xml = serializeRun({
      type: "run",
      content: [{ type: "text", text: "x" }],
      formatting: { scale },
    });

    expect(xml).not.toContain("<w:w ");
  });

  test.each([0, 600])("preserves boundary horizontal scale %p", (scale) => {
    const xml = serializeRun({
      type: "run",
      content: [{ type: "text", text: "x" }],
      formatting: { scale },
    });

    expect(xml).toContain(`<w:w w:val="${scale}"/>`);
  });
});

describe("run property-change serialization", () => {
  test("refuses more than one property revision on a run", () => {
    const run: Run = {
      type: "run",
      propertyChanges: [
        {
          type: "runPropertyChange",
          info: { id: 1, author: "Reviewer" },
          previousFormatting: { bold: true },
        },
        {
          type: "runPropertyChange",
          info: { id: 2, author: "Reviewer" },
          previousFormatting: { italic: true },
        },
      ],
      content: [{ type: "text", text: "target" }],
    };

    expect(() => serializeRun(run)).toThrow(
      "A run-property container cannot serialize more than one w:rPrChange",
    );
  });
});

describe("break clear serialization", () => {
  test.each(["none", "left", "right", "all"] as const)(
    "preserves %s clear behavior independently of the break type",
    (clear) => {
      const xml = serializeRun({
        type: "run",
        content: [{ type: "break", breakType: "page", clear }],
      });

      expect(xml).toContain(`<w:br w:type="page" w:clear="${clear}"/>`);
    },
  );
});

test(
  "the block predicate predicts actual drawing id allocation including raw replay",
  async () => {
    await fc.assert(
      fc.property(
        fc.array(
          fc.record({
            id: fc.option(
              fc.constantFrom("1", "4294967295", "4294967296", "shape_1"),
              { nil: undefined },
            ),
            image: fc.boolean(),
            raw: fc.boolean(),
            nested: fc.boolean(),
          }),
          { minLength: 1, maxLength: 6 },
        ),
        (items) => {
          const run: Run = { type: "run", content: [] };
          for (const { id, image, raw, nested } of items) {
            const size = { width: 100, height: 100 };
            const identity = id === undefined ? {} : { id };
            if (image) {
              const picture = {
                type: "image",
                size,
                wrap: { type: "inline" },
                ...identity,
              } as const;
              run.content.push(
                raw
                  ? {
                      type: "drawing",
                      image: picture,
                      rawXml: "<w:drawing/>",
                      rawXmlMode: DRAWING_RAW_XML_MODES.PRESERVE_ONLY,
                    }
                  : { type: "drawing", image: picture },
              );
            } else {
              const shape = {
                type: "shape",
                shapeType: "textBox",
                size,
                ...identity,
              } as const;
              const drawing = nested
                ? {
                    ...shape,
                    textBody: {
                      content: [
                        {
                          type: "paragraph" as const,
                          content: [FLOAT_INLINE_IMAGE],
                        },
                      ],
                    },
                  }
                : shape;
              run.content.push({
                type: "shape",
                shape: drawing,
                ...(raw
                  ? {
                      alternateContent: refingerprintShapeAlternateContent(
                        drawing,
                        "<mc:AlternateContent/>",
                      ),
                    }
                  : {}),
              });
            }
          }
          resetAutoIdCounter();
          const predicted = allocatesDrawingId({
            type: "paragraph",
            content: [run],
          });
          serializeRun(run);
          const probe = serializeRun(FLOAT_INLINE_IMAGE);
          expect(predicted).toBe(!probe.includes('<wp:docPr id="100000"'));
          resetAutoIdCounter();
        },
      ),
      propertyConfig({ numRuns: 100 }),
    );
  },
  propertyTestTimeout(5000),
);

const trackedFieldDrawing = (extra = "") => {
  const document = createSimpleDocument([
    { text: "before" },
    { text: "between" },
    { text: "last" },
  ]);
  const drawing =
    '<w:r><w:drawing><wp:inline><wp:extent cx="100" cy="100"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  const field = `<w:fldSimple w:instr="PAGE">${drawing}${extra}</w:fldSimple>`;
  const xml = serializeDocument(document).replace(
    /<w:p>.*?<\/w:p>/u,
    `<w:p><w:ins w:id="1" w:author="A">${field}</w:ins></w:p>`,
  );
  const first: Paragraph = {
    type: "paragraph",
    content: [
      {
        type: "insertion",
        info: { id: 1, author: "A" },
        content: [{ type: "preservedInline", xml: field, text: "" }],
      },
    ],
  };
  const blocks = document.package.document.content;
  blocks[0] = first;
  captureDocumentSourceBaseline(document, { xml, stylesXml: undefined });
  blocks[2] = { type: "paragraph", content: [FLOAT_INLINE_IMAGE] };
  return { document, first, field };
};

test("a lowered tracked field reserves an id before a later edited drawing", () => {
  const { document, field } = trackedFieldDrawing();
  expect(serializeDocument(document)).toContain('<wp:docPr id="100001"');
  const saved = serializeDocument(document, undefined, {
    bodyAuthority: "canonical",
  });
  expect(saved).toContain(field);
  expect(saved).toContain('<wp:docPr id="100001"');
});

test("a tracked field that cannot lower stays verbatim without reserving an id", () => {
  const { document, first, field } = trackedFieldDrawing("<w:hyperlink/>");
  expect(() => serializeDocument(document)).toThrow(
    "A captured tracked field cannot lower hyperlink",
  );
  expect(allocatesDrawingId(first)).toBe(false);
  const saved = serializeDocument(document, undefined, {
    bodyAuthority: "canonical",
  });
  expect(saved).toContain(field);
  expect(saved).toContain('<wp:docPr id="100000"');
});

test("the allocation check propagates unexpected field errors", () => {
  const { first } = trackedFieldDrawing();
  const failure = new Error("Unexpected lowering failure");
  const lower = spyOn(
    fields,
    "trackedCapturedSimpleField",
  ).mockImplementationOnce(() => {
    throw failure;
  });
  try {
    expect(() => allocatesDrawingId(first)).toThrow(failure);
  } finally {
    lower.mockRestore();
  }
});
