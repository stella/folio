/**
 * An explicit off is not an absent attribute.
 *
 * `ST_OnOff` has three states: absent, explicit off (`0|false|off`) and
 * explicit on (`1|true|on`). None of the attributes covered here carries an XSD
 * default, so "written with its default" is not available as an excuse: a
 * serializer that emits the attribute only when the model says `true` writes an
 * explicit off back as an absence, and the document changes.
 *
 * `parseOnOffValue` already keeps all three states, so the model does too. This
 * file is the one place that holds every emit path to that contract, so a new
 * `ST_OnOff` slot gets its three states pinned by adding a row rather than a
 * file.
 */

import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type { Document, Table } from "../types/document";
import { mergeParagraphFormatting } from "../utils/paragraphFormattingMerge";
import { parseParagraph } from "./paragraphParser";
import { parseParagraphProperties } from "./paragraphProperties";
import { parseSdtProperties } from "./sdtProperties";
import { parseSectionProperties } from "./sectionParser";
import { serializeBlockSdt } from "./serializer/blockSdtSerializer";
import { serializeBorder } from "./serializer/borderSerializer";
import { serializeParagraph } from "./serializer/paragraphSerializer";
import { serializeSectionProperties } from "./serializer/sectionPropertiesSerializer";
import {
  serializeTable,
  serializeTableCellFormatting,
  serializeTableFormatting,
  serializeTableRowFormatting,
} from "./serializer/tableSerializer";
import { parseStyles } from "./styleParser";
import {
  parseTable,
  parseTableCellProperties,
  parseTableProperties,
  parseTableRowProperties,
} from "./tableParser";
import { parseXmlDocument } from "./xmlParser";

const WORD_NAMESPACE =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

/** Every spelling `ST_OnOff` accepts, plus the absence it must stay distinct from. */
const ON_OFF_SPELLINGS = [
  undefined,
  "0",
  "false",
  "off",
  "1",
  "true",
  "on",
] as const;

type OnOffSpelling = (typeof ON_OFF_SPELLINGS)[number];

/** The state a spelling authors, written out rather than derived from the reader under test. */
const statedBy = (spelling: OnOffSpelling): boolean | undefined => {
  switch (spelling) {
    case undefined:
      return undefined;
    case "0":
    case "false":
    case "off":
      return false;
    case "1":
    case "true":
    case "on":
      return true;
    default:
      return spelling satisfies never;
  }
};

const parseOne = (xml: string) => {
  const element = parseXmlDocument(xml);
  if (!element) {
    throw new Error("fixture did not parse");
  }
  return element;
};

const attribute = (name: string, spelling: OnOffSpelling): string =>
  spelling === undefined ? "" : ` w:${name}="${spelling}"`;

/**
 * The states a `CT_OnOff` *element* has.
 *
 * An element adds one the attribute shape does not: the bare element, which is
 * an on with no `w:val` at all. `absent` is the element not being there, which
 * is what an explicit off has to stay distinct from.
 */
const ELEMENT_STATES = [
  "absent",
  "bare",
  ...ON_OFF_SPELLINGS.filter(Boolean),
] as const;

type ElementState = (typeof ELEMENT_STATES)[number];

const statedByElement = (state: ElementState): boolean | undefined => {
  if (state === "absent") {
    return undefined;
  }
  return state === "bare" ? true : statedBy(state);
};

/** The one state per value the writer produces: nothing, the bare element, `0`. */
const canonicalState = (stated: boolean | undefined): ElementState => {
  if (stated === undefined) {
    return "absent";
  }
  return stated ? "bare" : "0";
};

const onOffElement = (name: string, state: ElementState): string => {
  if (state === "absent") {
    return "";
  }
  return state === "bare" ? `<w:${name}/>` : `<w:${name} w:val="${state}"/>`;
};

/**
 * Every `CT_OnOff` element a property set the editor rebuilds carries a field
 * for, and the tier that owns its read and its write.
 *
 * `sourceXml` is dropped before the save on purpose. A property set that still
 * carries the element it was parsed from replays those bytes verbatim, which
 * would pass this property without the model being consulted at all; what is
 * under test is the rebuild, which is the path any edited row or cell takes.
 */
const ON_OFF_ELEMENT_TIERS = {
  "trPr/cantSplit": {
    element: "cantSplit",
    read: (xml: string) =>
      parseTableRowProperties(
        parseOne(`<w:trPr ${WORD_NAMESPACE}>${xml}</w:trPr>`),
      )?.cantSplit,
    save: (xml: string) =>
      serializeTableRowFormatting(
        forcedRebuild(
          parseTableRowProperties(
            parseOne(`<w:trPr ${WORD_NAMESPACE}>${xml}</w:trPr>`),
          ),
        ),
      ),
  },
  "trPr/tblHeader": {
    element: "tblHeader",
    read: (xml: string) =>
      parseTableRowProperties(
        parseOne(`<w:trPr ${WORD_NAMESPACE}>${xml}</w:trPr>`),
      )?.header,
    save: (xml: string) =>
      serializeTableRowFormatting(
        forcedRebuild(
          parseTableRowProperties(
            parseOne(`<w:trPr ${WORD_NAMESPACE}>${xml}</w:trPr>`),
          ),
        ),
      ),
  },
  "trPr/hidden": {
    element: "hidden",
    read: (xml: string) =>
      parseTableRowProperties(
        parseOne(`<w:trPr ${WORD_NAMESPACE}>${xml}</w:trPr>`),
      )?.hidden,
    save: (xml: string) =>
      serializeTableRowFormatting(
        forcedRebuild(
          parseTableRowProperties(
            parseOne(`<w:trPr ${WORD_NAMESPACE}>${xml}</w:trPr>`),
          ),
        ),
      ),
  },
  "tcPr/tcFitText": {
    element: "tcFitText",
    read: (xml: string) =>
      parseTableCellProperties(
        parseOne(`<w:tcPr ${WORD_NAMESPACE}>${xml}</w:tcPr>`),
      )?.fitText,
    save: (xml: string) =>
      serializeTableCellFormatting(
        forcedRebuild(
          parseTableCellProperties(
            parseOne(`<w:tcPr ${WORD_NAMESPACE}>${xml}</w:tcPr>`),
          ),
        ),
      ),
  },
  "tcPr/noWrap": {
    element: "noWrap",
    read: (xml: string) =>
      parseTableCellProperties(
        parseOne(`<w:tcPr ${WORD_NAMESPACE}>${xml}</w:tcPr>`),
      )?.noWrap,
    save: (xml: string) =>
      serializeTableCellFormatting(
        forcedRebuild(
          parseTableCellProperties(
            parseOne(`<w:tcPr ${WORD_NAMESPACE}>${xml}</w:tcPr>`),
          ),
        ),
      ),
  },
  "tcPr/hideMark": {
    element: "hideMark",
    read: (xml: string) =>
      parseTableCellProperties(
        parseOne(`<w:tcPr ${WORD_NAMESPACE}>${xml}</w:tcPr>`),
      )?.hideMark,
    save: (xml: string) =>
      serializeTableCellFormatting(
        forcedRebuild(
          parseTableCellProperties(
            parseOne(`<w:tcPr ${WORD_NAMESPACE}>${xml}</w:tcPr>`),
          ),
        ),
      ),
  },
  "tblPr/bidiVisual": {
    element: "bidiVisual",
    read: (xml: string) =>
      parseTableProperties(
        parseOne(`<w:tblPr ${WORD_NAMESPACE}>${xml}</w:tblPr>`),
      )?.bidi,
    save: (xml: string) =>
      serializeTableFormatting(
        forcedRebuild(
          parseTableProperties(
            parseOne(`<w:tblPr ${WORD_NAMESPACE}>${xml}</w:tblPr>`),
          ),
        ),
      ),
  },
  "sdtPr/showingPlcHdr": {
    element: "showingPlcHdr",
    read: (xml: string) =>
      parseSdtProperties(
        parseOne(`<w:sdtPr ${WORD_NAMESPACE}>${xml}</w:sdtPr>`),
      ).showingPlaceholder,
    save: (xml: string) => {
      const { rawPropertiesXml: _raw, ...props } = parseSdtProperties(
        parseOne(`<w:sdtPr ${WORD_NAMESPACE}>${xml}</w:sdtPr>`),
      );
      return serializeBlockSdt(
        { type: "blockSdt", properties: props, content: [] },
        () => "",
      );
    },
  },
  "rPr/specVanish": {
    element: "specVanish",
    read: (xml: string) =>
      parseParagraphProperties(
        parseOne(`<w:pPr ${WORD_NAMESPACE}><w:rPr>${xml}</w:rPr></w:pPr>`),
        null,
      )?.runInWithNext,
    save: (xml: string) =>
      serializeParagraph({
        type: "paragraph",
        content: [],
        formatting: parseParagraphProperties(
          parseOne(`<w:pPr ${WORD_NAMESPACE}><w:rPr>${xml}</w:rPr></w:pPr>`),
          null,
        ),
      }),
  },
} as const;

/** A property set with the element it was parsed from removed. */
const forcedRebuild = <TFormatting extends { sourceXml?: string }>(
  formatting: TFormatting | undefined,
): TFormatting | undefined => {
  if (formatting === undefined) {
    return undefined;
  }
  const { sourceXml: _captured, ...rebuilt } = formatting;
  return rebuilt as TFormatting;
};

const ON_OFF_ELEMENT_SLOTS = Object.keys(
  ON_OFF_ELEMENT_TIERS,
) as (keyof typeof ON_OFF_ELEMENT_TIERS)[];

describe("CT_OnOff elements", () => {
  test(
    "absent, on and explicit off survive a forced save, in every property set",
    async () => {
      await fc.assert(
        fc.property(
          fc.constantFrom(...ON_OFF_ELEMENT_SLOTS),
          fc.constantFrom(...ELEMENT_STATES),
          (slot, state) => {
            const tier = ON_OFF_ELEMENT_TIERS[slot];
            const xml = onOffElement(tier.element, state);
            const stated = statedByElement(state);
            expect(tier.read(xml)).toBe(stated);

            const saved = tier.save(xml);
            if (stated === undefined) {
              expect(saved).not.toContain(`<w:${tier.element}`);
              return;
            }
            expect(saved).toContain(
              stated
                ? `<w:${tier.element}/>`
                : `<w:${tier.element} w:val="0"/>`,
            );
          },
        ),
        propertyConfig({ numRuns: 300 }),
      );
    },
    propertyTestTimeout(20_000),
  );

  test(
    "a save is a fixed point: what it wrote reads back as what it wrote",
    async () => {
      await fc.assert(
        fc.property(
          fc.constantFrom(...ON_OFF_ELEMENT_SLOTS),
          fc.constantFrom(...ELEMENT_STATES),
          (slot, state) => {
            const tier = ON_OFF_ELEMENT_TIERS[slot];
            const stated = statedByElement(state);
            expect(
              tier.read(onOffElement(tier.element, canonicalState(stated))),
            ).toBe(stated);
          },
        ),
        propertyConfig({ numRuns: 300 }),
      );
    },
    propertyTestTimeout(20_000),
  );

  test("a cell's explicit off survives the editor projection", () => {
    const original: Document = {
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                {
                  cells: [
                    {
                      content: [{ type: "paragraph", content: [] }],
                      formatting: { noWrap: false, hideMark: false },
                    },
                  ],
                  formatting: { cantSplit: false, header: false },
                },
              ],
            },
          ],
        },
      },
    };
    const block = fromProseDoc(toProseDoc(original), original, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    if (block?.type !== "table") {
      throw new Error("expected a table");
    }
    const row = block.rows.at(0);
    const cell = row?.cells.at(0);
    expect(cell?.formatting?.noWrap).toBe(false);
    expect(cell?.formatting?.hideMark).toBe(false);
    expect(row?.formatting?.cantSplit).toBe(false);
    expect(
      serializeTableCellFormatting(forcedRebuild(cell?.formatting)),
    ).toContain('<w:noWrap w:val="0"/>');
  });

  test("a cell that states nothing keeps stating nothing through the editor", () => {
    const original: Document = {
      package: {
        document: {
          content: [
            {
              type: "table",
              rows: [
                { cells: [{ content: [{ type: "paragraph", content: [] }] }] },
              ],
            },
          ],
        },
      },
    };
    const block = fromProseDoc(toProseDoc(original), original, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    if (block?.type !== "table") {
      throw new Error("expected a table");
    }
    const cell = block.rows.at(0)?.cells.at(0);
    expect(cell?.formatting?.noWrap).toBeUndefined();
    expect(cell?.formatting?.hideMark).toBeUndefined();
    expect(
      serializeTableCellFormatting(forcedRebuild(cell?.formatting)),
    ).not.toContain("w:noWrap");
  });

  test("a control that states nothing keeps stating nothing through the editor", () => {
    const original: Document = {
      package: {
        document: {
          content: [
            {
              type: "blockSdt",
              properties: { sdtType: "richText" },
              content: [{ type: "paragraph", content: [] }],
            },
          ],
        },
      },
    };
    const block = fromProseDoc(toProseDoc(original), original, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    if (block?.type !== "blockSdt") {
      throw new Error("expected a block control");
    }
    // `?? false` in the projection used to make this `false`, which the writer
    // would now spell as an element the source never carried.
    expect(block.properties.showingPlaceholder).toBeUndefined();
    expect(serializeBlockSdt(block, () => "")).not.toContain("showingPlcHdr");
  });
});

describe("CT_Border @shadow and @frame", () => {
  /** The two toggles `CT_Border` carries, on every border-bearing container. */
  const BORDER_TOGGLES = ["shadow", "frame"] as const;

  /**
   * Each container's real entry point, not the shared helper: the property is
   * that every tier agrees, which only a per-tier read can show. `w:top` is the
   * side every one of them declares.
   */
  const TIERS = {
    paragraph: (border: string) =>
      parseParagraphProperties(
        parseOne(`<w:pPr ${WORD_NAMESPACE}><w:pBdr>${border}</w:pBdr></w:pPr>`),
        null,
      )?.borders?.top,
    style: (border: string) =>
      parseStyles(
        `<w:styles ${WORD_NAMESPACE}>
           <w:style w:type="paragraph" w:styleId="Bordered">
             <w:name w:val="Bordered"/>
             <w:pPr><w:pBdr>${border}</w:pBdr></w:pPr>
           </w:style>
         </w:styles>`,
        null,
      ).get("Bordered")?.pPr?.borders?.top,
    table: (border: string) =>
      parseTableProperties(
        parseOne(
          `<w:tblPr ${WORD_NAMESPACE}><w:tblBorders>${border}</w:tblBorders></w:tblPr>`,
        ),
      )?.borders?.top,
    cell: (border: string) =>
      parseTableCellProperties(
        parseOne(
          `<w:tcPr ${WORD_NAMESPACE}><w:tcBorders>${border}</w:tcBorders></w:tcPr>`,
        ),
      )?.borders?.top,
    page: (border: string) =>
      parseSectionProperties(
        parseOne(
          `<w:sectPr ${WORD_NAMESPACE}><w:pgBorders>${border}</w:pgBorders></w:sectPr>`,
        ),
      ).pageBorders?.top,
  } as const;

  const TIER_NAMES = Object.keys(TIERS) as (keyof typeof TIERS)[];

  const borderXml = (
    toggle: (typeof BORDER_TOGGLES)[number],
    spelling: OnOffSpelling,
  ): string =>
    `<w:top w:val="single" w:sz="8" w:space="0"${attribute(toggle, spelling)}/>`;

  test(
    "every spelling survives a forced save, in every container",
    async () => {
      await fc.assert(
        fc.property(
          fc.constantFrom(...TIER_NAMES),
          fc.constantFrom(...BORDER_TOGGLES),
          fc.constantFrom(...ON_OFF_SPELLINGS),
          (tier, toggle, spelling) => {
            const parsed = TIERS[tier](borderXml(toggle, spelling));
            if (!parsed) {
              throw new Error(`border did not parse on the ${tier} tier`);
            }
            expect(parsed[toggle]).toBe(statedBy(spelling));

            const reparsed = TIERS[tier](serializeBorder(parsed, "top"));
            expect(reparsed?.[toggle]).toBe(statedBy(spelling));
          },
        ),
        propertyConfig({ numRuns: 250 }),
      );
    },
    propertyTestTimeout(15_000),
  );

  /**
   * `CT_Border` attributes do not inherit one by one: a tier that states a
   * side replaces the whole side, so the effective toggle is the stating
   * tier's, and an unstated toggle on a stated side is not the style's.
   */
  const effectiveShadow = ({
    direct,
    fromStyle,
  }: {
    direct: OnOffSpelling | "no side";
    fromStyle: OnOffSpelling | "no side";
  }): boolean | undefined => {
    if (direct !== "no side") {
      return statedBy(direct);
    }
    if (fromStyle !== "no side") {
      return statedBy(fromStyle);
    }
    return undefined;
  };

  const SIDE_STATES = ["no side", ...ON_OFF_SPELLINGS] as const;

  test(
    "the effective shadow under an inheriting style survives a forced save",
    async () => {
      await fc.assert(
        fc.property(
          fc.constantFrom(...SIDE_STATES),
          fc.constantFrom(...SIDE_STATES),
          (direct, fromStyle) => {
            const sideOf = (state: (typeof SIDE_STATES)[number]) =>
              state === "no side" ? "" : borderXml("shadow", state);

            const saveBorders = (borders: { top?: unknown } | undefined) => {
              const top = (
                borders as
                  { top?: Parameters<typeof serializeBorder>[0] } | undefined
              )?.top;
              return top === undefined
                ? undefined
                : TIERS.paragraph(serializeBorder(top, "top"));
            };

            const styleFormatting = parseStyles(
              `<w:styles ${WORD_NAMESPACE}>
                 <w:style w:type="paragraph" w:styleId="Bordered">
                   <w:name w:val="Bordered"/>
                   <w:pPr><w:pBdr>${sideOf(fromStyle)}</w:pBdr></w:pPr>
                 </w:style>
               </w:styles>`,
              null,
            ).get("Bordered")?.pPr;
            const directFormatting = parseParagraphProperties(
              parseOne(
                `<w:pPr ${WORD_NAMESPACE}><w:pBdr>${sideOf(direct)}</w:pBdr></w:pPr>`,
              ),
              null,
            );

            const saved = {
              ...directFormatting,
              borders:
                saveBorders(directFormatting?.borders) === undefined
                  ? undefined
                  : { top: saveBorders(directFormatting?.borders) },
            };
            const resolved = mergeParagraphFormatting(styleFormatting, saved);

            expect(resolved?.borders?.top?.shadow).toBe(
              effectiveShadow({ direct, fromStyle }),
            );
          },
        ),
        propertyConfig({ numRuns: 250 }),
      );
    },
    propertyTestTimeout(15_000),
  );
});

describe("CT_Columns @sep", () => {
  const sectionOf = (cols: string) =>
    parseSectionProperties(
      parseOne(`<w:sectPr ${WORD_NAMESPACE}>${cols}</w:sectPr>`),
    );

  /** `serializeSectionProperties` emits the whole `w:sectPr`, so the namespace goes on it. */
  const reparse = (cols: string) => {
    const saved = serializeSectionProperties(sectionOf(cols));
    return parseSectionProperties(
      parseOne(saved.replace("<w:sectPr", `<w:sectPr ${WORD_NAMESPACE}`)),
    );
  };

  test(
    "every spelling survives a forced save, alone and beside another column setting",
    async () => {
      await fc.assert(
        fc.property(
          fc.constantFrom(...ON_OFF_SPELLINGS),
          fc.boolean(),
          (spelling, withNeighbour) => {
            const neighbour = withNeighbour ? ' w:num="2" w:space="708"' : "";
            const cols = `<w:cols${neighbour}${attribute("sep", spelling)}/>`;
            expect(sectionOf(cols).separator).toBe(statedBy(spelling));
            expect(reparse(cols).separator).toBe(statedBy(spelling));
          },
        ),
        propertyConfig({ numRuns: 100 }),
      );
    },
    propertyTestTimeout(15_000),
  );

  /**
   * `serializeColumns` bails out when every column setting is absent. An
   * explicit `w:sep` is a column setting, so leaving it out of that condition
   * dropped the whole element, not only the attribute.
   */
  test("a w:cols that states only w:sep keeps its element", () => {
    expect(
      serializeSectionProperties(sectionOf('<w:cols w:sep="0"/>')),
    ).toContain('w:sep="0"');
    expect(
      serializeSectionProperties(sectionOf('<w:cols w:sep="1"/>')),
    ).toContain('w:sep="1"');
  });

  test("w:col children keep their @w and @space across the save", () => {
    const reparsed = reparse(
      '<w:cols w:num="2" w:equalWidth="0" w:sep="off"><w:col w:w="4000" w:space="360"/><w:col w:w="5000"/></w:cols>',
    );
    expect(reparsed.columns).toEqual([
      { width: 4000, space: 360 },
      { width: 5000 },
    ]);
    expect(reparsed.equalWidth).toBe(false);
    expect(reparsed.separator).toBe(false);
  });

  test("an explicit off survives the editor projection", () => {
    const original: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              sectionProperties: { columnCount: 2, separator: false },
              content: [
                { type: "run", content: [{ type: "text", text: "Body" }] },
              ],
            },
          ],
        },
      },
    };
    const block = fromProseDoc(toProseDoc(original), original, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    if (block?.type !== "paragraph") {
      throw new Error("expected a paragraph");
    }
    expect(block.sectionProperties?.separator).toBe(false);
    expect(serializeSectionProperties(block.sectionProperties)).toContain(
      'w:sep="0"',
    );
  });
});

describe("field @fldLock and @dirty", () => {
  const FIELD_TOGGLES = ["fldLock", "dirty"] as const;

  const parseFirstField = (paragraph: string) => {
    const element = parseOne(`<w:p ${WORD_NAMESPACE}>${paragraph}</w:p>`);
    const content = parseParagraph(element, null, null, null).content.at(0);
    if (content?.type !== "simpleField" && content?.type !== "complexField") {
      throw new Error(`expected a field, got ${content?.type ?? "nothing"}`);
    }
    return content;
  };

  /** A field states its flags on `w:fldSimple`, or on the `begin` `w:fldChar`. */
  const FORMS = {
    simple: (attrs: string) =>
      `<w:fldSimple w:instr=" PAGE "${attrs}><w:r><w:t>1</w:t></w:r></w:fldSimple>`,
    complex: (attrs: string) =>
      `<w:r><w:fldChar w:fldCharType="begin"${attrs}/></w:r>` +
      '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      "<w:r><w:t>1</w:t></w:r>" +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
  } as const;

  const FORM_NAMES = Object.keys(FORMS) as (keyof typeof FORMS)[];

  /** Parse, run the real paragraph serializer, parse the paragraph back. */
  const reparse = (form: keyof typeof FORMS, attrs: string) => {
    const source = parseOne(
      `<w:p ${WORD_NAMESPACE}>${FORMS[form](attrs)}</w:p>`,
    );
    const saved = serializeParagraph(parseParagraph(source, null, null, null));
    return parseFirstField(saved.slice("<w:p>".length, -"</w:p>".length));
  };

  test(
    "every spelling survives a forced save, in both field forms",
    async () => {
      await fc.assert(
        fc.property(
          fc.constantFrom(...FORM_NAMES),
          fc.constantFrom(...FIELD_TOGGLES),
          fc.constantFrom(...ON_OFF_SPELLINGS),
          (form, toggle, spelling) => {
            const attrs = attribute(toggle, spelling);
            expect(parseFirstField(FORMS[form](attrs))[toggle]).toBe(
              statedBy(spelling),
            );
            expect(reparse(form, attrs)[toggle]).toBe(statedBy(spelling));
          },
        ),
        propertyConfig({ numRuns: 200 }),
      );
    },
    propertyTestTimeout(15_000),
  );

  test("the instruction and the field result survive beside an explicit off", () => {
    const complex = reparse("complex", ' w:dirty="0" w:fldLock="off"');
    if (complex.type !== "complexField") {
      throw new Error("expected a complex field");
    }
    expect(complex.instruction).toBe(" PAGE ");
    expect(complex.fieldResult.map((run) => run.content)).toEqual([
      [{ type: "text", text: "1" }],
    ]);
  });

  test("an explicit off survives the editor projection", () => {
    const original: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "simpleField",
                  instruction: " PAGE ",
                  fieldType: "PAGE",
                  dirty: false,
                  content: [
                    { type: "run", content: [{ type: "text", text: "1" }] },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const block = fromProseDoc(toProseDoc(original), undefined, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    if (block?.type !== "paragraph") {
      throw new Error("expected a paragraph");
    }
    const field = block.content.at(0);
    if (field?.type !== "simpleField") {
      throw new Error("expected a simple field");
    }
    expect(field.dirty).toBe(false);
    expect(field.fldLock).toBeUndefined();
    expect(serializeParagraph(block)).toContain('w:dirty="0"');
  });

  test("a field that states nothing keeps stating nothing through the editor", () => {
    const original: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "simpleField",
                  instruction: " PAGE ",
                  fieldType: "PAGE",
                  content: [
                    { type: "run", content: [{ type: "text", text: "1" }] },
                  ],
                },
              ],
            },
          ],
        },
      },
    };
    const block = fromProseDoc(toProseDoc(original), undefined, {
      stylesheetSource: { type: "package" },
    }).package.document.content.at(0);
    if (block?.type !== "paragraph") {
      throw new Error("expected a paragraph");
    }
    const field = block.content.at(0);
    if (field?.type !== "simpleField") {
      throw new Error("expected a simple field");
    }
    expect(field.dirty).toBeUndefined();
    expect(field.fldLock).toBeUndefined();
    expect(serializeParagraph(block)).not.toContain("w:dirty");
  });
});

/**
 * `w:hidden` is an element rather than an attribute, so absence is the element
 * missing and an explicit off is `<w:hidden w:val="0"/>`. It was the last
 * `CT_OnOff` child of `w:trPr` whose off travelled as captured bytes, because
 * `tableRow`'s `hidden` attr defaulted to `false` and the editor could not tell
 * an explicit off from a row that stated nothing.
 */
describe("w:trPr/w:hidden", () => {
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

  const element = (spelling: OnOffSpelling): string =>
    spelling === undefined ? "" : `<w:hidden${attribute("val", spelling)}/>`;

  const tableXml = (spelling: OnOffSpelling): string =>
    `<w:tbl xmlns:w="${W}"><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>` +
    `<w:tr><w:trPr>${element(spelling)}</w:trPr><w:tc><w:p/></w:tc></w:tr></w:tbl>`;

  const parsedTable = (spelling: OnOffSpelling): Table => {
    const table = parseTable(
      parseOne(tableXml(spelling)),
      null,
      null,
      null,
      null,
      null,
    );
    if (!table) {
      throw new Error("the table fixture parsed to nothing");
    }
    return table;
  };

  /** The row's capture cleared, so the serializer runs rather than replaying. */
  const rebuilt = (table: Table): Table => ({
    ...table,
    rows: table.rows.map((row) => {
      if (!row.formatting) {
        return row;
      }
      const { sourceXml: _source, ...formatting } = row.formatting;
      return { ...row, formatting };
    }),
  });

  const throughEditor = (spelling: OnOffSpelling): Table => {
    const original = {
      package: {
        document: {
          content: [parsedTable(spelling)],
          finalSectionProperties: {},
        },
      },
    } as never;
    return fromProseDoc(toProseDoc(original), original, {
      stylesheetSource: { type: "package" },
    }).package.document.content[0] as Table;
  };

  test(
    "every spelling survives the editor and a forced save",
    async () => {
      await fc.assert(
        fc.property(fc.constantFrom(...ON_OFF_SPELLINGS), (spelling) => {
          const stated = statedBy(spelling);
          expect(parsedTable(spelling).rows[0]?.formatting?.hidden).toBe(
            stated,
          );

          const projected = throughEditor(spelling);
          expect(projected.rows[0]?.formatting?.hidden).toBe(stated);

          const saved = serializeTable(rebuilt(projected), serializeParagraph);
          switch (stated) {
            case undefined:
              expect(saved).not.toContain("<w:hidden");
              break;
            case true:
              expect(saved).toContain("<w:hidden/>");
              break;
            case false:
              expect(saved).toContain('<w:hidden w:val="0"/>');
              break;
            default:
              stated satisfies never;
          }
        }),
        propertyConfig({ numRuns: 100 }),
      );
    },
    propertyTestTimeout(15_000),
  );

  test("an explicit off is the model's, not the row's captured bytes", () => {
    // The row states nothing else, so a `false` that reached the serializer
    // through `TableRowFormatting.preserved` would come back in the spelling
    // the source used rather than the canonical one.
    const saved = serializeTable(
      rebuilt(throughEditor("off")),
      serializeParagraph,
    );

    expect(saved).toContain('<w:hidden w:val="0"/>');
    expect(saved).not.toContain('w:val="off"');
  });
});
