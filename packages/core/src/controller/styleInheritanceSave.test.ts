import { panic } from "better-result";
import { expect, test } from "bun:test";
import fc from "fast-check";

import { paragraphNumberingReference } from "@stll/docx-core/model";
import {
  getXmlSourceRange,
  parseStreamingXmlWithSourceRanges,
} from "@stll/docx-core/xml";
import { ZipArchive } from "@stll/docx-core/zip";

import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { stylePropertySamples } from "../__tests__/stylePropertySamples";
import { createCanonicalSession } from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { parseDocx } from "../docx/parser";
import { createDocx, planStyles, repackDocx } from "../docx/rezip";
import {
  serializeStyle,
  serializeStylesXml,
} from "../docx/serializer/stylesSerializer";
import { parseStyles } from "../docx/styleParser";
import {
  getAttribute,
  getChildElements,
  getLocalName,
  getNamespaceUri,
  type XmlElement,
} from "../docx/xmlParser";
import type { Document, Style } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";

const mainUri = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const path = "word/styles.xml";
const xmlOf = async (bytes: ArrayBuffer) =>
  (await (await ZipArchive.read(bytes)).entry(path)?.text()) ??
  panic("Missing styles");
const fixture = async (styles: string, setup?: (zip: ZipArchive) => void) => {
  const bytes = await createDocx(createEmptyDocument());
  const zip = await ZipArchive.read(bytes);
  zip.set(
    path,
    (await xmlOf(bytes)).replace("</w:styles>", styles + "</w:styles>"),
  );
  setup?.(zip);
  return parseDocx((await zip.generate({ compression: "store" })).buffer, {
    preloadFonts: false,
  });
};
const styleOf = (doc: Document, id: string) =>
  doc.package.styles?.styles.find(({ styleId }) => styleId === id) ??
  panic("Missing style", { id });
const save = async (
  doc: Document,
  mode: "repack" | "full" | "prefer-selective",
) => {
  if (mode === "repack") return repackDocx(doc);
  const session = createCanonicalSession(doc).unwrap();
  const result = await serializeCanonicalSave({
    snapshot: session.captureSaveSnapshot(),
    options: { mode },
  });
  expect(result.path).toBe(mode === "full" ? "full-repack" : "selective");
  return result.buffer;
};
const family =
  '<w:style w:type="paragraph" w:styleId="P"><w:name w:val="Parent"/><w:pPr><w:spacing w:before="240"/></w:pPr><w:rPr><w:color w:val="FF0000"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="C"><w:name w:val="Child"/><w:basedOn w:val="P"/><w:rPr><w:i   /></w:rPr></w:style>';
for (const mode of ["repack", "full", "prefer-selective"] as const) {
  for (const field of ["name", "pPr", "rPr", "basedOn"] as const) {
    test(`${mode} keeps inherited formatting out of the child when editing ${field}`, async () => {
      const doc = await fixture(family);
      const child = styleOf(doc, "C");
      expect(child.rPr?.color?.rgb).toBe("FF0000");
      expect(child.pPr?.spaceBefore).toBe(240);
      switch (field) {
        case "name":
          child.name = "Renamed";
          break;
        case "pPr":
          child.pPr = { ...child.pPr, keepNext: true };
          break;
        case "rPr":
          child.rPr = { ...child.rPr, bold: true };
          break;
        case "basedOn":
          child.basedOn = "Normal";
          break;
        default:
          field satisfies never;
      }
      const saved = await save(doc, mode);
      const childXml = itemAt((await xmlOf(saved)).split('w:styleId="C"'), 1);
      const xml = itemAt(childXml.split("</w:style>"), 0);
      expect(xml).toContain(`<w:name w:val="${child.name}"/>`);
      expect(xml).toContain(`<w:basedOn w:val="${child.basedOn}"/>`);
      expect(xml).toContain("<w:i");
      if (field !== "rPr") expect(xml).toContain("<w:rPr><w:i   /></w:rPr>");
      if (field === "pPr") expect(xml).toContain("<w:keepNext");
      if (field === "rPr") expect(xml).toMatch(/<w:b\b/u);
      expect(xml).not.toContain("<w:color");
      expect(xml).not.toContain("<w:spacing");
    });
  }
}

const tier = fc.record({
  bold: fc.option(fc.boolean(), { nil: undefined }),
  italic: fc.option(fc.boolean(), { nil: undefined }),
  keepNext: fc.option(fc.boolean(), { nil: undefined }),
  header: fc.option(fc.boolean(), { nil: undefined }),
  cantSplit: fc.option(fc.boolean(), { nil: undefined }),
  noWrap: fc.option(fc.boolean(), { nil: undefined }),
  edits: fc.subarray([
    "name",
    "bold",
    "italic",
    "keepNext",
    "header",
    "cantSplit",
    "noWrap",
    "layout",
    "conditional",
  ] as const),
  clear: fc.boolean(),
});

// An empty formatting element makes no declarations, just like an absent one.
const declarations = (style: Style | undefined) => {
  if (!style) return undefined;
  return Object.fromEntries(
    Object.entries(style).filter(
      ([, value]) =>
        !value || typeof value !== "object" || Object.keys(value).length > 0,
    ),
  );
};
const checkStyles = (xml: string) => {
  // Remove the links in a second read to observe declarations independently of resolution.
  const stated = parseStyles(
    xml.replaceAll(/<w:basedOn w:val="Tier\d+"\/>/gu, ""),
    null,
  );
  const resolved = parseStyles(xml, null);
  return [...resolved]
    .filter(([id]) => id.startsWith("Tier"))
    .map(([id, style]) => ({
      style: declarations(style),
      own: declarations(stated.get(id)),
    }));
};

test(
  "style edits preserve declarations across inheritance chains",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.array(tier, { minLength: 1, maxLength: 4 }),
        fc.constantFrom("paragraph", "table"),
        fc.boolean(),
        async (chain, type, clone) => {
          const expected = chain.map((values, index): Style => {
            const id = `Tier${index}`;
            const style: Style = {
              styleId: id,
              type,
              name: id,
              rPr: { bold: values.bold, italic: values.italic },
              pPr: { keepNext: values.keepNext },
            };
            if (index > 0) style.basedOn = `Tier${index - 1}`;
            if (type === "table") {
              style.trPr = {};
              if (values.header !== undefined)
                style.trPr.header = values.header;
              if (values.cantSplit !== undefined)
                style.trPr.cantSplit = values.cantSplit;
              if (values.noWrap !== undefined)
                style.tcPr = { noWrap: values.noWrap };
              if (index === 0) {
                style.tblPr = { layout: "fixed", justification: "center" };
                style.tblStylePr = [
                  { type: "firstRow", rPr: { bold: true, italic: true } },
                ];
              }
            }
            return style;
          });
          const parsed = await fixture(
            expected.map((style) => serializeStyle(style)).join(""),
          );
          const doc = clone ? structuredClone(parsed) : parsed;
          for (const [index, own] of expected.entries()) {
            const current = styleOf(doc, own.styleId);
            const values = itemAt(chain, index);
            for (const key of values.edits) {
              if (key === "name") {
                own.name = current.name = "Edited";
                continue;
              }
              if (key === "bold" || key === "italic") {
                const value = values.clear ? undefined : !current.rPr?.[key];
                for (const style of [own, current]) {
                  style.rPr ??= {};
                  style.rPr[key] = value;
                }
                continue;
              }
              if (key === "keepNext") {
                const value = values.clear ? undefined : !current.pPr?.keepNext;
                for (const style of [own, current]) {
                  style.pPr ??= {};
                  if (value === undefined) delete style.pPr.keepNext;
                  else style.pPr.keepNext = value;
                }
                continue;
              }
              if (type !== "table") continue;
              if (key === "header" || key === "cantSplit") {
                const value = values.clear ? undefined : !current.trPr?.[key];
                for (const style of [own, current]) {
                  style.trPr ??= {};
                  if (value !== undefined) style.trPr[key] = value;
                  else if (key === "header") delete style.trPr.header;
                  else delete style.trPr.cantSplit;
                }
              } else if (key === "noWrap") {
                const value = values.clear ? undefined : !current.tcPr?.noWrap;
                for (const style of [own, current]) {
                  style.tcPr ??= {};
                  if (value === undefined) delete style.tcPr.noWrap;
                  else style.tcPr.noWrap = value;
                }
              } else if (key === "layout") {
                for (const style of [own, current])
                  style.tblPr = { ...style.tblPr, layout: "autofit" };
              } else if (key === "conditional") {
                for (const style of [own, current])
                  style.tblStylePr = [
                    {
                      type: "firstRow",
                      rPr: { ...style.tblStylePr?.at(0)?.rPr, bold: false },
                    },
                  ];
              } else key satisfies never;
            }
          }
          const oracle = checkStyles(serializeStylesXml({ styles: expected }));
          for (const mode of ["repack", "full", "prefer-selective"] as const) {
            const xml = await xmlOf(await save(doc, mode));
            expect(checkStyles(xml)).toEqual(oracle);
          }
        },
      ),
      {
        numRuns: 35,
        id: "style edits preserve declarations across inheritance chains",
      },
    );
  },
  propertyTestTimeout(30000),
);

test("editing inherited line spacing states its rule on the child", async () => {
  const doc = await fixture(
    family.replace('w:before="240"', 'w:line="240" w:lineRule="exact"'),
  );
  const paragraph = styleOf(doc, "C").pPr ?? panic("Missing inherited spacing");
  expect(paragraph.lineSpacingRule).toBe("exact");
  paragraph.lineSpacing = 300;
  const xml = itemAt(
    (await xmlOf(await save(doc, "repack"))).split('w:styleId="C"'),
    1,
  );
  const child = itemAt(xml.split("</w:style>"), 0);
  expect(child).toContain('w:line="300"');
  expect(child).toContain('w:lineRule="exact"');
});

const childOf = async (doc: Document) => {
  const part = await xmlOf(await save(doc, "repack"));
  return itemAt(itemAt(part.split('w:styleId="C"'), 1).split("</w:style>"), 0);
};
test("an inherited hanging indent keeps its direction when its amount changes", async () => {
  const doc = await fixture(
    family.replace(
      '<w:spacing w:before="240"/>',
      '<w:ind w:left="720" w:hanging="360"/>',
    ),
  );
  const child = styleOf(doc, "C");
  child.pPr = { ...child.pPr, indentFirstLine: -720 };
  expect(await childOf(doc)).toContain('w:hanging="720"');
});
test("an inherited row height rule accompanies the new height", async () => {
  const doc = await fixture(
    family
      .replaceAll('w:type="paragraph"', 'w:type="table"')
      .replace(
        "</w:style>",
        '<w:trPr><w:trHeight w:val="400" w:hRule="exact"/></w:trPr></w:style>',
      ),
  );
  const child = styleOf(doc, "C");
  expect(child.trPr?.heightRule).toBe("exact");
  child.trPr = { ...child.trPr, height: { value: 600, type: "dxa" } };
  expect(await childOf(doc)).toContain(
    '<w:trHeight w:val="600" w:hRule="exact"/>',
  );
});
const addNumbering = (zip: ZipArchive) =>
  zip.set(
    "word/numbering.xml",
    '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
  );
test("a numbered style retains a newly authored indent", async () => {
  const doc = await fixture(
    family.replace(
      "<w:rPr><w:i",
      '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr><w:rPr><w:i',
    ),
    addNumbering,
  );
  const child = styleOf(doc, "C");
  expect(child.pPr?.numPr?.kind).toBe("reference");
  child.pPr = { ...child.pPr, indentLeft: 720 };
  expect(await childOf(doc)).toContain('w:left="720"');
});
test("an explicit font can replace a theme slot with the same resolved family", async () => {
  const doc = await fixture(
    family.replace("<w:i   />", '<w:rFonts w:asciiTheme="majorHAnsi"/>'),
    (zip) =>
      zip.set(
        "word/theme/theme1.xml",
        '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Theme"><a:themeElements><a:clrScheme name="Colors"/><a:fontScheme name="Fonts"><a:majorFont><a:latin typeface="Example"/></a:majorFont></a:fontScheme></a:themeElements></a:theme>',
      ),
  );
  const child = styleOf(doc, "C");
  expect(child.rPr?.fontFamily?.ascii).toBe("Example");
  child.rPr = { ...child.rPr, fontFamily: { ascii: "Example" } };
  expect(await childOf(doc)).toContain('w:ascii="Example"');
});
test("table edits retain unmodeled bands and untouched conditions", async () => {
  const band =
    '<w:tblStylePr w:type="band1Horz"><w:rPr><w:i  /></w:rPr></w:tblStylePr>';
  const sizes =
    '<w:tblStyleRowBandSize w:val="2"/><w:tblStyleColBandSize w:val="3"/>';
  const doc = await fixture(
    `<w:style w:type="table" w:styleId="C"><w:tblPr>${sizes}</w:tblPr><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr>${band}</w:style>`,
  );
  const child = styleOf(doc, "C");
  child.tblPr = { ...child.tblPr, justification: "center" };
  const first = itemAt(child.tblStylePr ?? [], 0);
  first.rPr = { bold: false };
  const result = await childOf(doc);
  expect(result).toContain(sizes);
  expect(result).toContain(band);
});
test("a changed language keeps all resolved slots and unknown attributes", async () => {
  const doc = await fixture(
    family
      .replace(
        '<w:color w:val="FF0000"/>',
        '<w:lang w:val="en-US" w:eastAsia="ja-JP"/>',
      )
      .replace(
        "<w:i   />",
        '<w:lang xmlns:x="urn:extra" x:hint="kept" w:val="de-DE"/>',
      ),
  );
  const child = styleOf(doc, "C");
  child.rPr = {
    ...child.rPr,
    language: { ...child.rPr?.language, val: "fr-FR" },
  };
  const result = await childOf(doc);
  expect(result).toContain('w:val="fr-FR"');
  expect(result).toContain('w:eastAsia="ja-JP"');
  expect(result).toContain('x:hint="kept"');
});

const styleFields = {
  meta: {
    name: '<w:name w:val="Edited"/>',
    link: '<w:link w:val="Other"/>',
    next: '<w:next w:val="Normal"/>',
    uiPriority: '<w:uiPriority w:val="7"/>',
    hidden: "<w:hidden/>",
    semiHidden: "<w:semiHidden/>",
    unhideWhenUsed: "<w:unhideWhenUsed/>",
    qFormat: "<w:qFormat/>",
    personal: "<w:personal/>",
  },
  ...stylePropertySamples,
};
const draw = (samples: Record<string, string>) =>
  fc.subarray(Object.values(samples));
const selection = fc.record({
  meta: draw(styleFields.meta),
  pPr: draw(styleFields.pPr),
  rPr: draw(styleFields.rPr),
  tblPr: draw(styleFields.tblPr),
  trPr: draw(styleFields.trPr),
  tcPr: draw(styleFields.tcPr),
} satisfies Record<keyof typeof styleFields, fc.Arbitrary<string[]>>);
const chainXml = (tiers: readonly Record<string, string[]>[]) => {
  // Each revision in the chain, including repeated conditions, needs its own id.
  const allSamples: readonly string[] = Object.values(styleFields).flatMap(
    (samples) => Object.values(samples),
  );
  return tiers
    .map((fields, index) => {
      const last = index === tiers.length - 1;
      const id = last ? "C" : `Base${index}`;
      const mark = last ? ' x:mark="kept"' : "";
      const extra = last ? '<x:extra x:id="local"/>' : "";
      const groups = (offset: number) =>
        Object.keys(stylePropertySamples)
          .map((name) => {
            const body =
              fields[name]
                ?.map((sample) =>
                  sample.replaceAll(
                    /w:id="\d+"/gu,
                    `w:id="${index * 1000 + offset + allSamples.indexOf(sample)}"`,
                  ),
                )
                .join("") ?? "";
            return `<w:${name}${mark}>${body}${extra}</w:${name}>`;
          })
          .join("");
      return `<w:style xmlns:x="urn:extras" w:type="table" w:styleId="${id}"${mark}>${index ? `<w:basedOn w:val="Base${index - 1}"/>` : ""}${fields["meta"]?.join("") ?? ""}${groups(1)}<w:tblStylePr w:type="firstRow"${mark}>${groups(500)}${extra}</w:tblStylePr>${extra}</w:style>`;
    })
    .join("");
};

const partsOf = (xml: string) => {
  const parsed = parseStreamingXmlWithSourceRanges(xml);
  if (parsed.status !== "parsed") return panic("Cannot inspect style");
  const root = itemAt(getChildElements(parsed.value), 0);
  const style =
    getLocalName(root.name) === "style"
      ? root
      : getChildElements(root).find(
          (item) => getAttribute(item, "w", "styleId") === "C",
        );
  if (!style) return panic("Missing child style");
  const parts = new Map<string, string>();
  const visit = (element: XmlElement, prefix: string) => {
    for (const child of getChildElements(element)) {
      const range = getXmlSourceRange(child) ?? panic("Missing source range");
      const pathKey = prefix + "/" + child.name;
      parts.set(pathKey, xml.slice(range.start, range.end));
      visit(child, pathKey);
    }
  };
  visit(style, "");
  return parts;
};

test(
  "style element edits preserve unchanged source bytes and extensions",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.array(selection, { maxLength: 3 }),
        selection,
        async (parents, additions) => {
          const retained = Object.fromEntries(
            Object.entries(additions).map(([name, samples]) => [
              name,
              samples.filter((_, index) => index % 2 === 1),
            ]),
          );
          const original = chainXml([...parents, retained]);
          const doc = await fixture(original);
          const desired = await fixture(chainXml([...parents, additions]));
          const before = partsOf(serializeStyle(styleOf(doc, "C"), "resolved"));
          const wanted = partsOf(
            serializeStyle(styleOf(desired, "C"), "resolved"),
          );
          doc.package.styles =
            desired.package.styles ?? panic("No replacement table");
          const buffer = await save(doc, "repack");
          const xml = await xmlOf(buffer);
          const saved = partsOf(xml);
          const reopened = await parseDocx(buffer, { preloadFonts: false });
          const actual = partsOf(
            serializeStyle(styleOf(reopened, "C"), "resolved"),
          );
          const initial = partsOf(
            `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${original}</w:styles>`,
          );
          for (const [key, value] of initial)
            if (before.get(key) === wanted.get(key))
              expect(saved.get(key), key).toBe(value);
          for (const [key, value] of wanted)
            // An empty container (for example an unread row height) states no values.
            if (
              before.get(key) !== value &&
              !value.includes("</w:") &&
              !Object.keys(stylePropertySamples).some((name) =>
                key.endsWith("/w:" + name),
              )
            )
              expect(actual.get(key), key).toEqual(value);
          for (const marker of ['x:mark="kept"', '<x:extra x:id="local"/>'])
            expect(xml.split(marker).length).toBe(
              original.split(marker).length,
            );
        },
      ),
      {
        numRuns: 30,
        id: "style element edits preserve unchanged source bytes and extensions",
      },
    );
  },
  propertyTestTimeout(30000),
);

test("clearing an inherited tab makes no local declaration", async () => {
  const doc = await fixture(
    family.replace(
      '<w:spacing w:before="240"/>',
      '<w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs>',
    ),
  );
  const child = styleOf(doc, "C");
  const original = await xmlOf(doc.originalBuffer ?? panic("No original"));
  expect(child.pPr?.tabs).toHaveLength(1);
  child.pPr = { ...child.pPr, tabs: [] };
  expect(await xmlOf(await save(doc, "repack"))).toBe(original);
});

test("editing another row property preserves row height", async () => {
  const height = '<w:trHeight w:val="480" w:hRule="atLeast"/>';
  const doc = await fixture(
    `<w:style w:type="table" w:styleId="C"><w:trPr>${height}</w:trPr></w:style>`,
  );
  const child = styleOf(doc, "C");
  child.trPr = { ...child.trPr, cantSplit: true };
  const saved = await childOf(doc);
  expect(saved).toContain(height);
  expect(saved).toContain("<w:cantSplit");
});

test("indent edits keep the original spelling of both directions", async () => {
  const doc = await fixture(
    '<w:style w:type="paragraph" w:styleId="C"><w:pPr><w:ind w:start="720" w:end="360"/></w:pPr></w:style>',
  );
  const child = styleOf(doc, "C");
  expect(child.pPr).toMatchObject({ indentLeft: 720, indentRight: 360 });
  child.pPr = { ...child.pPr, indentLeft: 1440 };
  delete child.pPr.indentRight;
  const xml = await xmlOf(await save(doc, "repack"));
  expect(xml).toContain('<w:ind w:start="1440"/>');
  expect(parseStyles(xml, null).get("C")?.pPr?.indentRight).toBeUndefined();
});

test("table and cell side edits retain start and end without duplicate sides", async () => {
  const doc = await fixture("", (zip) =>
    zip.set(
      path,
      `<w:styles xmlns:w="${mainUri}"><w:style w:type="table" w:styleId="C"><w:tblPr><w:tblBorders><w:start w:val="single"/></w:tblBorders><w:tblCellMar><w:end w:w="20" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tcPr><w:tcBorders><w:end w:val="single"/></w:tcBorders><w:tcMar><w:start w:w="20" w:type="dxa"/></w:tcMar></w:tcPr></w:style></w:styles>`,
    ),
  );
  const child = styleOf(doc, "C");
  for (const border of [
    child.tblPr?.borders?.left,
    child.tcPr?.borders?.right,
  ]) {
    if (!border) panic("Missing border");
    border.size = 12;
  }
  for (const margin of [
    child.tblPr?.cellMargins?.right,
    child.tcPr?.margins?.left,
  ]) {
    if (!margin) panic("Missing margin");
    margin.value = 40;
  }
  const xml = await xmlOf(await save(doc, "repack"));
  expect(xml).not.toMatch(/<w:(?:left|right)\b/u);
  const reopened = parseStyles(xml, null).get("C");
  expect(reopened?.tblPr).toEqual(child.tblPr);
  expect(reopened?.tcPr).toEqual(child.tcPr);
});

const expectMainNamespace = (xml: string, uri: string) => {
  const parsed = parseStreamingXmlWithSourceRanges(xml);
  if (parsed.status !== "parsed") panic("Invalid styles");
  const visit = (node: XmlElement) => {
    for (const child of getChildElements(node)) {
      expect(getNamespaceUri(child)).toBe(uri);
      visit(child);
    }
  };
  visit(parsed.value);
};
for (const prefix of ["w", "q"]) {
  test(`Strict style edits preserve ${prefix} namespace and percentage spelling`, async () => {
    const uri = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    const source =
      '<w:style w:type="table" w:styleId="C"><w:name w:val="Table"/><w:tblPr><w:tblW w:w="25%" w:type="pct"/></w:tblPr></w:style>';
    const doc = await fixture("", (zip) =>
      zip.set(
        path,
        `<${prefix}:styles xmlns:${prefix}="${uri}">${source.replaceAll("w:", prefix + ":")}</${prefix}:styles>`,
      ),
    );
    const child = styleOf(doc, "C");
    expect(child.tblPr?.width?.value).toBe(1250);
    child.tblPr = {
      ...child.tblPr,
      width: { type: "pct", value: 2500 },
      layout: "fixed",
    };
    const xml = await xmlOf(await save(doc, "repack"));
    expect(xml).toContain(`${prefix}:w="50%"`);
    expectMainNamespace(xml, uri);
    expect(xml.match(/xmlns:/gu)).toHaveLength(1);
    expect(parseStyles(xml, null).get("C")?.tblPr).toEqual(child.tblPr);
  });
}

test("editing a style reuses the namespace already bound on the root", async () => {
  const doc = await fixture(family);
  styleOf(doc, "C").name = "Edited";
  const xml = await xmlOf(await save(doc, "repack"));
  expect(xml.slice(xml.indexOf("<w:style "))).not.toContain("xmlns:");
});

const singleStyle = (body: string) =>
  fixture(`<w:style w:type="paragraph" w:styleId="C">${body}</w:style>`);
test("removing the final tab removes the empty containers", async () => {
  const doc = await singleStyle(
    '<w:pPr><w:tabs><w:tab w:pos="720" w:val="left"/></w:tabs></w:pPr>',
  );
  styleOf(doc, "C").pPr = { tabs: [] };
  expect(await childOf(doc)).not.toContain("<w:pPr");
});
test("separate tab entries keep their positions and single-valued duplicates disappear on removal", async () => {
  const doc = await singleStyle(
    '<w:pPr><w:tabs><w:tab w:pos="0720" w:val="left"/><w:tab w:pos="720" w:val="right"/></w:tabs></w:pPr><w:rPr><w:b/><w:b/><w:i/><w:i/></w:rPr>',
  );
  const child = styleOf(doc, "C");
  itemAt(child.pPr?.tabs ?? [], 0).alignment = "center";
  delete child.rPr?.bold;
  const xml = await childOf(doc);
  expect(xml.match(/<w:tab\b/gu)).toHaveLength(2);
  expect(xml).toContain('<w:tab w:pos="720" w:val="right"/>');
  expect(xml).toContain('w:val="center"');
  expect(xml).not.toContain("<w:b");
  expect(xml).toContain("<w:i/><w:i/>");
});
test("editing the first conditional group retains its unedited peer", async () => {
  const group =
    '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr>';
  const doc = await fixture(
    `<w:style w:type="table" w:styleId="C">${group.repeat(2)}</w:style>`,
  );
  const child = styleOf(doc, "C");
  itemAt(child.tblStylePr ?? [], 0).rPr = { bold: false };
  const xml = await childOf(doc);
  expect(xml.match(/<w:tblStylePr/gu)).toHaveLength(2);
  expect(xml).toContain(group);
  expect(xml).toContain('w:val="0"');
});
test("extensions do not move a new run property ahead of earlier siblings", async () => {
  const doc = await singleStyle(
    '<w:rPr><x:extra xmlns:x="urn:extra"/><w:b/><w:sz w:val="24"/></w:rPr>',
  );
  const child = styleOf(doc, "C");
  child.rPr = { ...child.rPr, color: { rgb: "123456" } };
  expect(await childOf(doc)).toContain('<w:b/><w:color w:val="123456"/><w:sz');
});

test("defaults edits retain unmodeled children and attributes", async () => {
  const extra = '<e:extra xmlns:e="urn:extra"/>';
  const doc = await fixture("", (zip) =>
    zip.set(
      path,
      `<w:styles xmlns:w="${mainUri}"><w:docDefaults><w:pPrDefault><w:pPr w:custom="keep">${extra}<w:spacing w:after="120"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>`,
    ),
  );
  const styles = doc.package.styles ?? panic("Missing defaults");
  styles.docDefaults = { ...styles.docDefaults, pPr: { spaceAfter: 360 } };
  const xml = await xmlOf(await save(doc, "repack"));
  expect(xml).toContain(extra);
  expect(xml).toContain('w:custom="keep"');
  expect(xml).toContain('w:after="360"');
});

test(
  "styles keep the source namespace across prefix and conformance choices",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.constantFrom("w", "x", ""),
        fc.boolean(),
        fc.constantFrom("default", "indent", "bold"),
        async (prefix, strict, edit) => {
          const uri = strict
            ? "http://purl.oclc.org/ooxml/wordprocessingml/main"
            : mainUri;
          const tag = prefix ? prefix + ":" : "";
          const attr = prefix || "x";
          const bindings =
            `xmlns:${attr}="${uri}"` + (prefix ? "" : ` xmlns="${uri}"`);
          const doc = await fixture("", (zip) =>
            zip.set(
              path,
              `<${tag}styles ${bindings} xmlns:e="urn:extra"><${tag}style ${attr}:type="paragraph" ${attr}:styleId="C" e:foo="kept"><${tag}pPr><${tag}ind ${attr}:left="720"/></${tag}pPr></${tag}style></${tag}styles>`,
            ),
          );
          const child = styleOf(doc, "C");
          if (edit === "default") child.default = true;
          if (edit === "indent") child.pPr = { ...child.pPr, indentRight: 360 };
          if (edit === "bold") child.rPr = { bold: true };
          const xml = await xmlOf(await save(doc, "repack"));
          expect(xml).toContain('e:foo="kept"');
          expectMainNamespace(xml, uri);
          expect(parseStyles(xml, null).get("C")).toEqual(child);
        },
      ),
      {
        numRuns: 36,
        id: "styles keep the source namespace across prefix and conformance choices",
      },
    );
  },
  propertyTestTimeout(30000),
);

test("new Strict directions use the source profile beside a foreign attribute", async () => {
  const uri = "http://purl.oclc.org/ooxml/wordprocessingml/main";
  const doc = await fixture("", (zip) =>
    zip.set(
      path,
      `<styles xmlns="${uri}" xmlns:x="${uri}" xmlns:e="urn:extra"><style x:type="paragraph" x:styleId="C"><pPr><ind x:start="720" e:end="kept"/></pPr></style></styles>`,
    ),
  );
  const child = styleOf(doc, "C");
  child.pPr = { ...child.pPr, indentRight: 360 };
  const xml = await xmlOf(await save(doc, "repack"));
  expect(xml).toContain('x:end="360"');
  expect(xml).toContain('e:end="kept"');
  expect(parseStyles(xml, null).get("C")?.pPr).toEqual(child.pPr);
});

test("editing the second conditional group preserves both entries and their other properties", async () => {
  const first =
    '<w:tblStylePr w:type="firstRow"><w:rPr><w:i   /></w:rPr></w:tblStylePr>';
  const other = '<w:color w:val="123456"/>';
  const doc = await fixture(
    `<w:style w:type="table" w:styleId="C">${first}<w:tblStylePr w:type="firstRow"><w:rPr><w:b/>${other}</w:rPr></w:tblStylePr></w:style>`,
  );
  const child = styleOf(doc, "C");
  const second = itemAt(child.tblStylePr ?? [], 1);
  second.rPr = { ...second.rPr, bold: false };
  const xml = await xmlOf(await save(doc, "repack"));
  expect(xml).toContain(first);
  expect(xml).toContain(other);
  expect(parseStyles(xml, null).get("C")?.tblStylePr).toEqual(child.tblStylePr);
});

test("a table style row height survives an edit and reopen", async () => {
  const doc = await fixture(
    '<w:style w:type="table" w:styleId="C"><w:trPr><w:trHeight w:val="480" w:hRule="atLeast"/></w:trPr></w:style>',
  );
  const original = doc.originalBuffer ?? panic("Missing original");
  expect(await xmlOf(await repackDocx(doc))).toBe(await xmlOf(original));
  const style = styleOf(doc, "C");
  expect(style.trPr?.height).toEqual({ value: 480, type: "dxa" });
  style.trPr = {
    ...style.trPr,
    height: { value: 720, type: "dxa" },
    heightRule: "exact",
  };
  const saved = await repackDocx(doc);
  const reopened = await parseDocx(saved, { preloadFonts: false });
  expect(styleOf(reopened, "C").trPr).toMatchObject({
    height: { value: 720, type: "dxa" },
    heightRule: "exact",
  });
});

test.each(['w:hRule="auto"', 'w:val="0"', 'w:val="0" w:hRule="auto"'])(
  "editing a table style keeps the source height reset %s",
  async (reset) => {
    const height = `<w:trHeight ${reset}/>`;
    const doc = await fixture(
      `<w:style w:type="table" w:styleId="C"><w:trPr>${height}</w:trPr></w:style>`,
    );
    const style = styleOf(doc, "C");
    style.trPr = { ...style.trPr, cantSplit: true };
    expect(await childOf(doc)).toContain(height);
  },
);

test("editing a descendant of a height reset does not author the reset again", async () => {
  const doc = await fixture(
    '<w:style w:type="table" w:styleId="A"><w:trPr><w:trHeight w:val="900" w:hRule="exact"/></w:trPr></w:style>' +
      '<w:style w:type="table" w:styleId="B"><w:basedOn w:val="A"/><w:trPr><w:trHeight w:hRule="auto"/></w:trPr></w:style>' +
      '<w:style w:type="table" w:styleId="C"><w:basedOn w:val="B"/></w:style>',
  );
  const style = styleOf(doc, "C");
  style.trPr = { ...style.trPr, cantSplit: true };
  const child = await childOf(doc);
  expect(child).toContain("<w:cantSplit");
  expect(child).not.toContain("<w:trHeight");
});

const reopen = (bytes: ArrayBuffer) =>
  parseDocx(bytes, { preloadFonts: false });
const addedStyle = (doc: Document) => {
  const added = {
    ...structuredClone(styleOf(doc, "C")),
    styleId: "Added",
    name: "Added",
  };
  const definitions = doc.package.styles ?? panic("No style table");
  definitions.styles.push(added);
  return added;
};

test(
  "a cloned style inherits every unchanged formatting element after reopen",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.integer({ min: 100, max: 900 }),
        fc.boolean(),
        fc.constantFrom("repack", "full", "prefer-selective", "create"),
        async (amount, bold, mode) => {
          const tab = (pos: number, alignment: string) =>
            `<w:tab w:val="${alignment}" w:pos="${pos}"/>`;
          const paragraph = await fixture(
            `<w:style w:type="paragraph" w:styleId="P"><w:name w:val="Parent"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:pBdr><w:top w:val="single"/></w:pBdr><w:tabs>${tab(720, "left")}${tab(1440, "right")}</w:tabs><w:ind w:left="${amount}"/></w:pPr><w:rPr><w:b w:val="${Number(bold)}"/></w:rPr></w:style>` +
              `<w:style w:type="paragraph" w:styleId="C"><w:name w:val="Child"/><w:basedOn w:val="P"/><w:pPr><w:pBdr><w:bottom w:val="double"/></w:pBdr><w:tabs>${tab(1440, "clear")}</w:tabs></w:pPr><w:rPr><w:i/></w:rPr></w:style>`,
            addNumbering,
          );
          const table = await fixture(
            '<w:style w:type="table" w:styleId="P"><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>' +
              '<w:style w:type="table" w:styleId="C"><w:basedOn w:val="P"/><w:tblStylePr w:type="firstRow"><w:rPr><w:i/></w:rPr></w:tblStylePr></w:style>',
          );
          for (const doc of [paragraph, table]) {
            const added = addedStyle(doc);
            const saved = await reopen(
              mode === "create" ? await createDocx(doc) : await save(doc, mode),
            );
            expect(styleOf(saved, "Added")).toEqual(added);
            const parent = styleOf(saved, "P");
            if (doc === paragraph) {
              parent.rPr = { bold: !bold };
              parent.pPr = {
                ...parent.pPr,
                indentLeft: amount + 1,
                tabs: [
                  { position: 720, alignment: "center" },
                  { position: 1440, alignment: "center" },
                ],
                borders: { top: { style: "double" } },
              };
            } else {
              itemAt(parent.tblStylePr ?? [], 0).rPr = { bold: false };
            }
            const later = await reopen(await repackDocx(saved));
            const result = styleOf(later, "Added");
            if (doc === paragraph) {
              expect(result.rPr).toMatchObject({ bold: !bold, italic: true });
              expect(result.pPr?.indentLeft).toBe(amount + 1);
              expect(result.pPr?.tabs).toEqual([
                { position: 720, alignment: "center" },
                { position: 1440, alignment: "clear" },
              ]);
              expect(result.pPr?.borders).toMatchObject({
                top: { style: "double" },
                bottom: { style: "double" },
              });
            } else
              expect(itemAt(result.tblStylePr ?? [], 0).rPr).toMatchObject({
                bold: false,
                italic: true,
              });
          }
        },
      ),
      {
        id: "a cloned style inherits every unchanged formatting element after reopen",
        numRuns: 12,
      },
    );
  },
  propertyTestTimeout(30000),
);

for (const order of ["parent first", "child first"]) {
  for (const operation of ["added", "edited"]) {
    test(`an ${operation} parent supplies the saved formatting with ${order}`, async () => {
      const doc = await fixture(family);
      const child = addedStyle(doc);
      const definitions = doc.package.styles ?? panic("No style table");
      const parent = styleOf(doc, "P");
      if (operation === "added") {
        child.basedOn = "NewParent";
        definitions.styles.push({
          type: "paragraph",
          styleId: "NewParent",
          name: "Parent",
          basedOn: "P",
          rPr: { color: { rgb: "0000FF" } },
        });
      } else parent.rPr = { color: { rgb: "0000FF" } };
      definitions.styles.sort(
        (left, right) =>
          (Number(left.styleId === "Added") -
            Number(right.styleId === "Added")) *
          (order === "child first" ? -1 : 1),
      );
      const saved = await reopen(await repackDocx(doc));
      expect(styleOf(saved, "Added")).toEqual(child);
      styleOf(saved, "P").pPr = { spaceBefore: 540 };
      const next = styleOf(await reopen(await createDocx(saved)), "Added");
      expect(next.pPr?.spaceBefore).toBe(540);
      expect(next.rPr?.color?.rgb).toBe("FF0000");
    });
  }
}

test("a partial model inherits omitted parent fields and retains explicit off", async () => {
  const doc = await fixture(family.replace("<w:color", "<w:b/><w:color"));
  const defs = doc.package.styles ?? panic("Missing styles");
  defs.styles = [
    {
      type: "paragraph",
      styleId: "Added",
      name: "Parent",
      basedOn: "P",
      rPr: { bold: false, color: { rgb: "FF0000" } },
    },
  ];
  const saved = await reopen(await repackDocx(doc));
  const child = styleOf(saved, "Added");
  expect(child.name).toBe("Parent");
  expect(child.pPr?.spaceBefore).toBe(240);
  expect(child.rPr?.bold).toBe(false);
  styleOf(saved, "P").rPr = { bold: true, color: { rgb: "0000FF" } };
  expect(
    styleOf(await reopen(await repackDocx(saved)), "Added").rPr,
  ).toMatchObject({ bold: false, color: { rgb: "0000FF" } });
});

for (const kind of ["missing", "cycle", "different type"]) {
  test(`an added style with a ${kind} parent keeps all declarations`, async () => {
    const doc = await fixture(family);
    const child = addedStyle(doc);
    if (kind === "missing") child.basedOn = "Absent";
    if (kind === "cycle") styleOf(doc, "P").basedOn = "Added";
    if (kind === "different type") child.type = "character";
    const xml = await xmlOf(await repackDocx(doc));
    const added = itemAt(
      itemAt(xml.split('w:styleId="Added"'), 1).split("</w:style>"),
      0,
    );
    expect(added).toContain(`<w:basedOn w:val="${child.basedOn}"/>`);
    expect(added).toContain('w:val="FF0000"');
  });
}

test("an added style compares with the parent's inheritance after an ancestor edit", async () => {
  const doc = await fixture(family);
  const child = addedStyle(doc);
  child.basedOn = "C";
  styleOf(doc, "P").rPr = { color: { rgb: "0000FF" } };
  const saved = await reopen(await repackDocx(doc));
  expect(styleOf(saved, "C").rPr?.color?.rgb).toBe("0000FF");
  expect(styleOf(saved, "Added")).toEqual(child);
});

test("a fresh document keeps equal declarations from its authored style table", async () => {
  const doc = createEmptyDocument();
  doc.package.styles = {
    styles: [
      { type: "paragraph", styleId: "P", name: "Parent", rPr: { bold: true } },
      {
        type: "paragraph",
        styleId: "C",
        name: "Child",
        basedOn: "P",
        rPr: { bold: true },
      },
    ],
  };
  const saved = await reopen(await createDocx(doc));
  styleOf(saved, "P").rPr = { bold: false };
  expect(styleOf(await reopen(await repackDocx(saved)), "C").rPr?.bold).toBe(
    true,
  );
});

const numbering = (id: number) => `<w:numPr><w:numId w:val="${id}"/></w:numPr>`;

test("an unbased addition excludes indents below its numbering binding", async () => {
  const doc = await fixture(
    `<w:style w:type="paragraph" w:styleId="C"><w:name w:val="Child"/><w:pPr>${numbering(1)}</w:pPr></w:style>`,
    addNumbering,
  );
  const added = addedStyle(doc);
  added.pPr = { ...added.pPr, indentLeft: 720 };
  const saved = await reopen(await repackDocx(doc));
  expect(styleOf(saved, "Added").pPr).toEqual(styleOf(doc, "C").pPr);
});

test("adding a style chain reads each parent link a bounded number of times", async () => {
  const doc = await fixture(family);
  const defs = doc.package.styles ?? panic("Missing styles");
  const count = 64;
  let reads = 0;
  const link = (i: number): Style => ({
    type: "paragraph",
    styleId: `Style${i}`,
    name: `Style${i}`,
    get basedOn() {
      reads++;
      return i === 1 ? "P" : `Style${i - 1}`;
    },
  });
  for (let i = count; i > 0; i--) defs.styles.push(link(i));
  await planStyles({
    doc,
    originalZip: await ZipArchive.read(
      doc.originalBuffer ?? panic("Missing source"),
    ),
    omissions: "keep",
  });
  expect(reads).toBeGreaterThanOrEqual(count);
  expect(reads).toBeLessThan(count * 20);
});

test(
  "numbering changes preserve inherited and owned indent groups on added styles",
  async () => {
    await assertProperty(
      fc.asyncProperty(fc.integer({ min: 100, max: 900 }), async (amount) => {
        const same = `<w:ind w:left="${amount}" w:firstLine="60"/>`;
        const different = `<w:ind w:left="${amount + 1}"/>`;
        const rows = [
          [numbering(1) + same, numbering(0) + same],
          [numbering(1) + same, numbering(0) + different],
          [same, numbering(1) + same],
          [same, numbering(1) + '<w:ind w:right="360"/>'],
          [numbering(1), same],
          [numbering(1) + same, numbering(2) + same],
          [numbering(1) + same, numbering(2) + different],
          [numbering(1) + same, numbering(1) + '<w:ind w:firstLine="60"/>'],
        ] as const;
        const doc = await fixture(
          `<w:style w:type="paragraph" w:styleId="Base"><w:pPr>${same}</w:pPr></w:style>` +
            rows
              .map(
                ([parent, child], i) =>
                  `<w:style w:type="paragraph" w:styleId="P${i}"><w:basedOn w:val="Base"/><w:pPr>${parent}</w:pPr></w:style>` +
                  `<w:style w:type="paragraph" w:styleId="C${i}"><w:name w:val="Child"/><w:basedOn w:val="P${i}"/><w:pPr>${child}</w:pPr></w:style>`,
              )
              .join(""),
          addNumbering,
        );
        const defs = doc.package.styles ?? panic("Missing styles");
        const additions = rows.map((_, i) => {
          const clone = structuredClone(styleOf(doc, `C${i}`));
          clone.styleId = `Added${i}`;
          return clone;
        });
        defs.styles.push(...additions);
        const saved = await reopen(await repackDocx(doc));
        expect(additions.map(({ styleId }) => styleOf(saved, styleId))).toEqual(
          additions,
        );
      }),
      {
        id: "numbering changes preserve inherited and owned indent groups on added styles",
        numRuns: 6,
      },
    );
  },
  propertyTestTimeout(30000),
);

test("a partial addition rebinding the same list starts its own indent groups", async () => {
  const doc = await fixture(
    `<w:style w:type="paragraph" w:styleId="P"><w:pPr>${numbering(1)}<w:ind w:left="720" w:firstLine="60"/></w:pPr></w:style>` +
      '<w:style w:type="paragraph" w:styleId="C"><w:basedOn w:val="P"/></w:style>',
    addNumbering,
  );
  const added = addedStyle(doc);
  added.pPr = {
    numPr: paragraphNumberingReference({ numId: 1 }),
    indentFirstLine: 60,
  };
  expect(
    styleOf(await reopen(await repackDocx(doc)), "Added").pPr
      ?.numberingStyleIndentOverrides,
  ).toEqual({ left: false, firstLine: true });
});

for (const mode of ["full", "prefer-selective"] as const) {
  test(`${mode} compares edited parents with the saved numbering instances`, async () => {
    const doc = await fixture(family, addNumbering);
    const added = addedStyle(doc);
    const parent = styleOf(doc, "P");
    const definitions = doc.package.numbering ?? panic("Missing numbering");
    definitions.nums.push({ numId: 3, abstractNumId: 0 });
    parent.pPr = {
      ...parent.pPr,
      numPr: paragraphNumberingReference({ numId: 3 }),
    };
    added.pPr = { ...added.pPr, numPr: { kind: "none" } };
    const saved = await reopen(await save(doc, mode));
    expect(styleOf(saved, "P").pPr?.numPr).toEqual(parent.pPr.numPr);
    expect(styleOf(saved, "Added").pPr?.numPr).toEqual(added.pPr.numPr);
  });
}

test("a cloned style inherits independent attributes and keeps the line pair together", async () => {
  const doc = await fixture(
    '<w:style w:type="paragraph" w:styleId="P"><w:pPr><w:spacing w:before="120" w:line="240" w:lineRule="auto"/><w:ind w:left="720"/></w:pPr><w:rPr><w:rFonts w:ascii="Alpha"/></w:rPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="C"><w:name w:val="Child"/><w:basedOn w:val="P"/><w:pPr><w:spacing w:after="80" w:line="300" w:lineRule="auto"/><w:ind w:right="90"/></w:pPr><w:rPr><w:rFonts w:hAnsi="Beta"/></w:rPr></w:style>',
  );
  const added = addedStyle(doc);
  const saved = await reopen(await repackDocx(doc));
  expect(styleOf(saved, "Added")).toEqual(added);
  const parent = styleOf(saved, "P");
  parent.pPr = {
    ...parent.pPr,
    spaceBefore: 180,
    indentLeft: 800,
    lineSpacingRule: "exact",
  };
  parent.rPr = { fontFamily: { ascii: "Gamma" } };
  const next = styleOf(await reopen(await repackDocx(saved)), "Added");
  expect(next.pPr).toMatchObject({
    spaceBefore: 180,
    spaceAfter: 80,
    indentLeft: 800,
    indentRight: 90,
    lineSpacing: 300,
    lineSpacingRule: "auto",
  });
  expect(next.rPr?.fontFamily).toMatchObject({ ascii: "Gamma", hAnsi: "Beta" });
});

test.each([0, 1, 2])(
  "a style writes its explicit grid span of %i exactly once per cell property set",
  async (span) => {
    const declaration = `<w:gridSpan w:val="${span}"/>`;
    const properties = `<w:tcPr>${declaration}</w:tcPr>`;
    const doc = await fixture(
      `<w:style w:type="table" w:styleId="C">${properties}<w:tblStylePr w:type="firstRow">${properties}</w:tblStylePr></w:style>`,
    );
    const style = styleOf(doc, "C");
    expect(style.tcPr?.gridSpan).toBe(span);
    const serialized = serializeStyle(style);
    expect(serialized.match(/<w:tcPr>.*?<\/w:tcPr>/g)).toEqual([
      properties,
      properties,
    ]);
    const reopened = await parseDocx(await createDocx(doc), {
      preloadFonts: false,
    });
    const saved = styleOf(reopened, "C");
    expect(saved.tcPr?.gridSpan).toBe(span);
    expect(saved.tblStylePr?.at(0)?.tcPr?.gridSpan).toBe(span);
  },
);

test("a cloned table style still inherits its row height after reopen", async () => {
  const doc = await fixture(
    '<w:style w:type="table" w:styleId="P"><w:trPr><w:trHeight w:val="480" w:hRule="exact"/></w:trPr></w:style>' +
      '<w:style w:type="table" w:styleId="C"><w:basedOn w:val="P"/></w:style>',
  );
  const added = addedStyle(doc);
  expect(added.trPr?.height?.value).toBe(480);
  const bytes = await repackDocx(doc);
  const tail = itemAt((await xmlOf(bytes)).split('w:styleId="Added"'), 1);
  expect(itemAt(tail.split("</w:style>"), 0)).not.toContain("<w:trHeight");
  const saved = await reopen(bytes);
  expect(styleOf(saved, "Added").trPr).toMatchObject({
    height: { type: "dxa", value: 480 },
    heightRule: "exact",
  });
  const parent = styleOf(saved, "P");
  parent.trPr = { height: { type: "dxa", value: 720 }, heightRule: "atLeast" };
  const later = await reopen(await repackDocx(saved));
  expect(styleOf(later, "Added").trPr).toMatchObject({
    height: { type: "dxa", value: 720 },
    heightRule: "atLeast",
  });
});
