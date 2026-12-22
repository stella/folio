import { panic } from "better-result";
import { expect, test } from "bun:test";
import fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createCanonicalSession } from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { parseDocx } from "../docx/parser";
import { createDocx, repackDocx } from "../docx/rezip";
import {
  serializeStyle,
  serializeStylesXml,
} from "../docx/serializer/stylesSerializer";
import { parseStyles } from "../docx/styleParser";
import type { Document, Style } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";

const path = "word/styles.xml";
const xmlOf = async (bytes: ArrayBuffer) =>
  (await (await ZipArchive.read(bytes)).entry(path)?.text()) ??
  panic("Missing styles");
const fixture = async (styles: string) => {
  const bytes = await createDocx(createEmptyDocument());
  const zip = await ZipArchive.read(bytes);
  zip.set(
    path,
    (await xmlOf(bytes)).replace("</w:styles>", styles + "</w:styles>"),
  );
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
