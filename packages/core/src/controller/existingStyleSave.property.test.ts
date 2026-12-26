import { panic } from "better-result";
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createCanonicalSession } from "../canonical/canonicalSession";
import { serializeCanonicalSave } from "../docx/canonicalSave";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import type { Document, Style } from "../types/document";
import { FOLIO_DOCX_SERIALIZATION_MODE } from "../types/docxSerialization";
import { createEmptyDocument } from "../utils/createDocument";

const IDS = ["Alpha", "Beta", "Gamma", "Delta"] as const;
const STYLES = "word/styles.xml";
const xmlOf = async (zip: ZipArchive) =>
  (await zip.entry(STYLES)?.text()) ?? panic("Missing styles");
const read = (bytes: ArrayBuffer) => parseDocx(bytes, { preloadFonts: false });
const fixture = async () => {
  const zip = await ZipArchive.read(await createDocx(createEmptyDocument()));
  const xml = await xmlOf(zip);
  const added = IDS.map(
    (id) =>
      `<!--${id}--><w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/></w:style>\n`,
  ).join("");
  zip.set(
    STYLES,
    xml
      .replace("</w:styles>", added + "</w:styles>")
      .replace("<w:style ", '<w:latentStyles w:count="1"/><w:style '),
  );
  return (await zip.generate({ compression: "store" })).buffer;
};

const styleOf = (doc: Document, id: string) =>
  doc.package.styles?.styles.find(({ styleId }) => styleId === id) ??
  panic("Missing style", { id });

const fields = ["name", "rPr", "pPr", "basedOn"] as const;
const changes = fc.uniqueArray(
  fc.record({
    id: fc.constantFrom(...IDS),
    field: fc.constantFrom(...fields),
  }),
  { selector: (change) => change.id, maxLength: IDS.length },
);

const edit = (style: Style, field: (typeof fields)[number]) => {
  switch (field) {
    case "name":
      style.name = "Changed & renamed";
      break;
    case "rPr":
      style.rPr = { bold: true };
      break;
    case "pPr":
      style.pPr = { keepNext: true };
      break;
    case "basedOn":
      style.basedOn = "Normal";
      break;
    default:
      field satisfies never;
  }
};

const saveModes = async (doc: Document) => {
  const session = createCanonicalSession(doc).unwrap();
  const saved = [await createDocx(doc)];
  for (const mode of Object.values(FOLIO_DOCX_SERIALIZATION_MODE)) {
    const result = await serializeCanonicalSave({
      snapshot: session.captureSaveSnapshot(),
      options: { mode },
    });
    saved.push(result.buffer);
  }
  return saved;
};

test(
  "style edits change only the selected source definitions",
  async () => {
    const bytes = await fixture();
    const original = await xmlOf(await ZipArchive.read(bytes));
    await assertProperty(
      fc.property(changes, async (edits) => {
        const untouched = (xml: string) => {
          for (const { id } of edits)
            xml = xml.replace(
              new RegExp(
                `<w:style\\b[^>]*w:styleId="${id}"[^>]*>[\\s\\S]*?</w:style>`,
                "u",
              ),
              "",
            );
          return xml;
        };
        const parsed = await read(bytes);
        for (const { id, field } of edits) edit(styleOf(parsed, id), field);
        for (const model of [parsed, structuredClone(parsed)]) {
          for (const saved of await saveModes(model)) {
            expect(untouched(await xmlOf(await ZipArchive.read(saved)))).toBe(
              untouched(original),
            );
            const reopened = await read(saved);
            for (const { id, field } of edits) {
              const before = styleOf(parsed, id);
              expect(styleOf(reopened, id)).toMatchObject({
                [field]: before[field],
              });
            }
          }
        }
      }),
      {
        numRuns: 25,
        id: "style edits change only the selected source definitions",
      },
    );
  },
  propertyTestTimeout(30_000),
);

test("partial models keep omitted styles and defaults, canonical saves remove them", async () => {
  const bytes = await fixture();
  const original = await xmlOf(await ZipArchive.read(bytes));
  const parsed = await read(bytes);
  const styles = parsed.package.styles ?? panic("Missing styles");
  expect(styles.docDefaults).toBeDefined();
  expect(styles.latentStyles).toBeDefined();
  parsed.package.styles = {
    styles: styles.styles.filter((style) => style.styleId !== "Alpha"),
  };
  for (const model of [parsed, structuredClone(parsed)]) {
    const [partial, ...canonical] = await saveModes(model);
    if (!partial) return panic("Missing model save");
    expect(await xmlOf(await ZipArchive.read(partial))).toBe(original);
    for (const saved of canonical) {
      const xml = await xmlOf(await ZipArchive.read(saved));
      expect(xml).not.toContain('w:styleId="Alpha"');
      expect(xml).not.toContain("<w:docDefaults");
      expect(xml).not.toContain("<w:latentStyles");
    }
  }
});
