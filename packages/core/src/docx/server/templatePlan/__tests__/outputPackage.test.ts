/** What kind of package the output is, and what it says about itself. */
import { describe, expect, test } from "bun:test";

import { parseCoreProperties } from "../../../corePropertiesParser";
import {
  buildMinimalDocx,
  buildSource,
  buildTemplate,
  type FixtureParts,
  p,
  r,
  readPart,
  replacePart,
  XML,
} from "./fixtures";
import { applyFor, unwrap } from "./planning";

const TYPES = "[Content_Types].xml";
const WORD = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const DOCUMENT = `${WORD}.document.main+xml`;
const TEMPLATE = `${WORD}.template.main+xml`;
const MACRO_DOCUMENT = "application/vnd.ms-word.document.macroEnabled.main+xml";
const MACRO_TEMPLATE =
  "application/vnd.ms-word.template.macroEnabledTemplate.main+xml";

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const CORE =
  "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const EXTENDED =
  "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
const DC = "http://purl.org/dc/elements/1.1/";

const coreXml = (title: string, creator: string): string =>
  `<cp:coreProperties xmlns:cp="${CORE}" xmlns:dc="${DC}"><dc:title>${title}</dc:title><dc:creator>${creator}</dc:creator></cp:coreProperties>`;

const extendedXml = (company: string, version = "16.0000"): string =>
  `<Properties xmlns="${EXTENDED}"><Company>${company}</Company><AppVersion>${version}</AppVersion></Properties>`;

type PropertiesParts = { core?: string; extended?: string };

/** Package parts that state `core` and `extended` at paths of their own. */
const propertiesParts = (
  directory: string,
  { core, extended }: PropertiesParts,
): FixtureParts => ({
  "_rels/.rels": `${XML}<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>${core === undefined ? "" : `<Relationship Id="rId2" Type="${REL}/metadata/core-properties" Target="${directory}/core.xml"/>`}${extended === undefined ? "" : `<Relationship Id="rId3" Type="${R}/extended-properties" Target="${directory}/app.xml"/>`}</Relationships>`,
  ...(core === undefined ? {} : { [`${directory}/core.xml`]: core }),
  ...(extended === undefined ? {} : { [`${directory}/app.xml`]: extended }),
});

const withParts = async (
  docx: Uint8Array,
  parts: FixtureParts,
): Promise<Uint8Array> => {
  let out = docx;
  for (const [path, content] of Object.entries(parts)) {
    if (typeof content === "string") {
      out = await replacePart(out, path, content);
    }
  }
  return out;
};

const SOURCE_BODY = p(r("The whole text."));

const apply = async (
  source: Uint8Array,
  template: Uint8Array,
): Promise<Uint8Array> => unwrap(await applyFor({ source, template })).docx;

describe("the output package type", () => {
  test.each([
    { template: TEMPLATE, output: DOCUMENT },
    { template: MACRO_TEMPLATE, output: MACRO_DOCUMENT },
    { template: DOCUMENT, output: DOCUMENT },
    { template: MACRO_DOCUMENT, output: MACRO_DOCUMENT },
  ])("$template becomes $output", async ({ template, output }) => {
    const base = await buildTemplate();
    const types = (await readPart(base, TYPES)) ?? "";
    const docx = await apply(
      await buildMinimalDocx(SOURCE_BODY),
      await replacePart(base, TYPES, types.replace(DOCUMENT, template)),
    );

    const written = (await readPart(docx, TYPES)) ?? "";
    expect(written.split(output)).toHaveLength(2);
    expect(written).toContain(`PartName="/word/document.xml"`);
    expect(written).not.toContain(".template");
    // Every other part keeps its entry.
    for (const part of types.matchAll(/PartName="[^"]+"/gu)) {
      expect(written).toContain(part[0]);
    }
  });

  test("a template that gains parts is still a document", async () => {
    const base = await buildTemplate({ withoutFootnotes: true });
    const types = (await readPart(base, TYPES)) ?? "";
    const docx = await apply(
      await buildSource(),
      await replacePart(base, TYPES, types.replace(DOCUMENT, TEMPLATE)),
    );

    const written = (await readPart(docx, TYPES)) ?? "";
    expect(written).toContain(`PartName="/word/footnotes.xml"`);
    expect(written).toContain(DOCUMENT);
    expect(written).not.toContain(TEMPLATE);
  });

  test("a template type the registry gives by extension is replaced for the main part alone", async () => {
    const base = await buildTemplate();
    const types = ((await readPart(base, TYPES)) ?? "")
      .replace(/<Override PartName="\/word\/document\.xml"[^>]*>/u, "")
      .replace('ContentType="application/xml"', `ContentType="${TEMPLATE}"`);
    const docx = await apply(
      await buildMinimalDocx(SOURCE_BODY),
      await replacePart(base, TYPES, types),
    );

    expect(await readPart(docx, TYPES)).toContain(
      `<Override PartName="/word/document.xml" ContentType="${DOCUMENT}"/>`,
    );
  });
});

describe("the output document properties", () => {
  const HOUSE_COMPANY = `<Company xmlns="${EXTENDED}">Template company</Company>`;

  const houseTemplate = async (): Promise<Uint8Array> =>
    await withParts(
      await buildTemplate(),
      propertiesParts("docProps", {
        core: coreXml("House memo", "Template author"),
        extended: extendedXml("Template company"),
      }),
    );

  test("the source's properties replace the template's", async () => {
    const source = await buildMinimalDocx(
      SOURCE_BODY,
      propertiesParts("props", {
        core: coreXml("Yearly report", "Report author"),
        extended: extendedXml("Report company", "16.0.1"),
      }),
    );
    const docx = await apply(source, await houseTemplate());

    expect(
      parseCoreProperties(await readPart(docx, "docProps/core.xml")),
    ).toEqual({
      title: "Yearly report",
      creator: "Report author",
    });
    // The letterhead can show the company, so the template's stays.
    expect(await readPart(docx, "docProps/app.xml")).toBe(
      `${XML}<Properties xmlns="${EXTENDED}"><AppVersion>16.0000</AppVersion>${HOUSE_COMPANY}</Properties>`,
    );
    expect(await readPart(docx, "props/core.xml")).toBeNull();
  });

  test("a template that states no company leaves the source's", async () => {
    const template = await withParts(
      await buildTemplate(),
      propertiesParts("docProps", { extended: extendedXml("") }),
    );
    const source = await buildMinimalDocx(
      SOURCE_BODY,
      propertiesParts("docProps", { extended: extendedXml("Report company") }),
    );

    expect(
      await readPart(await apply(source, template), "docProps/app.xml"),
    ).toBe(`${XML}${extendedXml("Report company")}`);
  });

  test("a part named in another case or with escapes is found", async () => {
    const template = await houseTemplate();
    const relationships = (await readPart(template, "_rels/.rels")) ?? "";
    const docx = await apply(
      await buildMinimalDocx(SOURCE_BODY),
      await replacePart(
        template,
        "_rels/.rels",
        relationships
          .replace("docProps/core.xml", "docProps/Core.xml")
          .replace("docProps/app.xml", "docProps/%61pp.xml"),
      ),
    );

    expect(await readPart(docx, "docProps/core.xml")).not.toContain("House");
    expect(await readPart(docx, "docProps/app.xml")).not.toContain("16.0000");
  });

  test.each([TYPES, "_rels/.rels", "word/document.xml", "word/settings.xml"])(
    "a properties relationship to %s leaves that part alone",
    async (target) => {
      const base = await buildTemplate();
      const named = await replacePart(
        base,
        "_rels/.rels",
        ((await readPart(base, "_rels/.rels")) ?? "").replace(
          "</Relationships>",
          `<Relationship Id="rId2" Type="${REL}/metadata/core-properties" Target="${target}"/></Relationships>`,
        ),
      );
      const source = await buildMinimalDocx(SOURCE_BODY);
      const docx = await apply(source, named);

      expect(await readPart(docx, target)).toBe(
        target === "_rels/.rels"
          ? await readPart(named, target)
          : await readPart(await apply(source, base), target),
      );
    },
  );

  test.each([
    { name: "states none", parts: {} },
    {
      name: "states unreadable ones",
      parts: propertiesParts("docProps", {
        core: "<cp:coreProperties",
        extended: "<Other/>",
      }),
    },
  ])("a source that $name leaves them empty", async ({ parts }) => {
    const docx = await apply(
      await buildMinimalDocx(SOURCE_BODY, parts),
      await houseTemplate(),
    );

    expect(await readPart(docx, "docProps/core.xml")).toBe(
      `${XML}<coreProperties xmlns="${CORE}"/>`,
    );
    expect(await readPart(docx, "docProps/app.xml")).toBe(
      `${XML}<Properties xmlns="${EXTENDED}">${HOUSE_COMPANY}</Properties>`,
    );
  });

  test("a template without properties parts gets none", async () => {
    const source = await buildMinimalDocx(
      SOURCE_BODY,
      propertiesParts("docProps", { core: coreXml("Report", "Author") }),
    );
    const docx = await apply(source, await buildTemplate());

    expect(await readPart(docx, "docProps/core.xml")).toBeNull();
  });
});
