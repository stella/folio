import { beforeAll, describe, expect, test } from "bun:test";

import { buildTemplate, p, r, readPart, replacePart } from "./fixtures";
import { applyFor, buildSourceWith, issuesOf, unwrap } from "./planning";

const TEMPLATE_LINK_STYLE =
  '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>';

/** The source's link style under a localised id, with a font of its own. */
const SOURCE_STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="character" w:styleId="Hypertextovodkaz"><w:name w:val="Hyperlink"/><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:color w:val="0000FF" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr></w:style>';

const linked = async (withLink: boolean): Promise<Uint8Array> =>
  await buildSourceWith({
    body: p(
      withLink
        ? `${r("See ")}<w:hyperlink r:id="rId5"><w:r><w:rPr><w:rStyle w:val="Hypertextovodkaz"/></w:rPr><w:t>the register</w:t></w:r></w:hyperlink>${r(".")}`
        : r("See the register."),
    ),
    relationships: [
      {
        id: "rId5",
        type: "hyperlink",
        target: "https://example.org/register",
        external: true,
      },
    ],
    styles: SOURCE_STYLES,
  });

let template: Uint8Array;
let templateStyles: string;

beforeAll(async () => {
  const built = await buildTemplate();
  const styles = (await readPart(built, "word/styles.xml")) ?? "";
  expect(styles).toContain(TEMPLATE_LINK_STYLE);
  templateStyles = styles.replace(TEMPLATE_LINK_STYLE, "");
  template = await replacePart(built, "word/styles.xml", templateStyles);
});

describe("links on a template without a Hyperlink style", () => {
  test("take a Hyperlink style with the source's link look", async () => {
    const applied = await applyFor({ source: await linked(true), template });
    expect(issuesOf(applied)).toEqual([]);
    const { docx } = unwrap(applied);
    const styles = (await readPart(docx, "word/styles.xml")) ?? "";
    expect(styles).toContain(
      '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0000FF" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr></w:style>',
    );
    // The look only: the template sets the font.
    expect(styles).not.toContain("Courier New");
    const document = (await readPart(docx, "word/document.xml")) ?? "";
    expect(document).toMatch(
      /<w:hyperlink r:id="rId\d+" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"\/><\/w:rPr><w:t xml:space="preserve">the register<\/w:t><\/w:r><\/w:hyperlink>/u,
    );
  });

  test("leave the template's styles alone where no link is written", async () => {
    const { docx } = unwrap(
      await applyFor({ source: await linked(false), template }),
    );
    expect(await readPart(docx, "word/styles.xml")).toBe(templateStyles);
  });
});
