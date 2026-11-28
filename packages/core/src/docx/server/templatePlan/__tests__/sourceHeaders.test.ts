import { beforeAll, describe, expect, test } from "bun:test";

import { analyzeDocxBlocks } from "../blocks";
import {
  buildTemplate,
  fieldRuns,
  NS,
  p,
  r,
  readPart,
  replacePart,
  XML,
} from "./fixtures";
import {
  applyFor,
  buildSourceWith,
  issuesOf,
  pictureRun,
  PIXEL_PNG,
  planFor,
  unwrap,
  verifyFor,
} from "./planning";

const header = (inner: string): string => `${XML}<w:hdr ${NS}>${inner}</w:hdr>`;
const footer = (inner: string): string => `${XML}<w:ftr ${NS}>${inner}</w:ftr>`;

const DISCLAIMER =
  "This sample document is a starting point only and must be tailored.";

/** A source whose first section shows a first-page header (a notice, a
 *  logo, a table), a header for the other pages (a draft line and a page
 *  number) and a footer (a version line), and a comment mark in a header. */
const sourceWithHeaders = async (
  { titlePage }: { titlePage: boolean } = { titlePage: true },
): Promise<Uint8Array> =>
  await buildSourceWith({
    body: [
      p(
        r("The parties agree as follows."),
        `<w:sectPr><w:headerReference w:type="first" r:id="rId20"/><w:headerReference w:type="default" r:id="rId21"/><w:footerReference w:type="default" r:id="rId22"/>${titlePage ? "<w:titlePg/>" : ""}</w:sectPr>`,
      ),
      p(r("Each party signs below.")),
    ].join(""),
    relationships: [
      { id: "rId20", type: "header", target: "header2.xml" },
      { id: "rId21", type: "header", target: "header3.xml" },
      { id: "rId22", type: "footer", target: "footer2.xml" },
    ],
    parts: {
      "word/header2.xml": header(
        `${p(r(DISCLAIMER, "<w:b/>"))}${p(pictureRun("rId5"))}<w:tbl><w:tr><w:tc>${p(r("Letterhead cell"))}</w:tc></w:tr></w:tbl>`,
      ),
      "word/header3.xml": header(
        `${p(`<w:bookmarkStart w:id="9" w:name="top"/>${r("Draft for discussion")}<w:bookmarkEnd w:id="9"/>`, '<w:jc w:val="right"/>')}${p(`${r("Page ")}${fieldRuns("PAGE", r("2"))}`)}`,
      ),
      "word/footer2.xml": footer(p(r("Version 3, last updated in November"))),
      "word/_rels/header2.xml.rels": `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/></Relationships>`,
      "word/media/logo.png": PIXEL_PNG,
    },
  });

let template: Uint8Array;
let titledTemplate: Uint8Array;

beforeAll(async () => {
  template = await buildTemplate();
  const document = (await readPart(template, "word/document.xml")) ?? "";
  titledTemplate = await replacePart(
    template,
    "word/document.xml",
    document.replace("<w:pgSz ", "<w:titlePg/><w:pgSz "),
  );
});

describe("the source's headers and footers", () => {
  test("are left to the template's unless the plan keeps them", async () => {
    const applied = unwrap(
      await applyFor({ source: await sourceWithHeaders(), template }),
    );
    expect(applied.report).not.toHaveProperty("sourceHeaders");
    expect(await readPart(applied.docx, "word/header1.xml")).not.toContain(
      "Draft for discussion",
    );
  });

  test("go after the template's for the same pages, page numbers, pictures and tables included", async () => {
    const applied = unwrap(
      await applyFor({
        source: await sourceWithHeaders(),
        template: titledTemplate,
        extra: { sourceHeaders: "keep" },
      }),
    );
    const report = applied.report.sourceHeaders;
    expect(
      report?.kept.map(({ family, kind, created }) => [family, kind, created]),
    ).toEqual([
      ["header", "first", true],
      ["header", "default", false],
      ["footer", "default", false],
    ]);
    expect(report?.leftOut).toEqual({
      firstPageParts: 0,
      evenPageParts: 0,
      sharedParts: 0,
      unsupportedObjects: 0,
      laterSectionParts: 0,
      // The template's header numbers the other pages: the source's page
      // number is left out there, its draft line kept.
      pageNumbers: 1,
    });
    expect(report?.pageNumbersTwice).toBe(0);
    const other = (await readPart(applied.docx, "word/header1.xml")) ?? "";
    expect(other.indexOf("House letterhead")).toBeLessThan(
      other.indexOf("Draft for discussion"),
    );
    // One page number, the template's; the bookmark is the source's own.
    expect(other.match(/PAGE/gu)?.length).toBe(1);
    expect(other).not.toContain(">Page <");
    expect(other).not.toContain("bookmarkStart");
    const first = report?.kept.find(({ kind }) => kind === "first")?.part;
    const firstXml = (await readPart(applied.docx, first ?? "")) ?? "";
    expect(firstXml).toContain(DISCLAIMER);
    expect(firstXml).toContain("Letterhead cell");
    expect(firstXml).toContain("<w:drawing>");
    const relationships =
      (await readPart(
        applied.docx,
        (first ?? "").replace("word/", "word/_rels/") + ".rels",
      )) ?? "";
    expect(relationships).toContain("media/placed");
    expect((await readPart(applied.docx, "word/footer1.xml")) ?? "").toContain(
      "Version 3, last updated in November",
    );
    const types = (await readPart(applied.docx, "[Content_Types].xml")) ?? "";
    expect(types).toContain(first ?? "?");
  });

  test("a page number the template's header shows already leaves the source footer's out, and the rest stays", async () => {
    const source = await buildSourceWith({
      body: p(
        r("The parties agree as follows."),
        '<w:sectPr><w:headerReference w:type="first" r:id="rId20"/><w:footerReference w:type="default" r:id="rId22"/><w:titlePg/></w:sectPr>',
      ),
      relationships: [
        { id: "rId20", type: "header", target: "header2.xml" },
        { id: "rId22", type: "footer", target: "footer2.xml" },
      ],
      parts: {
        // The template shows no header on the first page: this one keeps
        // its number.
        "word/header2.xml": header(
          p(`${r("Cover, sheet ")}${fieldRuns("PAGE", r("1"))}`),
        ),
        "word/footer2.xml": footer(
          [
            p(
              `${r("Draft")}<w:r><w:tab/></w:r>${r("Page ")}${fieldRuns("PAGE \\* Arabic", r("2"))}${r(" of ")}${fieldRuns("NUMPAGES", r("7"))}`,
            ),
            p(`${r("Stand 03/2019 ")}${fieldRuns("PAGE", r("2"))}`),
            `<w:tbl><w:tr><w:tc>${p(`${r("Stránka ")}${fieldRuns("PAGE", r("2"))}${r(" z ")}${fieldRuns("NUMPAGES", r("28"))}`)}</w:tc></w:tr></w:tbl>`,
            `<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Page Numbers (Bottom of Page)"/></w:docPartObj></w:sdtPr><w:sdtContent>${p('<w:fldSimple w:instr=" PAGE "><w:r><w:t>2</w:t></w:r></w:fldSimple>')}</w:sdtContent></w:sdt>`,
          ].join(""),
        ),
      },
    });
    const applied = await applyFor({
      source,
      template: titledTemplate,
      extra: { sourceHeaders: "keep" },
    });
    expect(issuesOf(applied)).toEqual([]);
    const { docx, report } = unwrap(applied);
    expect(report.sourceHeaders?.leftOut.pageNumbers).toBe(1);
    expect(report.sourceHeaders?.pageNumbersTwice).toBe(0);
    const carried = (await readPart(docx, "word/footer1.xml")) ?? "";
    expect(carried).toContain("Draft");
    expect(carried).toContain("Stand 03/2019 ");
    expect(carried).not.toMatch(/PAGE|>Page <|>Stránka <| z |sdt/u);
    // The cell keeps an empty paragraph.
    expect(carried).toMatch(/<w:tc><w:p\b/u);
    const first = report.sourceHeaders?.kept.find(
      ({ kind }) => kind === "first",
    )?.part;
    expect((await readPart(docx, first ?? "")) ?? "").toContain("PAGE");
  });

  test("a floating picture of the source's header drawn over the template's logo is counted", async () => {
    const WP =
      "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    // A logo the size of the template's, at the left margin of the header.
    const inline = (cx: number, cy: number): string =>
      `<w:r><w:drawing><wp:inline xmlns:wp="${WP}"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="31" name="Logo"/></wp:inline></w:drawing></w:r>`;
    const floating = (align: "left" | "right"): string =>
      `<w:r><w:drawing><wp:anchor xmlns:wp="${WP}" behindDoc="1" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>${align}</wp:align></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>360000</wp:posOffset></wp:positionV><wp:extent cx="1600000" cy="880000"/><wp:wrapNone/><wp:docPr id="32" name="Source logo"/></wp:anchor></w:drawing></w:r>`;
    const withLogo = await replacePart(
      template,
      "word/header1.xml",
      header(p(inline(2_300_000, 250_000))),
    );
    const overlaps = async (align: "left" | "right"): Promise<number> => {
      const source = await buildSourceWith({
        body: p(
          r("The parties agree as follows."),
          '<w:sectPr><w:headerReference w:type="default" r:id="rId21"/></w:sectPr>',
        ),
        relationships: [{ id: "rId21", type: "header", target: "header3.xml" }],
        parts: { "word/header3.xml": header(p(floating(align))) },
      });
      const applied = await applyFor({
        source,
        template: withLogo,
        extra: { sourceHeaders: "keep" },
      });
      expect(issuesOf(applied)).toEqual([]);
      return unwrap(applied).report.sourceHeaders?.pictureOverlaps ?? -1;
    };
    expect(await overlaps("left")).toBe(1);
    expect(await overlaps("right")).toBe(0);
  });

  test("a first page the output does not set apart leaves the source's first-page header out, and says so", async () => {
    const applied = unwrap(
      await applyFor({
        source: await sourceWithHeaders(),
        template,
        extra: { sourceHeaders: "keep" },
      }),
    );
    expect(applied.report.sourceHeaders?.leftOut.firstPageParts).toBe(1);
    expect(
      applied.report.sourceHeaders?.kept.map(({ kind }) => kind),
    ).not.toContain("first");
  });

  test("a source without a distinct first page shows its other header there too", async () => {
    const applied = unwrap(
      await applyFor({
        source: await sourceWithHeaders({ titlePage: false }),
        template: titledTemplate,
        extra: { sourceHeaders: "keep" },
      }),
    );
    const kinds = applied.report.sourceHeaders?.kept.flatMap(
      ({ family, kind }) => (family === "header" ? [kind] : []),
    );
    expect(kinds).toEqual(["first", "default"]);
  });

  test("a carried block brings the namespaces of its part and leaves the source's styles and lists behind", async () => {
    const WP =
      "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    const source = await buildSourceWith({
      body: p(
        r("Text."),
        '<w:sectPr><w:headerReference w:type="default" r:id="rId20"/></w:sectPr>',
      ),
      relationships: [{ id: "rId20", type: "header", target: "header2.xml" }],
      parts: {
        "word/header2.xml": `${XML}<w:hdr ${NS} xmlns:wp="${WP}">${p(
          `${r("Notice")}<w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="4" name="Shape"/></wp:inline></w:drawing></w:r>`,
          '<w:pStyle w:val="SourceHeader"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>',
        )}</w:hdr>`,
      },
    });
    const applied = unwrap(
      await applyFor({
        source,
        template: titledTemplate,
        extra: { sourceHeaders: "keep" },
      }),
    );
    const part = applied.report.sourceHeaders?.kept.at(0)?.part ?? "";
    const xml = (await readPart(applied.docx, part)) ?? "";
    expect(xml).toContain(`xmlns:wp="${WP}"`);
    expect(xml).not.toContain("SourceHeader");
    expect(xml).not.toContain("numPr");
    expect(xml).toContain("Notice");
  });

  test("an output whose header lost the carried content fails verification", async () => {
    const source = await sourceWithHeaders();
    const plan = await planFor({
      source,
      template,
      extra: { sourceHeaders: "keep" },
    });
    const applied = unwrap(
      await applyFor({ source, template, extra: { sourceHeaders: "keep" } }),
    );
    const xml = (await readPart(applied.docx, "word/header1.xml")) ?? "";
    const tampered = await replacePart(
      applied.docx,
      "word/header1.xml",
      xml.replace("Draft for discussion", "Final"),
    );
    const report = await verifyFor({
      source,
      template,
      output: tampered,
      plan,
    });
    expect(report.ok).toBe(false);
    expect(report.issues.map(({ code }) => code)).toContain("header-mismatch");
    expect(issuesOf(await applyFor({ source, template }))).toEqual([]);
  });

  test("a later section's own footer goes to the output section it starts, or is counted where sections merge", async () => {
    const source = await buildSourceWith({
      body: [
        p(
          r("The parties agree as follows."),
          '<w:sectPr><w:footerReference w:type="default" r:id="rId22"/></w:sectPr>',
        ),
        p(r("Signed by the parties.")),
      ].join(""),
      relationships: [
        { id: "rId22", type: "footer", target: "footer2.xml" },
        { id: "rId23", type: "footer", target: "footer3.xml" },
      ],
      parts: {
        "word/footer2.xml": footer(p(r("Version 3"))),
        "word/footer3.xml": footer(p(r("Signature page to the agreement"))),
      },
    });
    // The body's own section names the signature-page footer.
    const withLast = await replacePart(
      source,
      "word/document.xml",
      ((await readPart(source, "word/document.xml")) ?? "").replace(
        "<w:sectPr/>",
        '<w:sectPr><w:footerReference w:type="default" r:id="rId23"/></w:sectPr>',
      ),
    );
    // The manifest says the second section shows a footer of its own.
    const manifest = unwrap(await analyzeDocxBlocks(withLast));
    expect(manifest.sections.map(({ ownHeaders }) => ownHeaders)).toEqual([
      undefined,
      true,
    ]);
    const kept = unwrap(
      await applyFor({
        source: withLast,
        template,
        items: (blocks) =>
          blocks.map(({ id, hash }, index) => ({
            kind: "source" as const,
            blockId: id,
            hash,
            ...(index === 0 ? { endsSection: {} } : {}),
          })),
        extra: { sourceHeaders: "keep" },
      }),
    );
    const later = kept.report.sourceHeaders?.kept.find(
      ({ section }) => section === 1,
    );
    expect(later).toMatchObject({ family: "footer", kind: "default" });
    const laterXml = (await readPart(kept.docx, later?.part ?? "")) ?? "";
    expect(laterXml).toContain("Signature page to the agreement");
    expect(laterXml).not.toContain("Version 3");
    const document = (await readPart(kept.docx, "word/document.xml")) ?? "";
    // The section the plan ends begins the next on a new page.
    expect(document.match(/<w:sectPr>.*?<\/w:sectPr>/gu)?.at(-1)).toContain(
      '<w:type w:val="nextPage"/>',
    );
    // Each section names one default footer.
    for (const section of document.match(/<w:sectPr>.*?<\/w:sectPr>/gu) ?? []) {
      expect(section.match(/footerReference w:type="default"/gu)?.length).toBe(
        1,
      );
    }
    const merged = unwrap(
      await applyFor({
        source: withLast,
        template,
        extra: { sourceHeaders: "keep" },
      }),
    );
    expect(merged.report.sourceHeaders?.leftOut.laterSectionParts).toBe(1);
    expect(
      merged.report.sourceHeaders?.kept.some(
        ({ section }) => section !== undefined,
      ),
    ).toBe(false);
  });
});
