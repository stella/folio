import { expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  buildRawPackage,
  SECTION,
  WORD_STYLES,
} from "./__tests__/documentShapes";
import { FolioDocxReviewer } from "./ai-edits/headless";
import { docxBlockPages, docxBlockPagesVersion } from "./docx-block-pages";
import { DEFAULT_FIELD_CLOCK } from "./fields/fieldClock";
import { createFontsourceFaces } from "./fonts/fontsourceFaces";
import { installHeadlessMeasureProvider } from "./fonts/headlessMeasure";
import { runExclusively } from "./internal/headlessQueue";
import { getMeasureProvider } from "./layout-engine/measure/measureProvider";

const options = { fonts: { read: () => null }, clock: DEFAULT_FIELD_CLOCK };
const paragraph = (id: string, text: string, properties = "") =>
  `<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="${id}"><w:pPr>${properties}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

test("physical pages include table cells and both ends of a long paragraph", async () => {
  const input = await buildRawPackage({
    styles: WORD_STYLES,
    body:
      paragraph("10000001", "Introduction") +
      paragraph("10000002", "Terms", "<w:pageBreakBefore/>") +
      '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc>' +
      paragraph("10000003", "Inside a cell") +
      "</w:tc></w:tr></w:tbl>" +
      paragraph(
        "10000004",
        "A paragraph that crosses several pages. ".repeat(600),
      ) +
      SECTION('<w:pgNumType w:start="9"/>'),
  });
  const result = (await docxBlockPages(input, options)).unwrap();
  expect(result.engineVersion).toBe(docxBlockPagesVersion);
  expect(result.pageCount).toBeGreaterThan(2);
  expect(result.pageByBlockId).toMatchObject({
    "10000001": { first: 1, last: 1 },
    "10000002": { first: 2, last: 2 },
    "10000003": { first: 2, last: 2 },
    "10000004": { first: 2, last: result.pageCount },
  });
  expect(result.substitutions.length).toBeGreaterThan(0);
});

test("overlapping calls restore the caller's provider, including a rejected package", async () => {
  const prior = getMeasureProvider();
  const input = await buildRawPackage({
    styles: WORD_STYLES,
    body: paragraph("10000005", "Body") + SECTION(),
  });
  const [bad, good] = await Promise.all([
    docxBlockPages(new Uint8Array(), options),
    docxBlockPages(input, options),
  ]);
  expect(bad.isErr()).toBe(true);
  expect(good.unwrap().pageByBlockId["10000005"]).toEqual({
    first: 1,
    last: 1,
  });
  expect(getMeasureProvider()).toBe(prior);
});

test("paragraphs without IDs match reviewer citations across blank lines", async () => {
  const fixture = await buildRawPackage({
    styles: WORD_STYLES,
    body:
      "<w:p><w:r><w:t>Opening</w:t></w:r></w:p><w:p/>" +
      "<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Closing</w:t></w:r></w:p>" +
      SECTION(),
  });
  const archive = await ZipArchive.read(fixture);
  const part = "word/document.xml";
  const xml = await archive.entry(part)?.text();
  if (!xml) throw new Error("Missing document");
  const original = xml.replace(/\s+\w+:paraId="[^"]*"/gu, "");
  expect(original).not.toContain("paraId=");
  archive.set(part, original);
  const input = await archive.generate();
  const result = (await docxBlockPages(input, options)).unwrap();
  const reviewer = await FolioDocxReviewer.fromBuffer(input.slice().buffer, {
    author: "Reader",
  });
  const blocks = reviewer.getContent().filter((block) => block.text);
  expect(
    blocks.map((block) => [block.text, result.pageByBlockId[block.id]]),
  ).toEqual([
    ["Opening", { first: 1, last: 1 }],
    ["Closing", { first: 2, last: 2 }],
  ]);
});

test("a throwing font reader releases the queue and restores the provider", async () => {
  const prior = getMeasureProvider();
  const input = await buildRawPackage({
    styles: WORD_STYLES,
    body: paragraph("10000005", "Body") + SECTION(),
  });
  const failure = new Error("Font read failed");
  const failed = runExclusively(async () => {
    const files = {
      read: () => {
        throw failure;
      },
    };
    const { source } = createFontsourceFaces(files);
    installHeadlessMeasureProvider(source);
    source.load({ family: "Roboto", bold: false, italic: false });
  });
  const next = docxBlockPages(input, options);
  await expect(failed).rejects.toThrow(failure);
  expect((await next).unwrap().pageByBlockId["10000005"]).toEqual({
    first: 1,
    last: 1,
  });
  expect(getMeasureProvider()).toBe(prior);
});

test.each(["document.xml", "document2.xml"])(
  "reviewer and layout share missing and repeated IDs in %s",
  async (part) => {
    const fixture = await buildRawPackage({
      styles: WORD_STYLES,
      body:
        paragraph("10000001", "First") +
        paragraph("10000002", "Second") +
        '<w:tbl><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc>' +
        paragraph("10000003", "Cell") +
        paragraph("10000004", "Last") +
        "</w:tc></w:tr></w:tbl>" +
        SECTION(),
    });
    const archive = await ZipArchive.read(fixture);
    const original = "word/document.xml";
    const xml = await archive.entry(original)?.text();
    if (!xml) throw new Error("Missing document");
    archive.delete(original);
    archive.set(
      "word/" + part,
      xml
        .replace(/w14:paraId="1000000[24]"/gu, 'w14:paraId="10000001"')
        .replace(/w14:paraId="10000003"/u, ""),
    );
    if (part !== "document.xml") {
      for (const name of ["_rels/.rels", "[Content_Types].xml"]) {
        const content = await archive.entry(name)?.text();
        if (!content) throw new Error(name);
        archive.set(name, content.replaceAll(original, "word/" + part));
      }
      const rels = await archive.entry("word/_rels/document.xml.rels")?.text();
      if (rels) {
        archive.delete("word/_rels/document.xml.rels");
        archive.set("word/_rels/" + part + ".rels", rels);
      }
    }
    const input = await archive.generate();
    const reviewer = await FolioDocxReviewer.fromBuffer(input.slice().buffer);
    const blocks = reviewer.getContent().filter((block) => block.text);
    expect(blocks.map((block) => block.text)).toEqual([
      "First",
      "Second",
      "Cell",
      "Last",
    ]);
    const result = (await docxBlockPages(input, options)).unwrap();
    expect(Object.keys(result.pageByBlockId).sort()).toEqual(
      blocks.map((block) => block.id).sort(),
    );
  },
);

test("a split table cell reports only the pages that show each paragraph", async () => {
  const numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr>';
  const input = await buildRawPackage({
    parts: [
      {
        path: "word/numbering.xml",
        relationshipId: "rIdList",
        relationshipType: "numbering",
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
        body: '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="5"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="5"><w:abstractNumId w:val="5"/></w:num></w:numbering>',
      },
    ],
    styles: WORD_STYLES,
    body:
      '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc>' +
      paragraph("10000006", "First line", numbered) +
      paragraph("10000007", "Middle of a long cell. ".repeat(1200)) +
      paragraph("10000008", "Last line", numbered) +
      "</w:tc></w:tr></w:tbl>" +
      SECTION(),
  });
  const result = (await docxBlockPages(input, options)).unwrap();
  expect(result.pageCount).toBeGreaterThan(2);
  expect(result.pageByBlockId).toMatchObject({
    "10000006": { first: 1, last: 1 },
    "10000007": { first: 1, last: result.pageCount },
    "10000008": { first: result.pageCount, last: result.pageCount },
  });
});

function groupedBox({
  transform,
  extent,
  content,
}: {
  transform: string;
  extent: string;
  content: string;
}) {
  return `<w:r><w:drawing>
    <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" layoutInCell="1" allowOverlap="1">
      <wp:simplePos x="0" y="0"/>
      <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
      <wp:extent ${extent}/><wp:wrapNone/><wp:docPr id="7" name="Group"/>
      <a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
          <wpg:wgp xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
            <wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>
              <a:off x="0" y="0"/><a:ext ${extent}/>
              <a:chOff x="0" y="0"/><a:chExt ${extent}/>
            </a:xfrm></wpg:grpSpPr>
            <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
              <wps:cNvPr id="20" name="Box"/><wps:cNvSpPr txBox="1"/>
              <wps:spPr><a:xfrm ${transform}><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              </wps:spPr>
              <wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/>
            </wps:wsp>
          </wpg:wgp>
        </a:graphicData>
      </a:graphic>
    </wp:anchor></w:drawing></w:r>`;
}

test.each(['rot="5400000"', 'flipH="1"'])(
  "a grouped text box follows its slice of a split row (%s)",
  async (transform) => {
    const box = groupedBox({
      transform,
      extent: 'cx="1828800" cy="914400"',
      content: paragraph("10000003", "Inside box"),
    });
    const input = await buildRawPackage({
      styles: WORD_STYLES,
      body:
        '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc>' +
        paragraph("10000001", "Filler words here. ".repeat(700)) +
        paragraph("10000002", "Host").replace("<w:r>", box + "<w:r>") +
        "</w:tc></w:tr></w:tbl>" +
        SECTION(),
    });
    const result = (await docxBlockPages(input, options)).unwrap();
    expect(result.pageCount).toBeGreaterThan(2);
    expect(result.pageByBlockId["10000003"]).toEqual({
      first: result.pageCount,
      last: result.pageCount,
    });
  },
);

test("a quarter turn keeps both text box paragraphs on page two of a split row", async () => {
  const box = groupedBox({
    transform: 'rot="5400000"',
    extent: 'cx="3657600" cy="1828800"',
    content: paragraph("10000003", "A") + paragraph("10000004", "B"),
  });
  const input = await buildRawPackage({
    styles: WORD_STYLES,
    body:
      '<w:tbl><w:tblPr><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc>' +
      paragraph("10000001", "Filler words here. ".repeat(380)) +
      paragraph("10000002", "Host").replace("<w:r>", box + "<w:r>") +
      paragraph("10000005", "After. ".repeat(500)) +
      "</w:tc></w:tr></w:tbl>" +
      SECTION(),
  });
  const result = (await docxBlockPages(input, options)).unwrap();
  expect(result.pageCount).toBeGreaterThan(2);
  expect(result.pageByBlockId).toMatchObject({
    "10000003": { first: 2, last: 2 },
    "10000004": { first: 2, last: 2 },
  });
});

test("an anchored cell reports each paragraph on its physical sheet", async () => {
  const input = await buildRawPackage({
    styles: WORD_STYLES,
    body:
      '<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="page" w:tblpY="1800"/><w:tblW w:w="9360" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr><w:tc>' +
      paragraph("10000006", "First line") +
      paragraph("10000007", "Middle of a long cell. ".repeat(1200)) +
      paragraph("10000008", "Last line") +
      "</w:tc></w:tr></w:tbl>" +
      SECTION(),
  });
  const result = (await docxBlockPages(input, options)).unwrap();
  expect(result.pageCount).toBeGreaterThan(2);
  expect(result.pageByBlockId).toMatchObject({
    "10000006": { first: 1, last: 1 },
    "10000007": { first: 1, last: result.pageCount },
    "10000008": { first: result.pageCount, last: result.pageCount },
  });
});
