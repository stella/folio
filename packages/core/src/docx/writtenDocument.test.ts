import { Result } from "better-result";
import { expect, spyOn, test } from "bun:test";

import * as core from "@stll/docx-core";
import * as xmlReader from "@stll/docx-core/xml";
import { ZipArchive } from "@stll/docx-core/zip";

import { encodeUtf8 } from "../utils/textEncoding";
import { readDocumentSectionFacts } from "./documentSectionFacts";
import { planParaIdsReading } from "./ensureParaIds";
import { applyUpdatesToZip, createEmptyDocx } from "./rezip";
import { scanWrittenDocument } from "./writtenDocument";

const path = "word/document.xml";
const wordprocessing =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const relationships =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

test("the written main part uses one verdict and no separate numeric scan", async () => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const xml = `<q:document xmlns:q="${wordprocessing}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><q:body><q:p w14:paraId="11111111" w14:textId="22222222"><q:r><q:t>A shared scan</q:t></q:r></q:p></q:body></q:document>`;
  const verdict = spyOn(xmlReader, "wellFormedXmlIssues");
  const spelling = spyOn(xmlReader, "scanStreamingXmlElements");
  const numeric = spyOn(core, "assertValidOoxmlNumericIds");
  try {
    await applyUpdatesToZip(zip, new Map([[path, xml]]));
    const main = verdict.mock.calls.filter(([part]) => part === xml);
    expect(main).toHaveLength(1);
    expect(spelling.mock.calls.filter(([part]) => part === xml)).toHaveLength(
      0,
    );
    expect(main.at(0)?.[1]?.observe).toBeDefined();
    expect(numeric.mock.calls.filter(([, part]) => part === path)).toHaveLength(
      0,
    );
  } finally {
    spelling.mockRestore();
    numeric.mockRestore();
    verdict.mockRestore();
  }
});

test("written facts agree with the independent checks across namespaces and tracked revisions", () => {
  for (const [w, r] of [
    [wordprocessing, relationships],
    [
      "http://purl.oclc.org/ooxml/wordprocessingml/main",
      "http://purl.oclc.org/ooxml/officeDocument/relationships",
    ],
  ] as const) {
    for (const id of ["0", "-1", "2147483648", "&#49;", "invalid"]) {
      for (const body of [
        '<q:ins q:id="' + id + '"/>',
        '<q:numId q:val="' + id + '"/>',
        '<d:docPr xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" id="' +
          id +
          '"/>',
        '<q:ins xmlns:q="urn:other" q:id="' + id + '"/>',
        '<q:sectPrChange q:id="' +
          id +
          '"><q:sectPr><q:headerReference link:id="prior"/></q:sectPr></q:sectPrChange>',
      ]) {
        const xml = `<q:document xmlns:q="${w}" xmlns:link="${r}"><q:body>${body}<q:sectPr><q:headerReference link:id="&#65;"/><q:footerReference link:id="B"/></q:sectPr></q:body></q:document>`;
        const scan = scanWrittenDocument(xml);
        expect(scan.issues).toEqual([]);
        expect(scan.sectionFacts()).toEqual(readDocumentSectionFacts(xml));
        expect(scan.sectionFacts().sectionCount).toBe(1);
        expect(
          scan.sectionFacts().headerFooterReferences.map((x) => x.rId),
        ).toEqual(body.includes("prior") ? ["B", "A", "prior"] : ["B", "A"]);
        expect(scan.validIds).toBe(
          Result.try(() => core.assertValidOoxmlNumericIds(xml, path)).isOk(),
        );
      }
    }
  }
});

for (const child of ["<:a/>", '<w:p :b="1"/>']) {
  test(`an unreadable spelling in ${child} leaves the written XML unchanged`, async () => {
    const xml = `<w:document xmlns:w="${wordprocessing}"><w:body>${child}<w:p/></w:body></w:document>`;
    const zip = await ZipArchive.read(await createEmptyDocx());
    const saved = await applyUpdatesToZip(zip, new Map([[path, xml]]));
    const part = (await ZipArchive.read(saved)).entry(path);
    expect(await part?.bytes()).toEqual(encodeUtf8(xml));
    const scan = scanWrittenDocument(xml);
    expect(scan.issues).toEqual([]);
    expect(scan.spelling).toBeUndefined();
  });
}

test("a second bound document root is an issue before spelling is collected", () => {
  const root = `<w:document xmlns:w="${wordprocessing}"><w:body/></w:document>`;
  const scan = scanWrittenDocument(root + root);
  expect(scan.issues).toEqual(["more than one root element"]);
  expect(scan.spelling).toBeUndefined();
});

test("partial scans keep issue order and leave numeric checks to the package", () => {
  for (const xml of [
    "<x:a><y:b/></x:a><c/>",
    '<r a="1" a="2"/>',
    "<r>&nbsp;</r>",
    "<r><x/></broken>",
    '<r xmlns:a="urn:a" xmlns:b="urn:a" a:t="1" b:t="2"/>',
  ]) {
    const scan = scanWrittenDocument(xml);
    expect(scan.issues).toEqual(
      xmlReader.wellFormedXmlIssues(xml, {
        namespaces: "require-bound-prefixes",
      }),
    );
    expect(scan.validIds).toBe(false);
    const old = Result.try(() => readDocumentSectionFacts(xml));
    if (old.isOk()) expect(scan.sectionFacts()).toEqual(old.value);
    else expect(() => scan.sectionFacts()).toThrow();
  }
});

test("paragraph planning rereads rewritten, expanded and malformed parts", async () => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const body = (content: string) =>
    `<q:document xmlns:q="${wordprocessing}"><q:body>${content}</q:body></q:document>`;
  const paragraph = body("<q:p/>");
  const cell = body("<q:tbl><q:tr><q:tc/></q:tr></q:tbl>");
  const malformed = body("<q:p></bad>");
  const scan = spyOn(xmlReader, "scanStreamingXmlElements");
  try {
    for (const [original, written, expected] of [
      [paragraph, body("<q:p></q:p>"), body("<q:p></q:p>")],
      [cell, cell, cell.replace("<q:tc/>", "<q:tc><q:p/></q:tc>")],
      [malformed, malformed, malformed],
    ] as const) {
      scan.mockClear();
      const plan = planParaIdsReading({
        entries: zip.paths(),
        written: scanWrittenDocument(original).spelling,
        read: async (name) =>
          name === path ? written : ((await zip.entry(name)?.text()) ?? null),
      });
      if (original === malformed)
        await expect(plan).rejects.toThrow("Malformed XML");
      else await plan;
      expect(
        scan.mock.calls.filter(([part]) => part === expected),
      ).toHaveLength(1);
    }
  } finally {
    scan.mockRestore();
  }
});
