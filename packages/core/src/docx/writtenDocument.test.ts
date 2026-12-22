import { Result } from "better-result";
import { expect, spyOn, test } from "bun:test";

import * as core from "@stll/docx-core";
import * as xmlReader from "@stll/docx-core/xml";
import { ZipArchive } from "@stll/docx-core/zip";

import { readDocumentSectionFacts } from "./documentSectionFacts";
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
  const numeric = spyOn(core, "assertValidOoxmlNumericIds");
  try {
    await applyUpdatesToZip(zip, new Map([[path, xml]]));
    const main = verdict.mock.calls.filter(([part]) => part === xml);
    expect(main).toHaveLength(1);
    expect(main.at(0)?.[1]?.observe).toBeDefined();
    expect(numeric.mock.calls.filter(([, part]) => part === path)).toHaveLength(
      0,
    );
  } finally {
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
