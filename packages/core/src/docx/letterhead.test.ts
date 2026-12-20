import { Result } from "better-result";
import { describe, expect, test } from "bun:test";

import { readDocxZip, ZipArchive } from "@stll/docx-core/zip";

import { readContentTypes } from "./contentTypeRegistry";
import { applyLetterhead, LETTERHEAD_ERROR_CODES } from "./letterhead";
import { parseRelationships } from "./relsParser";
import { parseSettings } from "./settingsParser";
import {
  getChildElements,
  getLocalName,
  getNamespaceUri,
  parseXmlDocument,
} from "./xmlParser";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
const HEADER_REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
const FOOTER_REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";
const IMAGE_REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const STYLES_REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
const SETTINGS_REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";

const PNG_BYTES = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
]);

const buildDocx = async (entries: Record<string, string | Uint8Array>) => {
  const zip = new ZipArchive();
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELS_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  for (const [path, data] of Object.entries(entries)) {
    zip.set(path, data);
  }
  return await zip.generate();
};

const makePlainDocument = async ({
  bodyXml = `<w:p><w:pPr><w:pStyle w:val="BodyText"/></w:pPr><w:r><w:t>Contract body</w:t></w:r></w:p>`,
  sectPrXml = `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`,
  extraRels = "",
  extraParts = {},
}: {
  bodyXml?: string;
  sectPrXml?: string;
  extraRels?: string;
  extraParts?: Record<string, string | Uint8Array>;
} = {}) =>
  await buildDocx({
    "word/document.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${bodyXml}${sectPrXml}</w:body></w:document>`,
    "word/_rels/document.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELS_NS}"><Relationship Id="rIdStyles" Type="${STYLES_REL}" Target="styles.xml"/><Relationship Id="rIdSettings" Type="${SETTINGS_REL}" Target="settings.xml"/>${extraRels}</Relationships>`,
    "word/styles.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/><w:rPr><w:sz w:val="22"/></w:rPr></w:style></w:styles>`,
    "word/settings.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W_NS}"></w:settings>`,
    ...extraParts,
  });

const makeLetterhead = async ({
  includeFirst = true,
  includeEven = false,
  includeFooter = true,
  linkedImage = false,
}: {
  includeFirst?: boolean;
  includeEven?: boolean;
  includeFooter?: boolean;
  linkedImage?: boolean;
} = {}) => {
  const refs = [
    `<w:headerReference w:type="default" r:id="rIdH1"/>`,
    ...(includeFirst
      ? [`<w:headerReference w:type="first" r:id="rIdH2"/>`]
      : []),
    ...(includeEven ? [`<w:headerReference w:type="even" r:id="rIdH3"/>`] : []),
    includeFooter ? `<w:footerReference w:type="default" r:id="rIdF1"/>` : "",
  ].join("");
  const rels = [
    `<Relationship Id="rIdStyles" Type="${STYLES_REL}" Target="styles.xml"/>`,
    `<Relationship Id="rIdSettings" Type="${SETTINGS_REL}" Target="settings.xml"/>`,
    `<Relationship Id="rIdH1" Type="${HEADER_REL}" Target="header1.xml"/>`,
    ...(includeFirst
      ? [`<Relationship Id="rIdH2" Type="${HEADER_REL}" Target="header2.xml"/>`]
      : []),
    ...(includeEven
      ? [`<Relationship Id="rIdH3" Type="${HEADER_REL}" Target="header3.xml"/>`]
      : []),
    `<Relationship Id="rIdF1" Type="${FOOTER_REL}" Target="footer1.xml"/>`,
  ].join("");
  const header1Rels = linkedImage
    ? `<Relationship Id="rIdImg1" Type="${IMAGE_REL}" Target="https://example.test/logo.png" TargetMode="External"/>`
    : `<Relationship Id="rIdImg1" Type="${IMAGE_REL}" Target="media/image1.png"/>`;

  return await buildDocx({
    "[Content_Types].xml": `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Default Extension="png" ContentType="image/png"/></Types>`,
    "word/document.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body><w:p/><w:sectPr>${refs}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2160" w:right="1134" w:bottom="1700" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/>${includeFirst ? "<w:titlePg/>" : ""}</w:sectPr></w:body></w:document>`,
    "word/_rels/document.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELS_NS}">${rels}</Relationships>`,
    "word/header1.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:p><w:pPr><w:pStyle w:val="LetterheadHeader"/></w:pPr><w:r><w:t>Acme Legal LLP</w:t></w:r></w:p></w:hdr>`,
    "word/_rels/header1.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELS_NS}">${header1Rels}</Relationships>`,
    ...(includeFirst
      ? {
          "word/header2.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${W_NS}"><w:p><w:r><w:t>First Page Banner</w:t></w:r></w:p></w:hdr>`,
        }
      : {}),
    ...(includeEven
      ? {
          "word/header3.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${W_NS}"><w:p><w:r><w:t>Even Page Header</w:t></w:r></w:p></w:hdr>`,
        }
      : {}),
    "word/footer1.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="${W_NS}"><w:p><w:r><w:t>Confidential</w:t></w:r></w:p></w:ftr>`,
    ...(linkedImage ? {} : { "word/media/image1.png": PNG_BYTES }),
    "word/styles.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/><w:rPr><w:sz w:val="36"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="LetterheadHeader"><w:name w:val="Letterhead Header"/><w:rPr><w:b/></w:rPr></w:style></w:styles>`,
    "word/settings.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W_NS}">${includeEven ? "<w:evenAndOddHeaders/>" : ""}</w:settings>`,
  });
};

describe("applyLetterhead", () => {
  test("copies headers, footers, media, page setup, and missing header styles without altering body styles", async () => {
    const doc = await makePlainDocument();
    const lh = await makeLetterhead({ includeFirst: true });

    const applied = await applyLetterhead({ document: doc, letterhead: lh });
    expect(Result.isOk(applied)).toBe(true);
    if (Result.isError(applied)) return;

    expect(applied.value.applied).toBe(true);
    expect(applied.value.copiedParts).toEqual({
      headers: 2,
      footers: 1,
      media: 1,
    });

    const outZip = await readDocxZip(applied.value.docx);
    const outDocXml = await outZip.entry("word/document.xml")?.text();
    expect(outDocXml).toContain("Contract body");
    expect(outDocXml).toContain('<w:headerReference w:type="default"');
    expect(outDocXml).toContain('<w:headerReference w:type="first"');
    expect(outDocXml).toContain('<w:footerReference w:type="default"');
    expect(outDocXml).toContain('w:top="2160"');
    expect(outDocXml).toContain("<w:titlePg/>");

    const outStylesXml = await outZip.entry("word/styles.xml")?.text();
    expect(outStylesXml).toContain('w:styleId="LetterheadHeader"');
    // BodyText keeps the target's sz="22", not the letterhead's sz="36"
    expect(outStylesXml).toContain('w:sz w:val="22"');
    expect(outStylesXml).not.toContain('w:sz w:val="36"');

    const outContentTypes = await outZip.entry("[Content_Types].xml")?.text();
    expect(
      readContentTypes(outContentTypes ?? "").contentTypeOf(
        "word/media/letterhead_1.png",
      ),
    ).toBe("image/png");
    expect(outContentTypes).toContain("wordprocessingml.header+xml");
    expect(outContentTypes).toContain("wordprocessingml.footer+xml");

    const copiedMedia = await outZip
      .entry("word/media/letterhead_1.png")
      ?.bytes();
    expect(copiedMedia).toEqual(PNG_BYTES);
  });

  const generatedFooter = () =>
    makePlainDocument({
      sectPrXml:
        '<w:sectPr><w:footerReference w:type="default" r:id="rIdPage"/></w:sectPr>',
      extraRels: `<Relationship Id="rIdPage" Type="${FOOTER_REL}" Target="footer1.xml"/>`,
      extraParts: {
        "word/footer1.xml": `<w:ftr xmlns:w="${W_NS}"><w:p><w:fldSimple w:instr="PAGE"/></w:p></w:ftr>`,
      },
    });

  for (const includeFirst of [false, true]) {
    for (const includeEven of [false, true]) {
      test(`generated numbering follows active page kinds (first ${includeFirst}, even ${includeEven})`, async () => {
        const document = await generatedFooter();
        const letterhead = await makeLetterhead({
          includeFirst,
          includeEven,
          includeFooter: false,
        });
        const applied = await applyLetterhead({
          document,
          letterhead,
          ifDocumentHasHeaders: "generated-footer",
        });
        if (applied.isErr()) throw applied.error;
        expect(applied.value.applied).toBe(true);
        expect(applied.value.copiedParts.footers).toBe(0);
        const zip = await readDocxZip(applied.value.docx);
        const xml = await zip.entry("word/document.xml")?.text();
        expect(xml).toContain(
          '<w:footerReference w:type="default" r:id="rIdPage"/>',
        );
        expect(
          xml?.includes('<w:footerReference w:type="first" r:id="rIdPage"/>'),
        ).toBe(includeFirst);
        expect(
          xml?.includes('<w:footerReference w:type="even" r:id="rIdPage"/>'),
        ).toBe(includeEven);
        expect(await zip.entry("word/footer1.xml")?.text()).toContain(
          'w:instr="PAGE"',
        );
        const again = await applyLetterhead({
          document: applied.value.docx,
          letterhead,
          ifDocumentHasHeaders: "generated-footer",
        });
        if (again.isErr()) throw again.error;
        expect(again.value.docx).toBe(applied.value.docx);
      });
    }
  }

  test("generated-footer preserves authored variants and refuses a missing footer", async () => {
    const letterhead = await makeLetterhead({ includeFooter: false });
    const target = await readDocxZip(await generatedFooter());
    const xml = await target.entry("word/document.xml")?.text();
    if (!xml) throw new TypeError("Expected generated document XML");
    target.set(
      "word/document.xml",
      xml.replace(
        "</w:sectPr>",
        '<w:footerReference w:type="first" r:id="rIdPage"/></w:sectPr>',
      ),
    );
    const document = await target.generate();
    const skipped = await applyLetterhead({
      document,
      letterhead,
      ifDocumentHasHeaders: "generated-footer",
    });
    if (skipped.isErr()) throw skipped.error;
    expect(skipped.value.docx).toBe(document);
    const broken = await makePlainDocument({
      sectPrXml:
        '<w:sectPr><w:footerReference w:type="default" r:id="missing"/></w:sectPr>',
    });
    const refused = await applyLetterhead({
      document: broken,
      letterhead,
      ifDocumentHasHeaders: "generated-footer",
    });
    if (refused.isOk()) throw new TypeError("Expected missing footer refusal");
    expect(refused.error.code).toBe(LETTERHEAD_ERROR_CODES.invalidDocument);
  });

  test("the donor owns its footer variants only when opted into generated document handling", async () => {
    const document = await generatedFooter();
    const letterhead = await makeLetterhead();
    const skipped = await applyLetterhead({ document, letterhead });
    if (skipped.isErr()) throw skipped.error;
    expect(skipped.value.docx).toBe(document);
    const applied = await applyLetterhead({
      document,
      letterhead,
      ifDocumentHasHeaders: "generated-footer",
    });
    if (applied.isErr()) throw applied.error;
    expect(applied.value.copiedParts.footers).toBe(1);
    const zip = await readDocxZip(applied.value.docx);
    expect(await zip.entry("word/document.xml")?.text()).not.toContain(
      "rIdPage",
    );
    expect(await zip.entry("word/footer2.xml")?.text()).toContain(
      "Confidential",
    );
  });

  test("skips target documents that already have headers by default, and replaces when requested", async () => {
    const docWithHeader = await makePlainDocument({
      sectPrXml: `<w:sectPr><w:headerReference w:type="default" r:id="rIdOwnH"/></w:sectPr>`,
      extraRels: `<Relationship Id="rIdOwnH" Type="${HEADER_REL}" Target="header1.xml"/>`,
      extraParts: {
        "word/header1.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${W_NS}"><w:p><w:r><w:t>Existing header</w:t></w:r></w:p></w:hdr>`,
      },
    });
    const lh = await makeLetterhead({ includeFirst: false });

    const skipped = await applyLetterhead({
      document: docWithHeader,
      letterhead: lh,
    });
    expect(Result.isOk(skipped)).toBe(true);
    if (Result.isOk(skipped)) {
      expect(skipped.value.applied).toBe(false);
      expect(skipped.value.reason).toBe("document_has_headers");
      expect(skipped.value.docx).toBe(docWithHeader);
    }

    const replaced = await applyLetterhead({
      document: docWithHeader,
      letterhead: lh,
      ifDocumentHasHeaders: "replace",
    });
    expect(Result.isOk(replaced)).toBe(true);
    if (Result.isOk(replaced)) {
      expect(replaced.value.applied).toBe(true);
      const outZip = await readDocxZip(replaced.value.docx);
      const outDocXml = await outZip.entry("word/document.xml")?.text();
      expect(outDocXml).not.toContain('r:id="rIdOwnH"');
      expect(outDocXml).toContain('<w:headerReference w:type="default"');
    }
  });

  test("enables evenAndOddHeaders in settings.xml when letterhead uses even headers", async () => {
    const doc = await makePlainDocument();
    const lh = await makeLetterhead({ includeFirst: false, includeEven: true });

    const applied = await applyLetterhead({ document: doc, letterhead: lh });
    expect(Result.isOk(applied)).toBe(true);
    if (Result.isError(applied)) return;

    const outZip = await readDocxZip(applied.value.docx);
    const settingsXml = await outZip.entry("word/settings.xml")?.text();
    expect(parseSettings(settingsXml ?? null).evenAndOddHeaders).toBe(true);
  });

  test("refuses target documents with multiple sections", async () => {
    const multiSectionDoc = await makePlainDocument({
      bodyXml: `<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:t>Section 1</w:t></w:r></w:p><w:p><w:r><w:t>Section 2</w:t></w:r></w:p>`,
    });
    const lh = await makeLetterhead();

    const result = await applyLetterhead({
      document: multiSectionDoc,
      letterhead: lh,
    });
    expect(Result.isError(result)).toBe(true);
    if (Result.isError(result)) {
      expect(result.error.code).toBe(
        LETTERHEAD_ERROR_CODES.unsupportedMultipleSections,
      );
    }
  });

  test("refuses letterhead headers with externally linked images", async () => {
    const doc = await makePlainDocument();
    const lh = await makeLetterhead({ linkedImage: true });

    const result = await applyLetterhead({ document: doc, letterhead: lh });
    expect(Result.isError(result)).toBe(true);
    if (Result.isError(result)) {
      expect(result.error.code).toBe(
        LETTERHEAD_ERROR_CODES.unsupportedLinkedMedia,
      );
    }
  });

  test("returns applied: false when letterhead has no headers or footers", async () => {
    const doc = await makePlainDocument();
    const emptyLh = await makePlainDocument();

    const result = await applyLetterhead({
      document: doc,
      letterhead: emptyLh,
    });
    expect(Result.isOk(result)).toBe(true);
    if (Result.isOk(result)) {
      expect(result.value.applied).toBe(false);
      expect(result.value.reason).toBe("letterhead_has_no_headers");
    }
  });

  test("combines qualified package roots, first-page replacement and section order", async () => {
    const document = await buildDocx({
      "word/document.xml": `<x:document xmlns:x="${W_NS}"><x:body><x:p/><x:sectPr><x:cols/><x:titlePg/><x:docGrid/></x:sectPr></x:body></x:document>`,
      "word/_rels/document.xml.rels": `<p:Relationships xmlns:p="${RELS_NS}"><p:Relationship Id="rId1" Type="${IMAGE_REL}" Target="existing.png"/></p:Relationships>`,
      "[Content_Types].xml": `<c:Types xmlns:c="${CT_NS}"><c:Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><c:Default Extension="xml" ContentType="application/xml"/><c:Default Extension="png" ContentType="image/jpeg"/></c:Types>`,
      "word/existing.png": PNG_BYTES,
    });
    const applied = await applyLetterhead({
      document,
      letterhead: await makeLetterhead({
        includeFirst: false,
        includeEven: true,
      }),
      ifDocumentHasHeaders: "replace",
    });
    if (applied.isErr()) throw applied.error;
    const zip = await readDocxZip(applied.value.docx);
    const root = parseXmlDocument(
      (await zip.entry("word/document.xml")?.text()) ?? "",
    );
    const body = getChildElements(root).at(0);
    const section = getChildElements(body).at(-1);
    expect(getLocalName(section?.name)).toBe("sectPr");
    const children = getChildElements(section);
    expect(children.map((child) => getLocalName(child.name))).toEqual([
      "headerReference",
      "headerReference",
      "footerReference",
      "pgSz",
      "pgMar",
      "cols",
      "docGrid",
    ]);
    for (const child of children) expect(getNamespaceUri(child)).toBe(W_NS);
    const rels = parseRelationships(
      (await zip.entry("word/_rels/document.xml.rels")?.text()) ?? "",
    );
    expect(rels.get("rId1")?.target).toBe("existing.png");
    expect([...rels.values()].map((rel) => rel.type)).toContain(STYLES_REL);
    expect([...rels.values()].map((rel) => rel.type)).toContain(SETTINGS_REL);
    expect(
      parseSettings((await zip.entry("word/settings.xml")?.text()) ?? null)
        .evenAndOddHeaders,
    ).toBe(true);
    expect(await zip.entry("word/styles.xml")?.text()).toContain(
      "LetterheadHeader",
    );
    const manifest = readContentTypes(
      (await zip.entry("[Content_Types].xml")?.text()) ?? "",
    );
    expect(manifest.contentTypeOf("word/existing.png")).toBe("image/jpeg");
    expect(manifest.contentTypeOf("word/media/letterhead_1.png")).toBe(
      "image/png",
    );
  });

  test("numbers header and footer parts around occupied names and relationship sidecars", async () => {
    const occupied = {
      "word/Header1.xml": `<w:hdr xmlns:w="${W_NS}"/>`,
      "word/_rels/header2.xml.rels": `<Relationships xmlns="${RELS_NS}"/>`,
      "word/footer1.xml": `<w:ftr xmlns:w="${W_NS}"/>`,
    };
    const applied = await applyLetterhead({
      document: await makePlainDocument({ extraParts: occupied }),
      letterhead: await makeLetterhead({ includeEven: true }),
    });
    if (applied.isErr()) throw applied.error;
    const zip = await readDocxZip(applied.value.docx);
    const rels = parseRelationships(
      (await zip.entry("word/_rels/document.xml.rels")?.text()) ?? "",
    );
    const parts = [...rels.values()]
      .filter(({ type }) => type === HEADER_REL || type === FOOTER_REL)
      .map(({ target }) => target)
      .sort();
    expect(parts).toEqual([
      "footer2.xml",
      "header3.xml",
      "header4.xml",
      "header5.xml",
    ]);
    const originals = await Promise.all(
      Object.keys(occupied).map((part) => zip.entry(part)?.text()),
    );
    expect(originals).toEqual(Object.values(occupied));
    expect(await zip.entry("word/_rels/header3.xml.rels")?.text()).toContain(
      "media/letterhead_1.png",
    );
  });

  test("copies each distinct story once, keeping literal hyperlink targets and custom media types", async () => {
    const source = await readDocxZip(
      await makeLetterhead({ includeFirst: false }),
    );
    const xml = (await source.entry("word/document.xml")?.text()) ?? "";
    const ref = '<w:headerReference w:type="default" r:id="rIdH1"/>';
    source.set(
      "word/document.xml",
      xml.replace(
        ref,
        ref.repeat(8) + '<w:headerReference w:type="first" r:id="rIdH1"/>',
      ),
    );
    const link = "https://example.test/$1/$&";
    source.set(
      "word/_rels/header1.xml.rels",
      `<Relationships xmlns="${RELS_NS}"><Relationship Id="rIdImg1" Type="${IMAGE_REL}" Target="media/image1.bin"/><Relationship Id="ext" TargetMode="External" Type="${R_NS}/hyperlink" Target="https://example.test/$1/$&amp;"/></Relationships>`,
    );
    source.set("word/media/image1.bin", PNG_BYTES);
    source.set(
      "[Content_Types].xml",
      `<Types xmlns="${CT_NS}"><Override PartName="/word/media/image1.bin" ContentType="image/png"/></Types>`,
    );
    const applied = await applyLetterhead({
      document: await makePlainDocument({ sectPrXml: "<w:sectPr/>" }),
      letterhead: await source.generate(),
    });
    if (applied.isErr()) throw applied.error;
    expect(applied.value.copiedParts).toEqual({
      headers: 1,
      footers: 1,
      media: 1,
    });
    const zip = await readDocxZip(applied.value.docx);
    const relationships = parseRelationships(
      (await zip.entry("word/_rels/header1.xml.rels")?.text()) ?? "",
    );
    expect(relationships.get("ext")?.target).toBe(link);
    const manifest = readContentTypes(
      (await zip.entry("[Content_Types].xml")?.text()) ?? "",
    );
    expect(manifest.contentTypeOf("word/media/letterhead_1.bin")).toBe(
      "image/png",
    );
  });

  test("rejects a story that depends on a non-image package part", async () => {
    const source = await readDocxZip(await makeLetterhead());
    source.set(
      "word/_rels/header1.xml.rels",
      `<Relationships xmlns="${RELS_NS}"><Relationship Id="rIdImg1" Type="${R_NS}/chart" Target="charts/chart1.xml"/></Relationships>`,
    );
    const result = await applyLetterhead({
      document: await makePlainDocument(),
      letterhead: await source.generate(),
    });
    expect(result.isErr()).toBe(true);
  });

  test("applies the source even-page setting in both directions", async () => {
    for (const enabled of [false, true]) {
      const document = await makePlainDocument({
        extraParts: {
          "word/settings.xml": `<x:settings xmlns:x="${W_NS}"><x:evenAndOddHeaders x:val="${enabled ? "0" : "1"}"/><x:compat/></x:settings>`,
        },
      });
      const result = await applyLetterhead({
        document,
        letterhead: await makeLetterhead({ includeEven: enabled }),
      });
      if (result.isErr()) throw result.error;
      const zip = await readDocxZip(result.value.docx);
      const xml = await zip.entry("word/settings.xml")?.text();
      expect(xml).toContain("<x:compat/>");
      expect(parseSettings(xml ?? null).evenAndOddHeaders ?? false).toBe(
        enabled,
      );
    }
  });

  test("inserts a missing section and binds styles inherited from a different namespace prefix", async () => {
    const source = await readDocxZip(await makeLetterhead());
    source.set(
      "word/styles.xml",
      `<x:styles xmlns:x="${W_NS}"><x:style x:type="paragraph" x:styleId="LetterheadHeader"><x:basedOn x:val="LetterheadBase"/></x:style><x:style x:type="paragraph" x:styleId="LetterheadBase"/></x:styles>`,
    );
    const applied = await applyLetterhead({
      document: await makePlainDocument({ sectPrXml: "" }),
      letterhead: await source.generate(),
    });
    if (applied.isErr()) throw applied.error;
    const zip = await readDocxZip(applied.value.docx);
    const styles = parseXmlDocument(
      (await zip.entry("word/styles.xml")?.text()) ?? "",
    );
    const additions = getChildElements(styles).filter(
      (child) => child.name === "x:style",
    );
    expect(additions.map(getNamespaceUri)).toEqual([W_NS, W_NS]);
    const root = parseXmlDocument(
      (await zip.entry("word/document.xml")?.text()) ?? "",
    );
    const body = getChildElements(root).at(0);
    expect(
      getChildElements(body).map((child) => getLocalName(child.name)),
    ).toEqual(["p", "sectPr"]);
  });

  test("classifies an unreadable stored document part by the input it came from", async () => {
    const source = await readDocxZip(await makePlainDocument());
    const marker = "sample-mark";
    source.set(
      "word/document.xml",
      `<w:document xmlns:w="${W_NS}"><w:body><w:p><w:r><w:t>${marker}</w:t></w:r></w:p></w:body></w:document>`,
    );
    const bytes = await source.generate({ compression: "store" });
    const index = new TextDecoder("latin1").decode(bytes).indexOf(marker);
    expect(index).toBeGreaterThan(0);
    bytes[index] = 0x58;
    const badTarget = await applyLetterhead({
      document: bytes,
      letterhead: await makeLetterhead(),
    });
    const badSource = await applyLetterhead({
      document: await makePlainDocument(),
      letterhead: bytes,
    });
    expect(badTarget.isErr() && badTarget.error.code).toBe(
      LETTERHEAD_ERROR_CODES.invalidDocument,
    );
    expect(badSource.isErr() && badSource.error.code).toBe(
      LETTERHEAD_ERROR_CODES.invalidLetterhead,
    );
  });
});
