import { expect, test } from "bun:test";

import { foreignAttributesOf } from "@stll/docx-core/model";
import { wellFormedXmlIssue } from "@stll/docx-core/xml";
import { OOXML_NS } from "@stll/docx-core/xml/namespaces";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  buildRawPackage,
  SECTION,
  WORD_STYLES,
} from "../__tests__/documentShapes";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";
import { buildPatchedDocumentXml, spliceXml } from "./selectiveXmlPatch";
import { createKeptRootPlacement, keptRootSplices } from "./storyBlockReplay";
import {
  findChild,
  findDeep,
  getAttributeByNamespaceUri,
  parseXmlDocument,
} from "./xmlParser";

const PART = "word/document.xml";
const STRICT_W = "http://purl.oclc.org/ooxml/wordprocessingml/main";

test("unprefixed identity names remain ordinary attributes after an edit", async () => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    PART,
    `<w:document xmlns:w="${OOXML_NS.w}"><w:body><w:p paraId="11111111" textId="22222222"/></w:body></w:document>`,
  );
  const doc = await parseDocx((await zip.generate()).buffer, {
    preloadFonts: false,
  });
  const p = doc.package.document.content.at(0);
  if (p?.type !== "paragraph") throw new TypeError("Expected paragraph");
  expect(p.paraId).not.toBe("11111111");
  expect(p.textId).not.toBe("22222222");
  p.formatting = { spaceAfter: 120 };
  const saved = await ZipArchive.read(
    await repackDocx(doc, { bodyAuthority: "model" }),
  );
  const xml = await saved.entry(PART)?.text();
  expect(xml).toContain(' paraId="11111111"');
  expect(xml).toContain(' textId="22222222"');
});

test("foreign paragraph identifiers survive edits without supplying paragraph identity", async () => {
  const uri = "http://schemas.microsoft.com/office/word/2008/9/12/wordml";
  for (const prefix of ["legacy", "w14", "w15", "w16cex"]) {
    const zip = await ZipArchive.read(await createEmptyDocx());
    zip.set(
      PART,
      `<w:document xmlns:w="${OOXML_NS.w}" xmlns:${prefix}="${uri}"><w:body><w:p ${prefix}:paraId="1a2b3c4d" ${prefix}:textId="2e3f4a5b"><w:r><w:t>abc</w:t></w:r></w:p></w:body></w:document>`,
    );
    const doc = await parseDocx((await zip.generate()).buffer, {
      preloadFonts: false,
    });
    const p = doc.package.document.content.at(0);
    if (p?.type !== "paragraph") throw new TypeError("Expected paragraph");
    expect(p.paraId?.toLowerCase()).not.toBe("1a2b3c4d");
    expect(p.textId?.toLowerCase()).not.toBe("2e3f4a5b");
    p.formatting = { spaceAfter: 120 };
    for (const bodyAuthority of ["canonical", "model"] as const) {
      const saved = await ZipArchive.read(
        await repackDocx(doc, { bodyAuthority }),
      );
      const xml = await saved.entry(PART)?.text();
      if (!xml) throw new TypeError("Expected saved document");
      const paragraph = findDeep(parseXmlDocument(xml), "w", "p");
      expect(
        getAttributeByNamespaceUri(paragraph, new Set([uri]), "paraId"),
      ).toBe("1a2b3c4d");
      expect(
        getAttributeByNamespaceUri(paragraph, new Set([uri]), "textId"),
      ).toBe("2e3f4a5b");
    }
  }
});

for (const bodyAuthority of ["canonical", "model"] as const)
  test(`Strict revision attributes use the canonical w prefix on a ${bodyAuthority} save`, async () => {
    const zip = await ZipArchive.read(await createEmptyDocx());
    zip.set(
      PART,
      `<w:document xmlns:w="${STRICT_W}" xmlns:w14="${OOXML_NS.w14}"><w:body><w:p w14:paraId="10000001" w:rsidR="00A1B2C3"><w:r><w:t>abc</w:t></w:r></w:p></w:body></w:document>`,
    );
    const doc = await parseDocx((await zip.generate()).buffer, {
      preloadFonts: false,
    });
    const p = doc.package.document.content.at(0);
    if (p?.type !== "paragraph") throw new TypeError("Expected paragraph");
    p.formatting = { spaceAfter: 120 };
    const saved = await ZipArchive.read(
      await repackDocx(doc, { bodyAuthority }),
    );
    const xml = await saved.entry(PART)?.text();
    expect(xml).not.toContain("xmlns:w2=");
    expect(xml).toContain('w:rsidR="00A1B2C3"');
    expect(foreignAttributesOf(p)).toEqual([]);
  });

for (const kind of ["footnote", "endnote"] as const)
  test(`a document-wide prefix claim leaves an untouched ${kind} byte-identical`, async () => {
    const root = kind + "s";
    const path = "word/" + root + ".xml";
    const xml = `<w:${root} xmlns:w="${OOXML_NS.w}" xmlns:w14="${OOXML_NS.w14}"><w:${kind} w:id="1"><w:p xmlns:ext="urn:b" w14:paraId="20000001" ext:k='1'><w:r><w:t>Note</w:t></w:r></w:p></w:${kind}></w:${root}>`;
    const bytes = await buildRawPackage({
      styles: WORD_STYLES,
      body: `<w:p xmlns:ext="urn:a" ext:k="2"><w:r><w:t>Body</w:t></w:r><w:r><w:${kind}Reference w:id="1"/></w:r></w:p>${SECTION()}`,
      parts: [
        {
          path,
          contentType: `application/vnd.openxmlformats-officedocument.wordprocessingml.${root}+xml`,
          relationshipType: root,
          relationshipId: "rId" + root,
          body: xml,
        },
      ],
    });
    const doc = await parseDocx(Uint8Array.from(bytes).buffer, {
      preloadFonts: false,
    });
    const p = doc.package.document.content.at(0);
    if (p?.type !== "paragraph") throw new TypeError("Expected paragraph");
    p.formatting = { spaceAfter: 120 };
    const notes =
      kind === "footnote" ? doc.package.footnotes : doc.package.endnotes;
    expect(
      foreignAttributesOf(notes).at(0)?.foreignNamespace.preferredPrefix,
    ).toBe("ext2");
    const saved = await ZipArchive.read(
      await repackDocx(doc, { bodyAuthority: "canonical" }),
    );
    expect(await saved.entry(path)?.text()).toBe(xml);
  });

test("a document-wide prefix claim leaves untouched numbering byte-identical", async () => {
  const path = "word/numbering.xml";
  const xml = `<w:numbering xmlns:w="${OOXML_NS.w}"><w:abstractNum w:abstractNumId="2" xmlns:ext="urn:b" ext:k='1'><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num></w:numbering>`;
  const bytes = await buildRawPackage({
    styles: WORD_STYLES,
    body: `<w:p xmlns:ext="urn:a" ext:k="2"><w:r><w:t>Body</w:t></w:r></w:p>${SECTION()}`,
    parts: [
      {
        path,
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
        relationshipType: "numbering",
        relationshipId: "rIdNumbering",
        body: xml,
      },
    ],
  });
  const doc = await parseDocx(Uint8Array.from(bytes).buffer, {
    preloadFonts: false,
  });
  expect(
    foreignAttributesOf(doc.package.numbering).at(0)?.foreignNamespace
      .preferredPrefix,
  ).toBe("ext2");
  const p = doc.package.document.content.at(0);
  if (p?.type !== "paragraph") throw new TypeError("Expected paragraph");
  p.formatting = { spaceAfter: 120 };
  const saved = await ZipArchive.read(
    await repackDocx(doc, { bodyAuthority: "canonical" }),
  );
  expect(await saved.entry(path)?.text()).toBe(xml);
});

test("a paragraph splice falls back when the table shadows its inherited prefix", () => {
  const part = (table: string, local: string, text: string) =>
    `<w:document xmlns:w="${OOXML_NS.w}" xmlns:w14="${OOXML_NS.w14}" xmlns:ext="urn:outer"><w:body><w:tbl${table}><w:tr><w:tc><w:p w14:paraId="10000001"${local} ext:k="1"><w:r><w:t>${text}</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>`;
  const source = part(
    ' xmlns:ext="urn:inner"',
    ' xmlns:ext="urn:outer"',
    "before",
  );
  const ids = new Set(["10000001"]);
  expect(
    buildPatchedDocumentXml(source, part("", "", "after"), ids),
  ).toBeNull();
  expect(
    buildPatchedDocumentXml(
      source,
      part("", ' xmlns:ext="urn:outer"', "after"),
      ids,
    ),
  ).toContain("after");
});

for (const kind of ["header", "footer"] as const)
  test(`a document-wide prefix claim leaves an untouched ${kind} byte-identical`, async () => {
    const root = kind === "header" ? "hdr" : "ftr";
    const path = `word/${kind}1.xml`;
    const xml = `<w:${root} xmlns:w="${OOXML_NS.w}" xmlns:w14="${OOXML_NS.w14}"><w:p xmlns:ext="urn:b" w14:paraId="20000001" ext:k='1'><w:r><w:t>Kept</w:t></w:r></w:p></w:${root}>`;
    const bytes = await buildRawPackage({
      styles: WORD_STYLES,
      body: `<w:p xmlns:ext="urn:a" ext:k="2"><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr><w:${kind}Reference w:type="default" r:id="rIdPart"/></w:sectPr>`,
      parts: [
        {
          path,
          contentType: `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`,
          relationshipType: kind,
          relationshipId: "rIdPart",
          body: xml,
        },
      ],
    });
    const input = await ZipArchive.read(Uint8Array.from(bytes).buffer);
    const body = await input.entry(PART)?.text();
    if (!body) throw new TypeError("Expected body");
    input.set(
      PART,
      body.replace("<w:document ", '<w:document xmlns:ext="urn:a" '),
    );
    const doc = await parseDocx((await input.generate()).buffer, {
      preloadFonts: false,
    });
    expect(
      foreignAttributesOf(
        kind === "header" ? doc.package.headers : doc.package.footers,
      ).at(0)?.foreignNamespace.preferredPrefix,
    ).toBe("ext2");
    const p = doc.package.document.content.at(0);
    if (p?.type !== "paragraph") throw new TypeError("Expected paragraph");
    p.formatting = { spaceAfter: 120 };
    const saved = await ZipArchive.read(
      await repackDocx(doc, { bodyAuthority: "canonical" }),
    );
    expect(await saved.entry(path)?.text()).toBe(xml);
  });

test("root placement extends the existing compatibility attribute under either prefix", () => {
  const sourceXml = `<w:document xmlns:w="${OOXML_NS.w}" xmlns:mc="${OOXML_NS.mc}" xmlns:m2="${OOXML_NS.mc}" xmlns:w14="${OOXML_NS.w14}" m2:Ignorable="w14"/>`;
  const placement = createKeptRootPlacement("w:document");
  placement.bindings.set("ext", "urn:x");
  placement.ignorable.add("ext");
  const splices = keptRootSplices({ sourceXml, rootStart: 0, placement });
  expect(spliceXml(sourceXml, splices ?? [])).toBe(
    sourceXml
      .replace("<w:document", '<w:document xmlns:ext="urn:x"')
      .replace('"w14"', '"w14 ext"'),
  );
});

test("reopening the same bytes retains foreign bindings and the edited part", async () => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    PART,
    `<w:document xmlns:w="${OOXML_NS.w}" xmlns:w14="${OOXML_NS.w14}" xmlns:ext="urn:one"><w:body><w:p w14:paraId="10000001" ext:k="1"><w:r><w:t>Body</w:t></w:r></w:p></w:body></w:document>`,
  );
  const bytes = (await zip.generate()).buffer;
  const openAndEdit = async () => {
    const doc = await parseDocx(bytes, { preloadFonts: false });
    const namespaces = doc.package.foreignNamespaces;
    expect(namespaces?.prefixes.get("ext")?.uri).toBe("urn:one");
    const p = doc.package.document.content.at(0);
    if (p?.type !== "paragraph") throw new TypeError("Expected paragraph");
    p.formatting = { spaceAfter: 137 };
    const saved = await ZipArchive.read(
      await repackDocx(doc, {
        bodyAuthority: "canonical",
        updateModifiedDate: false,
      }),
    );
    const xml = await saved.entry(PART)?.text();
    expect(xml).toContain('ext:k="1"');
    expect(xml).toContain('w:after="137"');
    return { namespaces, xml };
  };
  const first = await openAndEdit();
  expect(await openAndEdit()).toEqual(first);
  await parseDocx(await createEmptyDocx(), { preloadFonts: false });
  expect(await openAndEdit()).toEqual(first);
});

test("editing cell alignment keeps foreign shading attributes and a zero span once", async () => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    PART,
    `<w:document xmlns:w="${OOXML_NS.w}" xmlns:x="urn:example:foreign"><w:body>` +
      '<w:tbl><w:tblGrid><w:gridCol w:w="1200"/></w:tblGrid><w:tr><w:tc><w:tcPr>' +
      '<w:gridSpan w:val="0"/><w:shd w:val="clear" w:fill="FFFF00" x:shade="gold"/>' +
      '<w:vAlign w:val="legacy"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl></w:body></w:document>',
  );
  const doc = await parseDocx((await zip.generate()).buffer, {
    preloadFonts: false,
  });
  const table = doc.package.document.content.at(0);
  if (table?.type !== "table") throw new TypeError("Expected table");
  const cell = table.rows.at(0)?.cells.at(0);
  if (!cell?.formatting) throw new TypeError("Expected cell properties");
  cell.formatting.verticalAlign = "bottom";
  const saved = await ZipArchive.read(
    await repackDocx(doc, { bodyAuthority: "model" }),
  );
  const xml = await saved.entry(PART)?.text();
  expect(xml).toContain('xmlns:x="urn:example:foreign"');
  expect(xml).toMatch(/<w:shd\b[^>]* x:shade="gold"/);
  expect(xml).toContain('<w:gridSpan w:val="0"');
  expect(xml).toContain('<w:vAlign w:val="bottom"');
  expect(xml?.match(/<w:(?:gridSpan|shd|vAlign)\b/g)).toEqual([
    "<w:gridSpan",
    "<w:shd",
    "<w:vAlign",
  ]);
});

test("tracked row and cell properties replay foreign attributes with their namespace", async () => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const namespace = "urn:example:properties";
  zip.set(
    PART,
    `<w:document xmlns:w="${OOXML_NS.w}" xmlns:x="${namespace}"><w:body>` +
      '<w:tbl><w:tblGrid><w:gridCol w:w="1200"/></w:tblGrid><w:tr>' +
      '<w:trPr><w:trPrChange w:id="1" w:author="A"><w:trPr x:probe="row"/></w:trPrChange></w:trPr>' +
      '<w:tc><w:tcPr><w:tcPrChange w:id="2" w:author="A"><w:tcPr x:probe="cell"/></w:tcPrChange></w:tcPr>' +
      "<w:p/></w:tc></w:tr></w:tbl></w:body></w:document>",
  );
  const doc = await parseDocx((await zip.generate()).buffer, {
    preloadFonts: false,
  });
  const saved = await ZipArchive.read(
    await repackDocx(doc, { bodyAuthority: "model" }),
  );
  const xml = await saved.entry(PART)?.text();
  if (!xml) throw new TypeError("Expected saved document");
  expect(
    wellFormedXmlIssue(xml, { namespaces: "require-bound-prefixes" }),
  ).toBeNull();
  const root = parseXmlDocument(xml);
  for (const [name, value] of [
    ["trPr", "row"],
    ["tcPr", "cell"],
  ] as const) {
    const change = findDeep(root, "w", `${name}Change`);
    const previous = findChild(change, "w", name);
    expect(
      getAttributeByNamespaceUri(previous, new Set([namespace]), "probe"),
    ).toBe(value);
  }
});
