import { expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { getParagraphText } from "./paragraphParser";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";

const ns = "http://schemas.openxmlformats.org/officeDocument/2006";
const rels = "http://schemas.openxmlformats.org/package/2006/relationships";
const id = "{40F1E010-9EA5-11D5-BC2B-00B0D01368D7}";

test.each([
  ["/p:parties/p:name[2]", "Current"],
  ["/p:parties/p:name[1]/@role", "Seller"],
  ["/p:parties/p:name[3]", "Cached"],
  ["//p:name", "Cached"],
  ["/wrong:parties/p:name", "Cached"],
])("bound plain text on open and save for %s", async (xpath, expected) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const link = (type: string, target: string) =>
    `<Relationships xmlns="${rels}"><Relationship Id="rId1" Type="${ns}/relationships/${type}" Target="${target}"/></Relationships>`;
  zip.set(
    "word/_rels/document.xml.rels",
    link("customXml", "../customXml/item3.xml"),
  );
  zip.set(
    "customXml/_rels/item3.xml.rels",
    link("customXmlProps", "itemProps9.xml"),
  );
  zip.set(
    "customXml/itemProps9.xml",
    `<d:datastoreItem xmlns:d="${ns}/customXml" d:itemID="${id}"/>`,
  );
  // Word-shaped data inside a store must never take part in bookmark repair.
  const range = '<w:bookmarkStart w:id="7"/><w:bookmarkEnd w:id="7"/>';
  const store = `<parties xmlns="urn:contract" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><name role="Seller">First</name><name>Current</name>${range}${range}</parties>`;
  zip.set("customXml/item3.xml", store);
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:sdt><w:sdtPr><w:dataBinding w:storeItemID="${id.toLowerCase()}" w:xpath="${xpath}" w:prefixMappings="xmlns:p='urn:contract'"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Cached</w:t></w:r></w:sdtContent></w:sdt></w:p></w:body></w:document>`,
  );
  let buffer = (await zip.generate({ compression: "store" })).buffer;
  for (let pass = 0; pass < 2; pass++) {
    const doc = await parseDocx(buffer, { preloadFonts: false });
    const p = doc.package.document.content.at(0);
    expect(p?.type === "paragraph" && getParagraphText(p)).toBe(expected);
    buffer = await repackDocx(doc, { updateModifiedDate: false });
    const saved = await ZipArchive.read(buffer);
    expect(await saved.entry("customXml/item3.xml")?.text()).toBe(store);
  }
});
