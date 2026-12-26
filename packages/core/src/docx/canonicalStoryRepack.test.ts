import { panic } from "better-result";
import { expect, spyOn, test } from "bun:test";
import * as fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { repackWithCanonicalStoryRemovals } from "./canonicalStoryRepack";
import { parseDocx } from "./parser";
import * as packageWriter from "./rezip";
import * as writer from "./serializer/documentSerializer";

const fixture = async () => {
  const zip = await ZipArchive.read(await packageWriter.createEmptyDocx());
  zip.set(
    "word/_rels/document.xml.rels",
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId42" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>',
  );
  zip.set(
    "word/header1.xml",
    '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></w:hdr>',
  );
  zip.set(
    "word/document.xml",
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>' +
      '<w:p w:rsidR="00000001"><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId42"/></w:sectPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>Last</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId42"/></w:sectPr></w:body></w:document>',
  );
  return parseDocx((await zip.generate({ compression: "store" })).buffer, {
    preloadFonts: false,
  });
};

test("a save with intact sections generates the document only for export", async () => {
  const document = await fixture();
  const serialize = spyOn(writer, "serializeDocument");
  try {
    await repackWithCanonicalStoryRemovals({
      document,
      repack: () => packageWriter.repackDocx(document),
    });
    expect(serialize).toHaveBeenCalledTimes(1);
  } finally {
    serialize.mockRestore();
  }
});

test("removing one of two equal references still checks the full story", async () => {
  const document = await fixture();
  const final = document.package.document.finalSectionProperties;
  if (!final?.headerReferences?.length) panic("Missing repeated reference");
  delete final.headerReferences;
  const serialize = spyOn(writer, "serializeDocument");
  try {
    await repackWithCanonicalStoryRemovals({
      document,
      repack: () => packageWriter.repackDocx(document),
    });
    expect(serialize).toHaveBeenCalledTimes(2);
  } finally {
    serialize.mockRestore();
  }
});

test(
  "section preflight matches a full story check after paragraph and reference edits",
  async () => {
    await assertProperty(
      fc.property(
        fc.stringMatching(/^[a-zA-Z0-9 ]{1,32}$/),
        fc.boolean(),
        fc.boolean(),
        fc.integer({ min: 1000, max: 18000 }),
        async (text, removeFirst, removeLast, width) => {
          const document = await fixture();
          const body = document.package.document;
          const first = body.content.at(0);
          if (
            first?.type !== "paragraph" ||
            !first.sectionProperties ||
            !body.finalSectionProperties
          )
            panic("Missing sections");
          first.content = [{ type: "run", content: [{ type: "text", text }] }];
          first.sectionProperties.pageWidth = width;
          if (removeFirst) delete first.sectionProperties.headerReferences;
          if (removeLast) delete body.finalSectionProperties.headerReferences;
          const save = () =>
            repackWithCanonicalStoryRemovals({
              document,
              repack: () =>
                packageWriter.repackDocx(document, {
                  updateModifiedDate: false,
                  bodyAuthority: "canonical",
                }),
            });
          const actual = await save();
          // Hiding the paragraph carrier only from the proof forces the original
          // full check. Export and final verification still see both sections.
          const carriers = spyOn(
            packageWriter,
            "sectionCarrierParagraphs",
          ).mockReturnValueOnce([]);
          try {
            expect(new Uint8Array(await save())).toEqual(
              new Uint8Array(actual),
            );
          } finally {
            carriers.mockRestore();
          }
        },
      ),
      {
        id: "section preflight matches a full story check after paragraph and reference edits",
        numRuns: 16,
      },
    );
  },
  propertyTestTimeout(30000),
);
