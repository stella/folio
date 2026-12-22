import { describe, expect, test } from "bun:test";

import {
  paragraphNumberingFromSlots,
  paragraphNumberingReference,
} from "@stll/docx-core/model";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  type TrackedSectionEndpointRemoval,
  withTrackedSectionEndpointRemoval,
} from "../internal/sectionEndpointResolution";
import type { Document, Image } from "../types/document";
import { withParagraphIds } from "./__tests__/paragraphIds";
import { parseDocx } from "./parser";
import { RELATIONSHIP_TYPES } from "./relsParser";
import {
  applyUpdatesToZip,
  createDocx,
  createEmptyDocx,
  DocxDuplicateSectionCarrierError,
  DocxPackageFidelityError,
  repackDocx,
} from "./rezip";
import { attemptSelectiveSave } from "./selectiveSave";

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const ONE_PIXEL_PNG_DATA_URL =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII=";

const URI_ENCODED_SVG =
  '<svg xmlns="http://www.w3.org/2000/svg"><rect width="10" height="10"/></svg>';

const repackAfterTrackedSectionEndpointRemoval = ({
  document,
  resolution,
}: {
  document: Document;
  resolution: TrackedSectionEndpointRemoval;
}): Promise<ArrayBuffer> =>
  withTrackedSectionEndpointRemoval({
    document,
    resolution,
    repack: () => repackDocx(document, { updateModifiedDate: false }),
  });

async function createHeaderFixture(): Promise<ArrayBuffer> {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${XML_DECLARATION}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/>
</Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.header}" Target="header1.xml"/>
</Relationships>`,
  );
  zip.set(
    "word/_rels/header1.xml.rels",
    `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`,
  );
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>Body</w:t></w:r></w:p>
    <w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>
  </w:body>
</w:document>`,
  );
  zip.set(
    "word/header1.xml",
    `${XML_DECLARATION}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`,
  );
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
}

function truncateAfterEndOfCentralDirectoryCounts(buffer: ArrayBuffer) {
  const bytes = new Uint8Array(buffer);
  for (let offset = bytes.byteLength - 22; offset >= 0; offset -= 1) {
    if (
      bytes[offset] === 0x50 &&
      bytes[offset + 1] === 0x4b &&
      bytes[offset + 2] === 0x05 &&
      bytes[offset + 3] === 0x06
    ) {
      return bytes.slice(0, offset + 12).buffer;
    }
  }

  throw new Error("Could not find ZIP end-of-central-directory record");
}

async function createAlternateContentImageFixture(): Promise<ArrayBuffer> {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${XML_DECLARATION}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="emf" ContentType="image/x-emf"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/>
</Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId5" Type="${RELATIONSHIP_TYPES.image}" Target="media/image1.emf"/>
</Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    <w:p w14:paraId="IMG00001">
      <w:r>
        <mc:AlternateContent>
          <mc:Choice Requires="wps">
            <w:drawing>
              <wp:inline>
                <wp:extent cx="9525" cy="9525"/>
                <wp:docPr id="7" name="Unsupported vector image"/>
                <a:graphic>
                  <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                    <pic:pic>
                      <pic:nvPicPr><pic:cNvPr id="7" name="image1.emf"/><pic:cNvPicPr/></pic:nvPicPr>
                      <pic:blipFill><a:blip r:embed="rId5"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
                      <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
                    </pic:pic>
                  </a:graphicData>
                </a:graphic>
              </wp:inline>
            </w:drawing>
          </mc:Choice>
        </mc:AlternateContent>
      </w:r>
    </w:p>
    <w:p w14:paraId="TXT00001"><w:r><w:t>Editable text</w:t></w:r></w:p>
  </w:body>
</w:document>`,
  );
  zip.set("word/media/image1.emf", new Uint8Array([1, 2, 3, 4]));
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
}

async function createHyperlinkedImageFixture(): Promise<ArrayBuffer> {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${XML_DECLARATION}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/>
</Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId5" Type="${RELATIONSHIP_TYPES.image}" Target="media/image1.png"/>
  <Relationship Id="rId6" Type="${RELATIONSHIP_TYPES.hyperlink}" Target="https://example.test/guide" TargetMode="External"/>
</Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    <w:p>
      <w:r>
        <w:drawing>
          <wp:inline>
            <wp:extent cx="9525" cy="9525"/>
            <wp:docPr id="7" name="image1.png"><a:hlinkClick r:id="rId6"/></wp:docPr>
            <a:graphic>
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic>
                  <pic:nvPicPr><pic:cNvPr id="7" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr>
                  <pic:blipFill><a:blip r:embed="rId5"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
                  <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
                </pic:pic>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
  </w:body>
</w:document>`,
  );
  zip.set("word/media/image1.png", new Uint8Array([1, 2, 3, 4]));
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
}

function getFirstImage(document: Document): Image {
  const paragraph = document.package.document.content.at(0);
  if (!paragraph || paragraph.type !== "paragraph") {
    throw new Error("expected a paragraph");
  }
  const run = paragraph.content.at(0);
  if (!run || run.type !== "run") {
    throw new Error("expected a run");
  }
  const drawing = run.content.at(0);
  if (!drawing || drawing.type !== "drawing") {
    throw new Error("expected a drawing");
  }
  return drawing.image;
}

async function createMultiSectionFirstHeaderImageFixture(): Promise<ArrayBuffer> {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${XML_DECLARATION}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/>
</Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId11" Type="${RELATIONSHIP_TYPES.header}" Target="header1.xml"/>
  <Relationship Id="rId12" Type="${RELATIONSHIP_TYPES.header}" Target="header2.xml"/>
</Relationships>`,
  );
  zip.set(
    "word/_rels/header1.xml.rels",
    `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.image}" Target="media/image1.png"/>
</Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `${XML_DECLARATION}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p w14:paraId="2AA00001">
      <w:r><w:t>First section text</w:t></w:r>
      <w:pPr>
        <w:sectPr>
          <w:headerReference w:type="first" r:id="rId11"/>
          <w:titlePg/>
        </w:sectPr>
      </w:pPr>
    </w:p>
    <w:p w14:paraId="3BB00001"><w:r><w:t>Second section text</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId12"/>
    </w:sectPr>
  </w:body>
</w:document>`,
  );
  zip.set(
    "word/header1.xml",
    `${XML_DECLARATION}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:p><w:r><w:drawing><wp:inline><wp:extent cx="9525" cy="9525"/><wp:docPr id="1" name="image1.png"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>
</w:hdr>`,
  );
  zip.set(
    "word/header2.xml",
    `${XML_DECLARATION}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Default header</w:t></w:r></w:p></w:hdr>`,
  );
  zip.set("word/media/image1.png", new Uint8Array([1, 2, 3, 4]));
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
}

describe("repackDocx", () => {
  test("ignores foreign-namespace section-like elements in fidelity checks", async () => {
    const source = await createEmptyDocx();
    const parsed = await parseDocx(source, { preloadFonts: false });
    const sourceZip = await ZipArchive.read(source);
    const documentFile = sourceZip.entry("word/document.xml");
    if (!documentFile) {
      throw new Error("expected word/document.xml");
    }
    const documentXml = await documentFile.text();
    sourceZip.set(
      "word/document.xml",
      documentXml.replace(
        "</w:body>",
        '<foreign:sectPr xmlns:foreign="urn:example:foreign"/></w:body>',
      ),
    );
    parsed.originalBuffer = (
      await sourceZip.generate({ compression: "store" })
    ).buffer;

    await expect(
      repackDocx(parsed, { updateModifiedDate: false }),
    ).resolves.toBeInstanceOf(ArrayBuffer);
  });

  test("counts Strict WordprocessingML section elements in fidelity checks", async () => {
    const source = await createEmptyDocx();
    const parsed = await parseDocx(source, { preloadFonts: false });
    const sourceZip = await ZipArchive.read(source);
    const documentFile = sourceZip.entry("word/document.xml");
    if (!documentFile) {
      throw new Error("expected word/document.xml");
    }
    const documentXml = await documentFile.text();
    sourceZip.set(
      "word/document.xml",
      documentXml.replace(
        "</w:body>",
        '<strict:sectPr xmlns:strict="http://purl.oclc.org/ooxml/wordprocessingml/main"/></w:body>',
      ),
    );
    parsed.originalBuffer = (
      await sourceZip.generate({ compression: "store" })
    ).buffer;

    await expect(
      repackDocx(parsed, { updateModifiedDate: false }),
    ).rejects.toBeInstanceOf(DocxPackageFidelityError);
  });

  test("preserves an explicit false final-section bidi setting across save and reopen", async () => {
    const sourceZip = await ZipArchive.read(await createEmptyDocx());
    const documentFile = sourceZip.entry("word/document.xml");
    if (!documentFile) {
      throw new Error("expected word/document.xml");
    }
    const documentXml = await documentFile.text();
    const explicitLtrXml = documentXml.replace(
      "</w:sectPr>",
      '<w:bidi w:val="0"/></w:sectPr>',
    );
    expect(explicitLtrXml).not.toBe(documentXml);
    sourceZip.set("word/document.xml", explicitLtrXml);

    const parsed = await parseDocx(
      (await sourceZip.generate({ compression: "store" })).buffer,
      {
        preloadFonts: false,
      },
    );
    expect(parsed.package.document.finalSectionProperties?.bidi).toBe(false);

    const saved = await repackDocx(parsed, { updateModifiedDate: false });
    const reopened = await parseDocx(saved, { preloadFonts: false });

    expect(reopened.package.document.finalSectionProperties?.bidi).toBe(false);
    expect(reopened.package.document.sections?.at(-1)?.properties.bidi).toBe(
      false,
    );
  });

  test("preserves clickable image hyperlinks across full save and reopen", async () => {
    // Its paragraphs hold ids, so a save adds none and reopens what it read.
    const parsed = await parseDocx(
      await withParagraphIds(await createHyperlinkedImageFixture()),
      { preloadFonts: false },
    );
    expect(getFirstImage(parsed)).toMatchObject({
      hlinkHref: "https://example.test/guide",
      hlinkRId: "rId6",
    });

    const saved = await repackDocx(parsed, { updateModifiedDate: false });
    const savedZip = await ZipArchive.read(saved);
    expect(await savedZip.entry("word/document.xml")?.text()).toContain(
      '<a:hlinkClick r:id="rId6"/>',
    );

    const reopened = await parseDocx(saved, { preloadFonts: false });
    expect(getFirstImage(reopened)).toMatchObject({
      hlinkHref: "https://example.test/guide",
      hlinkRId: "rId6",
    });
    expect(reopened.package.document.content).toEqual(
      parsed.package.document.content,
    );
  });

  test("writes URI-encoded SVG data URLs as image parts", async () => {
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "run",
                  content: [
                    {
                      type: "drawing",
                      image: {
                        type: "image",
                        src: `data:image/svg+xml;charset=utf-8,${encodeURIComponent(URI_ENCODED_SVG)}`,
                        filename: "shape.svg",
                        alt: "Shape",
                        size: { width: 95_250, height: 95_250 },
                        wrap: { type: "inline" },
                      },
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const result = await createDocx(document);
    const zip = await ZipArchive.read(result);

    expect(await zip.entry("word/media/image1.svg")?.text()).toBe(
      URI_ENCODED_SVG,
    );
    expect(await zip.entry("word/document.xml")?.text()).toContain(
      'r:embed="rId2"',
    );
    expect(await zip.entry("[Content_Types].xml")?.text()).toContain(
      'Extension="svg" ContentType="image/svg+xml"',
    );
  });

  test("reuses the cached source package while preserving later model edits", async () => {
    const sourceZip = await ZipArchive.read(await createHeaderFixture());
    sourceZip.set("word/vbaProject.bin", new Uint8Array([1, 2, 3]));
    const sourceBuffer = (await sourceZip.generate({ compression: "store" }))
      .buffer;
    const document = await parseDocx(sourceBuffer, { preloadFonts: false });

    const firstSave = await createDocx(document);
    expect(
      await (
        await ZipArchive.read(firstSave)
      )
        .entry("word/vbaProject.bin")
        ?.bytes(),
    ).toEqual(new Uint8Array([1, 2, 3]));

    const body = document.package.document.content.at(0);
    if (!body || body.type !== "paragraph") {
      throw new Error("expected a body paragraph");
    }
    const run = body.content.at(0);
    if (!run || run.type !== "run") {
      throw new Error("expected a body run");
    }
    const text = run.content.at(0);
    if (!text || text.type !== "text") {
      throw new Error("expected body text");
    }
    text.text = "Edited after first save";

    const secondSave = await createDocx(document);
    const secondZip = await ZipArchive.read(secondSave);

    expect(await secondZip.entry("word/document.xml")?.text()).toContain(
      "Edited after first save",
    );
    expect(await secondZip.entry("word/vbaProject.bin")?.bytes()).toEqual(
      new Uint8Array([1, 2, 3]),
    );
  });

  test("drops orphan comment references before full repack validation", async () => {
    const originalBuffer = await createHeaderFixture();
    const document: Document = {
      originalBuffer,
      package: {
        document: {
          finalSectionProperties: {},
          content: [
            {
              type: "paragraph",
              content: [{ type: "commentReference", id: 404 }],
            },
          ],
        },
        relationships: new Map(),
      },
    };

    const result = await repackDocx(document, { updateModifiedDate: false });
    const zip = await ZipArchive.read(result);
    const documentXml = await zip.entry("word/document.xml")?.text();

    expect(documentXml).not.toContain("commentReference");
    expect(documentXml).not.toContain('w:id="404"');
  });

  test("uses parser-repaired package buffers for full repack", async () => {
    const originalBuffer = await createHeaderFixture();
    const truncated = truncateAfterEndOfCentralDirectoryCounts(originalBuffer);
    const document = await parseDocx(truncated, { preloadFonts: false });

    expect(document.originalBuffer?.byteLength).toBe(originalBuffer.byteLength);

    const repacked = await repackDocx(document, { updateModifiedDate: false });
    const reparsed = await parseDocx(repacked, { preloadFonts: false });

    expect(reparsed.package.document.content).toHaveLength(1);
  });

  test("registers newly inserted header images in the header relationship part", async () => {
    const originalBuffer = await createHeaderFixture();
    const document: Document = {
      originalBuffer,
      package: {
        document: {
          finalSectionProperties: {
            headerReferences: [{ type: "default", rId: "rId1" }],
          },
          content: [
            {
              type: "paragraph",
              content: [
                { type: "run", content: [{ type: "text", text: "Body" }] },
              ],
            },
          ],
        },
        relationships: new Map([
          [
            "rId1",
            {
              id: "rId1",
              type: RELATIONSHIP_TYPES.header,
              target: "header1.xml",
            },
          ],
        ]),
        headers: new Map([
          [
            "rId1",
            {
              type: "header",
              hdrFtrType: "default",
              content: [
                {
                  type: "paragraph",
                  content: [
                    {
                      type: "run",
                      content: [
                        {
                          type: "drawing",
                          image: {
                            type: "image",
                            rId: "rId_img_123",
                            src: ONE_PIXEL_PNG_DATA_URL,
                            filename: "header.png",
                            alt: "Header image",
                            size: { width: 9525, height: 9525 },
                            wrap: { type: "inline" },
                          },
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        ]),
      },
    };

    const result = await repackDocx(document, { updateModifiedDate: false });
    const zip = await ZipArchive.read(result);
    const headerRels = await zip.entry("word/_rels/header1.xml.rels")?.text();
    const headerXml = await zip.entry("word/header1.xml")?.text();

    expect(headerRels).toContain(`Type="${RELATIONSHIP_TYPES.image}"`);
    expect(headerRels).toContain('Target="media/image1.png"');
    expect(headerXml).toContain('r:embed="rId1"');
    expect(zip.entry("word/media/image1.png")).toBeDefined();
  });

  test("does not repackage existing header images that already have relationships", async () => {
    const originalBuffer = await createHeaderFixture();
    const originalZip = await ZipArchive.read(originalBuffer);
    originalZip.set("word/media/image1.png", new Uint8Array([1, 2, 3, 4]));
    originalZip.set(
      "word/_rels/header1.xml.rels",
      `${XML_DECLARATION}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.image}" Target="media/image1.png"/>
</Relationships>`,
    );
    const sourceBuffer = (await originalZip.generate({ compression: "store" }))
      .buffer;
    const document: Document = {
      originalBuffer: sourceBuffer,
      package: {
        document: {
          finalSectionProperties: {
            headerReferences: [{ type: "default", rId: "rId1" }],
          },
          content: [
            {
              type: "paragraph",
              content: [
                { type: "run", content: [{ type: "text", text: "Body" }] },
              ],
            },
          ],
        },
        relationships: new Map([
          [
            "rId1",
            {
              id: "rId1",
              type: RELATIONSHIP_TYPES.header,
              target: "header1.xml",
            },
          ],
        ]),
        headers: new Map([
          [
            "rId1",
            {
              type: "header",
              hdrFtrType: "default",
              content: [
                {
                  type: "paragraph",
                  content: [
                    {
                      type: "run",
                      content: [
                        {
                          type: "drawing",
                          image: {
                            type: "image",
                            rId: "rId1",
                            src: ONE_PIXEL_PNG_DATA_URL,
                            filename: "image1.png",
                            size: { width: 9525, height: 9525 },
                            wrap: { type: "inline" },
                          },
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        ]),
      },
    };

    const result = await repackDocx(document, { updateModifiedDate: false });
    const zip = await ZipArchive.read(result);
    const headerRels = await zip.entry("word/_rels/header1.xml.rels")?.text();
    const headerXml = await zip.entry("word/header1.xml")?.text();
    const mediaFiles = zip
      .paths()
      .filter((path) => path.startsWith("word/media/"));

    expect(headerRels?.match(/relationships\/image/gu)).toHaveLength(1);
    expect(headerRels).toContain('Target="media/image1.png"');
    expect(headerXml).toContain('r:embed="rId1"');
    expect(mediaFiles).toEqual(["word/media/image1.png"]);
  });

  test("preserves package-referenced images that are not browser-renderable", async () => {
    const originalBuffer = await createAlternateContentImageFixture();
    const doc = await parseDocx(originalBuffer, { preloadFonts: false });

    const result = await repackDocx(doc, { updateModifiedDate: false });
    const zip = await ZipArchive.read(result);
    const documentXml = await zip.entry("word/document.xml")?.text();

    expect(zip.entry("word/media/image1.emf")).toBeDefined();
    expect(documentXml).toContain("<mc:AlternateContent>");
    expect(documentXml).toContain('r:embed="rId5"');
  });

  test("full repack preserves first-section header image references", async () => {
    const originalBuffer = await createMultiSectionFirstHeaderImageFixture();
    const doc = await parseDocx(originalBuffer, { preloadFonts: false });

    const result = await repackDocx(doc, { updateModifiedDate: false });
    const zip = await ZipArchive.read(result);
    const documentXml = await zip.entry("word/document.xml")?.text();
    const headerRelsXml = await zip
      .entry("word/_rels/header1.xml.rels")
      ?.text();

    expect(documentXml).toContain(
      '<w:headerReference w:type="first" r:id="rId11"/>',
    );
    expect(documentXml).toContain("<w:titlePg/>");
    expect(headerRelsXml).toContain('Target="media/image1.png"');
    expect(zip.entry("word/media/image1.png")).toBeDefined();
  });

  // `ST_HdrFtr` is `even`, `default` and `first`; `default` is the odd-page
  // header, so a producer writing `odd` means it. Word opens such a package,
  // the parse boundary reads the value as `default`, and the guard must not
  // read that normalisation as a lost reference.
  test("keeps a header reference whose w:type is outside ST_HdrFtr", async () => {
    const originalBuffer = await createMultiSectionFirstHeaderImageFixture();
    const sourceZip = await ZipArchive.read(originalBuffer);
    const documentXml = await sourceZip.entry("word/document.xml")?.text();
    if (documentXml === undefined) {
      throw new Error("expected word/document.xml");
    }
    sourceZip.set(
      "word/document.xml",
      documentXml.replace(
        'w:type="default" r:id="rId12"',
        'w:type="odd" r:id="rId12"',
      ),
    );
    const doc = await parseDocx(
      (await sourceZip.generate({ compression: "store" })).buffer,
      {
        preloadFonts: false,
      },
    );

    const zip = await ZipArchive.read(
      await repackDocx(doc, { updateModifiedDate: false }),
    );

    expect(await zip.entry("word/document.xml")?.text()).toContain(
      '<w:headerReference w:type="default" r:id="rId12"/>',
    );
    expect(zip.entry("word/header2.xml")).toBeDefined();
  });

  test("fails closed when a repack would still orphan a header reference", async () => {
    const originalBuffer = await createMultiSectionFirstHeaderImageFixture();
    const doc = await parseDocx(originalBuffer, { preloadFonts: false });
    const firstParagraph = doc.package.document.content.find(
      (block) => block.type === "paragraph" && block.sectionProperties,
    );
    if (!firstParagraph || firstParagraph.type !== "paragraph") {
      throw new Error("Expected a section-ending paragraph");
    }
    delete firstParagraph.sectionProperties;

    try {
      await repackDocx(doc, { updateModifiedDate: false });
    } catch (error) {
      expect(error).toBeInstanceOf(DocxPackageFidelityError);
      return;
    }

    throw new Error("Expected repackDocx to reject");
  });

  test("checks every save of a cached source against the source sections", async () => {
    const doc = await parseDocx(
      await createMultiSectionFirstHeaderImageFixture(),
      {
        preloadFonts: false,
      },
    );
    await expect(createDocx(doc)).resolves.toBeInstanceOf(ArrayBuffer);

    const firstParagraph = doc.package.document.content.find(
      (block) => block.type === "paragraph" && block.sectionProperties,
    );
    if (!firstParagraph || firstParagraph.type !== "paragraph") {
      throw new Error("Expected a section-ending paragraph");
    }
    delete firstParagraph.sectionProperties;

    await expect(createDocx(doc)).rejects.toBeInstanceOf(
      DocxPackageFidelityError,
    );
  });

  test("checks every save against a shared baseline buffer's own sections", async () => {
    const baseline = await createMultiSectionFirstHeaderImageFixture();
    const doc = await parseDocx(baseline, { preloadFonts: false });
    // Hosts save a fresh document over one baseline buffer each time.
    await expect(
      repackDocx(
        { ...doc, originalBuffer: baseline },
        { updateModifiedDate: false },
      ),
    ).resolves.toBeInstanceOf(ArrayBuffer);

    const content = doc.package.document.content.map((block) => {
      if (block.type !== "paragraph") {
        return block;
      }
      const copy = { ...block };
      delete copy.sectionProperties;
      return copy;
    });
    const dropped = {
      ...doc,
      originalBuffer: baseline,
      package: {
        ...doc.package,
        document: { ...doc.package.document, content },
      },
    };
    await expect(
      repackDocx(dropped, { updateModifiedDate: false }),
    ).rejects.toBeInstanceOf(DocxPackageFidelityError);
  });

  test.each(["transitional", "strict"])(
    "reference loss guard resolves alternate prefixes in %s XML",
    async (profile) => {
      const zip = await ZipArchive.read(
        await createMultiSectionFirstHeaderImageFixture(),
      );
      const originalXml = await zip.entry("word/document.xml")!.text();
      let xml = originalXml
        .replaceAll("xmlns:w=", "xmlns:word=")
        .replaceAll("w:", "word:")
        .replaceAll("xmlns:r=", "xmlns:rel=")
        .replaceAll("r:id=", "rel:id=");
      if (profile === "strict") {
        xml = xml
          .replaceAll(
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "http://purl.oclc.org/ooxml/wordprocessingml/main",
          )
          .replaceAll(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            "http://purl.oclc.org/ooxml/officeDocument/relationships",
          );
      }
      zip.set("word/document.xml", xml);
      const doc = await parseDocx(
        (await zip.generate({ compression: "store" })).buffer,
        {
          preloadFonts: false,
        },
      );
      const section = doc.package.document.content.find(
        (block) => block.type === "paragraph" && block.sectionProperties,
      );
      if (
        !section ||
        section.type !== "paragraph" ||
        !section.sectionProperties
      )
        throw new Error("Expected section properties");
      expect(
        section.sectionProperties.headerReferences?.length,
      ).toBeGreaterThan(0);
      delete section.sectionProperties.headerReferences;
      await expect(
        repackDocx(doc, { updateModifiedDate: false }),
      ).rejects.toBeInstanceOf(DocxPackageFidelityError);
    },
  );

  test("permits only a reference owned by the exactly resolved section endpoint", async () => {
    const originalBuffer = await createMultiSectionFirstHeaderImageFixture();
    const doc = await parseDocx(originalBuffer, { preloadFonts: false });
    const firstParagraph = doc.package.document.content.find(
      (block) => block.type === "paragraph" && block.sectionProperties,
    );
    if (!firstParagraph || firstParagraph.type !== "paragraph") {
      throw new Error("Expected a section-ending paragraph");
    }
    delete firstParagraph.sectionProperties;

    const resolution = {
      type: "tracked-section-endpoint-removal",
      sourceParagraphEndpointCount: 1,
      expectedParagraphEndpointCount: 0,
      sourceEndpointFingerprint: "source-endpoints",
      expectedEndpointFingerprint: "resolved-endpoints",
      removedReferences: [
        { part: "header", type: "first", relationshipId: "rId11" },
      ],
    } as const satisfies TrackedSectionEndpointRemoval;
    const saved = await repackAfterTrackedSectionEndpointRemoval({
      document: doc,
      resolution,
    });
    const savedZip = await ZipArchive.read(saved);
    const savedXml = await savedZip.entry("word/document.xml")?.text();

    expect(savedXml).not.toContain("rId11");
    expect(savedZip.entry("word/header1.xml")).toBeDefined();
  });

  test("consumes an internal section-removal allowance in one repack call", async () => {
    const originalBuffer = await createMultiSectionFirstHeaderImageFixture();
    const doc = await parseDocx(originalBuffer, { preloadFonts: false });
    const firstParagraph = doc.package.document.content.find(
      (block) => block.type === "paragraph" && block.sectionProperties,
    );
    if (!firstParagraph || firstParagraph.type !== "paragraph") {
      throw new Error("Expected a section-ending paragraph");
    }
    delete firstParagraph.sectionProperties;

    await expect(
      withTrackedSectionEndpointRemoval({
        document: doc,
        resolution: {
          type: "tracked-section-endpoint-removal",
          sourceParagraphEndpointCount: 1,
          expectedParagraphEndpointCount: 0,
          sourceEndpointFingerprint: "source-endpoints",
          expectedEndpointFingerprint: "resolved-endpoints",
          removedReferences: [
            { part: "header", type: "first", relationshipId: "rId11" },
          ],
        },
        repack: async () => {
          await repackDocx(doc, { updateModifiedDate: false });
          return repackDocx(doc, { updateModifiedDate: false });
        },
      }),
    ).rejects.toBeInstanceOf(DocxPackageFidelityError);

    // The failed scope must not leave an allowance behind for an ordinary
    // public repack of the same document object.
    await expect(
      repackDocx(doc, { updateModifiedDate: false }),
    ).rejects.toBeInstanceOf(DocxPackageFidelityError);

    // Stable tracker evidence may authorize a later save, but that save gets a
    // fresh one-call scope rather than reusing state from the failed call.
    await expect(
      repackAfterTrackedSectionEndpointRemoval({
        document: doc,
        resolution: {
          type: "tracked-section-endpoint-removal",
          sourceParagraphEndpointCount: 1,
          expectedParagraphEndpointCount: 0,
          sourceEndpointFingerprint: "source-endpoints",
          expectedEndpointFingerprint: "resolved-endpoints",
          removedReferences: [
            { part: "header", type: "first", relationshipId: "rId11" },
          ],
        },
      }),
    ).resolves.toBeInstanceOf(ArrayBuffer);
  });

  test("fails closed when serialized section loss exceeds a tracked-resolution allowance", async () => {
    const originalBuffer = await createMultiSectionFirstHeaderImageFixture();
    const doc = await parseDocx(originalBuffer, { preloadFonts: false });
    const firstParagraph = doc.package.document.content.find(
      (block) => block.type === "paragraph" && block.sectionProperties,
    );
    if (!firstParagraph || firstParagraph.type !== "paragraph") {
      throw new Error("Expected a section-ending paragraph");
    }
    delete firstParagraph.sectionProperties;
    delete doc.package.document.finalSectionProperties;

    await expect(
      repackAfterTrackedSectionEndpointRemoval({
        document: doc,
        resolution: {
          type: "tracked-section-endpoint-removal",
          sourceParagraphEndpointCount: 1,
          expectedParagraphEndpointCount: 0,
          sourceEndpointFingerprint: "source-endpoints",
          expectedEndpointFingerprint: "resolved-endpoints",
          removedReferences: [
            { part: "header", type: "first", relationshipId: "rId11" },
          ],
        },
      }),
    ).rejects.toBeInstanceOf(DocxPackageFidelityError);
  });

  test("does not let one removed endpoint excuse a shared reference on a surviving endpoint", async () => {
    const originalBuffer = await createMultiSectionFirstHeaderImageFixture();
    const originalZip = await ZipArchive.read(originalBuffer);
    const originalXml = await originalZip.entry("word/document.xml")?.text();
    if (!originalXml) {
      throw new Error("Expected document XML");
    }
    originalZip.set(
      "word/document.xml",
      originalXml.replace(
        '<w:headerReference w:type="default" r:id="rId12"/>',
        '<w:headerReference w:type="first" r:id="rId11"/>',
      ),
    );
    const sharedReferenceBuffer = (
      await originalZip.generate({ compression: "store" })
    ).buffer;
    const doc = await parseDocx(sharedReferenceBuffer, { preloadFonts: false });
    const firstParagraph = doc.package.document.content.find(
      (block) => block.type === "paragraph" && block.sectionProperties,
    );
    if (!firstParagraph || firstParagraph.type !== "paragraph") {
      throw new Error("Expected a section-ending paragraph");
    }
    delete firstParagraph.sectionProperties;
    if (!doc.package.document.finalSectionProperties) {
      throw new Error("Expected final section properties");
    }
    delete doc.package.document.finalSectionProperties.headerReferences;

    await expect(
      repackAfterTrackedSectionEndpointRemoval({
        document: doc,
        resolution: {
          type: "tracked-section-endpoint-removal",
          sourceParagraphEndpointCount: 1,
          expectedParagraphEndpointCount: 0,
          sourceEndpointFingerprint: "source-endpoints",
          expectedEndpointFingerprint: "resolved-endpoints",
          removedReferences: [
            { part: "header", type: "first", relationshipId: "rId11" },
          ],
        },
      }),
    ).rejects.toBeInstanceOf(DocxPackageFidelityError);
  });

  test("selective save preserves first-section header image references", async () => {
    const originalBuffer = await createMultiSectionFirstHeaderImageFixture();
    const doc = await parseDocx(originalBuffer, { preloadFonts: false });

    const result = await attemptSelectiveSave(doc, originalBuffer, {
      changedParaIds: new Set(),
      structuralChange: false,
      hasUntrackedChanges: false,
    });
    expect(result).not.toBeNull();
    if (!result) {
      throw new Error("Expected selective save result");
    }

    const zip = await ZipArchive.read(result);
    const documentXml = await zip.entry("word/document.xml")?.text();
    const headerRelsXml = await zip
      .entry("word/_rels/header1.xml.rels")
      ?.text();

    expect(documentXml).toContain(
      '<w:headerReference w:type="first" r:id="rId11"/>',
    );
    expect(documentXml).toContain("<w:titlePg/>");
    expect(headerRelsXml).toContain('Target="media/image1.png"');
    expect(zip.entry("word/media/image1.png")).toBeDefined();
  });
});

describe("createDocx style numbering references", () => {
  const styleNumberingDocument = (styleNumId: number): Document => ({
    package: {
      document: {
        finalSectionProperties: {},
        content: [{ type: "paragraph", content: [] }],
      },
      styles: {
        styles: [
          {
            styleId: "NumberedHeading",
            type: "paragraph",
            pPr: { numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }) },
          },
          {
            styleId: "UnnumberedHeading",
            type: "paragraph",
            basedOn: "NumberedHeading",
            pPr: { numPr: paragraphNumberingFromSlots({ numId: styleNumId }) },
          },
        ],
      },
      numbering: {
        abstractNums: [
          {
            abstractNumId: 0,
            levels: [{ ilvl: 0, numFmt: "decimal", lvlText: "%1." }],
          },
        ],
        nums: [{ numId: 1, abstractNumId: 0 }],
      },
    },
  });

  test("keeps the numId 0 sentinel that switches inherited numbering off", async () => {
    const zip = await ZipArchive.read(
      await createDocx(styleNumberingDocument(0)),
    );
    const stylesXml = await zip.entry("word/styles.xml")?.text();

    // Dropping the <w:numPr> would hand the style its parent's numbering back.
    expect(stylesXml).toContain(
      '<w:style w:type="paragraph" w:styleId="UnnumberedHeading"><w:name w:val="UnnumberedHeading"/>' +
        '<w:basedOn w:val="NumberedHeading"/><w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style>',
    );
  });

  test("rejects a style reference to a numbering definition that does not exist", async () => {
    await expect(createDocx(styleNumberingDocument(7))).rejects.toThrow(
      "Style references missing numbering definition 7",
    );
  });

  /** A `w:num` whose `w:abstractNum` is missing: it defines no levels. */
  const brokenNumbering = { numId: 7, abstractNumId: 9 };

  test("rejects a style reference whose abstract numbering definition is missing", async () => {
    const document = styleNumberingDocument(7);
    document.package.numbering?.nums.push(brokenNumbering);

    await expect(createDocx(document)).rejects.toThrow(
      "Numbering definition 7 defines no level",
    );
  });

  test("accepts a style reference whose full level override stands without its abstract", async () => {
    const document = styleNumberingDocument(7);
    document.package.numbering?.nums.push({
      ...brokenNumbering,
      levelOverrides: [
        { ilvl: 0, lvl: { ilvl: 0, numFmt: "upperRoman", lvlText: "%1." } },
      ],
    });

    const zip = await ZipArchive.read(await createDocx(document));
    expect(await zip.entry("word/styles.xml")?.text()).toContain(
      '<w:numId w:val="7"/>',
    );
  });

  test("saves a numbering definition no style references, broken or not", async () => {
    const document = styleNumberingDocument(0);
    document.package.numbering?.nums.push(brokenNumbering);

    const zip = await ZipArchive.read(await createDocx(document));

    expect(await zip.entry("word/numbering.xml")?.text()).toContain(
      '<w:num w:numId="7">',
    );
  });
});

/**
 * The repack guard reads both directions of the section count.
 *
 * It refused a save that dropped a section from the day it was written, and
 * said nothing about one that added a section, which is why a split paragraph's
 * duplicated `w:sectPr` reached the file without anything noticing. Adding a
 * section is legitimate — the editor inserts breaks — so the two are told apart
 * by the record: two carriers over one `SectionProperties` object are one
 * section's split halves, two carriers over two objects are two sections.
 */
describe("the section count a repack may write", () => {
  const bodyParagraphs = (doc: Document) =>
    doc.package.document.content.filter((block) => block.type === "paragraph");

  const sectionCarriers = (doc: Document) =>
    bodyParagraphs(doc).filter(
      (paragraph) => paragraph.sectionProperties !== undefined,
    );

  const countSectPr = (xml: string) =>
    [...xml.matchAll(/<w:sectPr[\s/>]/gu)].length;

  const documentXmlOf = async (buffer: ArrayBuffer) => {
    const zip = await ZipArchive.read(buffer);
    const file = zip.entry("word/document.xml");
    if (!file) {
      throw new Error("expected word/document.xml");
    }
    return file.text();
  };

  test("refuses a save whose second carrier is the first one's split half", async () => {
    const doc = await parseDocx(
      await createMultiSectionFirstHeaderImageFixture(),
      {
        preloadFonts: false,
      },
    );
    const paragraphs = bodyParagraphs(doc);
    const [carrier, follower] = paragraphs;
    if (!carrier || !follower || carrier.sectionProperties === undefined) {
      throw new Error(
        "Expected a section-ending paragraph followed by an ordinary one",
      );
    }
    // Exactly the model the save leg built before the split fix: ProseMirror
    // copied the node's attrs, so both halves came back holding one record, and
    // both were written.
    follower.sectionProperties = carrier.sectionProperties;

    try {
      await repackDocx(doc, { updateModifiedDate: false });
    } catch (error) {
      expect(error).toBeInstanceOf(DocxDuplicateSectionCarrierError);
      expect(error).toMatchObject({
        paraId: "3BB00001",
        carrierIndex: 1,
        duplicatesCarrierIndex: 0,
      });
      return;
    }

    throw new Error(
      "Expected repackDocx to refuse a duplicated section carrier",
    );
  });

  test("refuses a duplicate even when a separate deletion keeps the count equal", async () => {
    const doc = await parseDocx(
      await createMultiSectionFirstHeaderImageFixture(),
      {
        preloadFonts: false,
      },
    );
    const [carrier, follower] = bodyParagraphs(doc);
    if (!carrier || !follower || carrier.sectionProperties === undefined) {
      throw new Error(
        "Expected a section-ending paragraph followed by an ordinary one",
      );
    }
    follower.sectionProperties = carrier.sectionProperties;
    doc.package.document.finalSectionProperties = undefined;

    await expect(
      repackDocx(doc, { updateModifiedDate: false }),
    ).rejects.toBeInstanceOf(DocxDuplicateSectionCarrierError);
  });

  test("refuses a final section record reused by a paragraph carrier", async () => {
    const doc = await parseDocx(
      await createMultiSectionFirstHeaderImageFixture(),
      {
        preloadFonts: false,
      },
    );
    const carrier = bodyParagraphs(doc).at(0);
    const finalSectionProperties = doc.package.document.finalSectionProperties;
    if (!carrier || finalSectionProperties === undefined) {
      throw new Error("Expected a paragraph carrier and final section record");
    }
    carrier.sectionProperties = finalSectionProperties;

    await expect(
      repackDocx(doc, { updateModifiedDate: false }),
    ).rejects.toThrow(/final section record from a paragraph carrier twice/u);
  });

  test("writes a section the editor actually added", async () => {
    const original = await createMultiSectionFirstHeaderImageFixture();
    const doc = await parseDocx(original, { preloadFonts: false });
    const follower = bodyParagraphs(doc)[1];
    if (!follower) {
      throw new Error("Expected a second body paragraph");
    }
    // What inserting a break mints: this paragraph's own record.
    follower.sectionProperties = { sectionStart: "nextPage" };
    expect(sectionCarriers(doc)).toHaveLength(2);

    const repacked = await repackDocx(doc, { updateModifiedDate: false });

    expect(countSectPr(await documentXmlOf(repacked))).toBe(
      countSectPr(await documentXmlOf(original)) + 1,
    );
  });

  test("refuses a gain the package would not state in full", async () => {
    const original = await createMultiSectionFirstHeaderImageFixture();
    const doc = await parseDocx(original, { preloadFonts: false });
    const second = bodyParagraphs(doc)[1];
    if (!second) {
      throw new Error("Expected a second body paragraph");
    }
    second.sectionProperties = { sectionStart: "nextPage" };
    // A record `serializeSectionProperties` fails closed on: it writes nothing
    // rather than a `w:sectPr` missing what the record holds. The package then
    // states three sections where the editor holds four, and the count against
    // the original still reads as a gain, so the drop guard never sees it.
    doc.package.document.content.push({
      type: "paragraph",
      content: [],
      sectionProperties: { endnotePr: {} },
    });

    await expect(
      repackDocx(doc, { updateModifiedDate: false }),
    ).rejects.toThrow(/would write 3 sections where the editor holds 4/u);
  });
});

describe("the parts a save writes", () => {
  const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
  const PART = "word/extra.xml";
  const saveWith = async (source: string | undefined, written: string) => {
    const zip = await ZipArchive.read(await createEmptyDocx());
    if (source !== undefined) zip.set(PART, source);
    const read = await ZipArchive.read(await zip.generate());
    return applyUpdatesToZip(read, new Map([[PART, written]]));
  };

  test("bind every prefix they use or a compatibility list names", async () => {
    for (const written of [
      "<root><x:child/></root>",
      '<root x:attribute="1"/>',
      `<root xmlns:mc="${MC}" mc:Ignorable="x"/>`,
      `<root xmlns:mc="${MC}"><child mc:MustUnderstand="x"/></root>`,
    ])
      await expect(saveWith(undefined, written)).rejects.toThrow(
        DocxPackageFidelityError,
      );
    await expect(
      saveWith(
        undefined,
        `<root xmlns:mc="${MC}" xmlns:x="urn:x" mc:Ignorable="x"><x:child/></root>`,
      ),
    ).resolves.toBeInstanceOf(ArrayBuffer);
  });

  test("carry over an issue the part already had, and refuse a new one", async () => {
    const source = "<root><x:child/></root>";
    await expect(
      saveWith(source, "<root><x:child/><kept/></root>"),
    ).resolves.toBeInstanceOf(ArrayBuffer);
    await expect(
      saveWith(source, "<root><y:added/><x:child/></root>"),
    ).rejects.toThrow(/unbound namespace prefix y/u);
    // The carried issue comes first, and the new one is still refused.
    await expect(
      saveWith(source, "<root><x:child/><y:added/></root>"),
    ).rejects.toThrow(/unbound namespace prefix y/u);
  });

  test("read a compatibility list as XML decodes it", async () => {
    await expect(
      saveWith(
        undefined,
        `<root xmlns:mc="${MC}" xmlns:x="urn:x" xmlns:y="urn:y" mc:Ignorable="x&#x20;y&#9;x"/>`,
      ),
    ).resolves.toBeInstanceOf(ArrayBuffer);
  });
});
