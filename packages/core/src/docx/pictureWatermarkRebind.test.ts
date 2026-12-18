/**
 * Per-header picture-watermark relationship rebinding.
 *
 * A picture watermark's `imageRId` is local to each header part's own rels.
 * Propagating one watermark across headers (setDocumentWatermark) or onto a
 * coverage-created header leaves sibling headers referencing an rId that does
 * not resolve in their rels, producing a broken `<v:imagedata r:id>`. The
 * save-time rebind pass gives each header a relationship to the shared media in
 * its own rels (reusing or minting), without duplicating the image bytes.
 *
 * eigenpal/docx-editor#684 (OOXML watermark fidelity), BUG1.
 */
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";
import { base64ToBytes } from "@stll/utf8-boundaries";

import { fixtureRelationshipId } from "../../../../test/relationshipId";
import { getDocumentWatermark, setDocumentWatermark } from "../watermark";
import { withParagraphIds } from "./__tests__/paragraphIds";
import {
  canReplayHeaderFooterVerbatim,
  getHeaderFooterVerbatimXml,
} from "./headerFooterVerbatim";
import { parseDocx } from "./parser";
import { RELATIONSHIP_TYPES } from "./relsParser";
import { createEmptyDocx, repackDocx, validateDocx } from "./rezip";
import { attemptSelectiveSave } from "./selectiveSave";

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const ONE_PIXEL_PNG_BASE64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII=";

// A two-header DOCX whose picture watermark lives only in header1's rels.
async function twoHeaderPictureWatermarkDocx(): Promise<ArrayBuffer> {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${XML}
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
    `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/>
</Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId10" Type="${RELATIONSHIP_TYPES.header}" Target="header1.xml"/>
  <Relationship Id="rId11" Type="${RELATIONSHIP_TYPES.header}" Target="header2.xml"/>
</Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `${XML}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>body</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId10"/>
      <w:headerReference w:type="even" r:id="rId11"/>
      <w:pgSz w:w="12240" w:h="15840"/>
    </w:sectPr>
  </w:body>
</w:document>`,
  );
  // header1 owns the picture watermark and the image relationship.
  zip.set(
    "word/header1.xml",
    `${XML}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p><w:r><w:pict><v:shape id="WordPictureWatermark1" type="#_x0000_t75" style="position:absolute;width:300pt;height:400pt"><v:imagedata r:id="rIdImg" o:title=""/></v:shape></w:pict></w:r></w:p>
</w:hdr>`,
  );
  zip.set(
    "word/_rels/header1.xml.rels",
    `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg" Type="${RELATIONSHIP_TYPES.image}" Target="media/image1.png"/>
</Relationships>`,
  );
  zip.set(
    "word/header2.xml",
    `${XML}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>even</w:t></w:r></w:p></w:hdr>`,
  );
  zip.set("word/media/image1.png", base64ToBytes(ONE_PIXEL_PNG_BASE64));
  zip.set(
    "word/styles.xml",
    `${XML}
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>`,
  );
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
}

const countMediaImages = async (zip: ZipArchive): Promise<number> =>
  zip.paths().filter((p) => /^word\/media\/image/u.test(p)).length;

describe("picture watermark relationship rebinding (eigenpal #684)", () => {
  test("keeps an untouched picture watermark header byte-stable after save and reopen", async () => {
    // Every paragraph holds an id, as the editor's ingest reads it, so a save
    // adds none to a header it leaves alone.
    const doc = await parseDocx(
      await withParagraphIds(await twoHeaderPictureWatermarkDocx()),
      { preloadFonts: false },
    );
    const header = doc.package.headers?.get("rId10");
    expect(header).toBeDefined();
    if (!header) {
      return;
    }
    const sourceXml = getHeaderFooterVerbatimXml(header);

    expect(sourceXml).toBeDefined();
    expect(canReplayHeaderFooterVerbatim(header)).toBe(true);
    const out = await repackDocx(doc, { updateModifiedDate: false });
    const outZip = await ZipArchive.read(out);
    expect(await outZip.entry("word/header1.xml")?.text()).toBe(sourceXml);

    const reopened = await parseDocx(out, { preloadFonts: false });
    const reopenedHeader = reopened.package.headers?.get("rId10");
    expect(reopenedHeader).toBeDefined();
    if (!reopenedHeader) {
      return;
    }
    expect(reopenedHeader.rawWatermarkXml).toBe(header.rawWatermarkXml);
    expect(getHeaderFooterVerbatimXml(reopenedHeader)).toBe(sourceXml);
  });

  test("setDocumentWatermark spans multiple headers without throwing and clones per header", async () => {
    const doc = await parseDocx(await twoHeaderPictureWatermarkDocx(), {
      preloadFonts: false,
    });
    expect(doc.package.headers?.size).toBe(2);

    const next = setDocumentWatermark(doc, {
      kind: "picture",
      imageRId: "rIdImg",
    });

    const headers = [...(next.package.headers?.values() ?? [])];
    expect(headers).toHaveLength(2);
    expect(headers.every((h) => h.watermark?.kind === "picture")).toBe(true);
    // Distinct objects so per-header rId rebinding cannot leak across headers.
    expect(headers[0]!.watermark).not.toBe(headers[1]!.watermark);
  });

  test("repack rebinds the sibling header's image rId to the shared media", async () => {
    const original = await twoHeaderPictureWatermarkDocx();
    const doc = await parseDocx(original, { preloadFonts: false });

    const watermark = getDocumentWatermark(doc);
    expect(watermark?.kind).toBe("picture");

    // Propagate the picture watermark to every header part.
    const withWatermark = setDocumentWatermark(doc, watermark);
    const out = await repackDocx(withWatermark, { updateModifiedDate: false });

    expect((await validateDocx(out)).valid).toBe(true);

    const zip = await ZipArchive.read(out);
    // No duplicate media: both headers share the single image part.
    expect(await countMediaImages(zip)).toBe(1);

    const header2Rels = await zip.entry("word/_rels/header2.xml.rels")!.text();
    expect(header2Rels).toContain('Target="media/image1.png"');

    // header2's imagedata rId must resolve in header2's own rels.
    const header2Xml = await zip.entry("word/header2.xml")!.text();
    const usedRId = /<v:imagedata[^>]*\br:id="(?<rid>[^"]+)"/u.exec(header2Xml)
      ?.groups?.["rid"];
    expect(usedRId).toBeDefined();
    expect(header2Rels).toContain(`Id="${usedRId}"`);
  });

  test("resolves the image target from a raw-replay (non-pending) source header", async () => {
    const original = await twoHeaderPictureWatermarkDocx();
    const doc = await parseDocx(original, { preloadFonts: false });

    // header1 (rId10) keeps its raw VML — so it is NOT pending — while header2
    // gets a model-driven picture watermark pointing at header1's image rId.
    // The rebind must still find the target by scanning the non-pending header.
    const header2 = doc.package.headers?.get("rId11");
    expect(header2).toBeDefined();
    if (header2) {
      header2.watermark = { kind: "picture", imageRId: "rIdImg" };
    }

    const out = await repackDocx(doc, { updateModifiedDate: false });
    expect((await validateDocx(out)).valid).toBe(true);

    const zip = await ZipArchive.read(out);
    expect(await countMediaImages(zip)).toBe(1);
    const header2Rels = await zip.entry("word/_rels/header2.xml.rels")!.text();
    expect(header2Rels).toContain('Target="media/image1.png"');
  });

  test("selective save bails for a single-header model-driven picture watermark", async () => {
    const base = await createEmptyDocx();
    const doc = await parseDocx(base, { preloadFonts: false });
    doc.package.headers = new Map([
      [
        "rId1",
        {
          type: "header",
          hdrFtrType: "default",
          content: [],
          watermark: { kind: "picture", imageRId: "rIdX" },
        },
      ],
    ]);

    const result = await attemptSelectiveSave(doc, base, {
      changedParaIds: new Set(),
      structuralChange: false,
      hasUntrackedChanges: false,
    });
    expect(result).toBeNull();
  });

  test("rebinds a sibling header whose rId resolves to a different image", async () => {
    // header2 already has rId "rIdImg" pointing at its own logo. The propagated
    // watermark also carries "rIdImg" (header1's), which means the watermark
    // image — not header2's logo. The rebind must point header2 at the
    // watermark media, not skip because the id happens to resolve locally.
    const zip = new ZipArchive();
    zip.set(
      "[Content_Types].xml",
      `${XML}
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
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/>
</Relationships>`,
    );
    zip.set(
      "word/_rels/document.xml.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId10" Type="${RELATIONSHIP_TYPES.header}" Target="header1.xml"/>
  <Relationship Id="rId11" Type="${RELATIONSHIP_TYPES.header}" Target="header2.xml"/>
</Relationships>`,
    );
    zip.set(
      "word/document.xml",
      `${XML}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body><w:p><w:r><w:t>x</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId10"/>
      <w:headerReference w:type="even" r:id="rId11"/>
    </w:sectPr>
  </w:body>
</w:document>`,
    );
    zip.set(
      "word/header1.xml",
      `${XML}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p><w:r><w:pict><v:shape id="WordPictureWatermark1" type="#_x0000_t75" style="position:absolute;width:300pt;height:400pt"><v:imagedata r:id="rIdImg" o:title=""/></v:shape></w:pict></w:r></w:p>
</w:hdr>`,
    );
    zip.set(
      "word/_rels/header1.xml.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg" Type="${RELATIONSHIP_TYPES.image}" Target="media/watermark.png"/>
</Relationships>`,
    );
    zip.set(
      "word/header2.xml",
      `${XML}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>even</w:t></w:r></w:p></w:hdr>`,
    );
    // header2 already uses rIdImg for a DIFFERENT image (its own logo).
    zip.set(
      "word/_rels/header2.xml.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg" Type="${RELATIONSHIP_TYPES.image}" Target="media/logo.png"/>
</Relationships>`,
    );
    zip.set("word/media/watermark.png", base64ToBytes(ONE_PIXEL_PNG_BASE64));
    zip.set("word/media/logo.png", base64ToBytes(ONE_PIXEL_PNG_BASE64));
    zip.set(
      "word/styles.xml",
      `${XML}
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>`,
    );
    const original = (await zip.generate({ compression: "store" })).buffer;

    const doc = await parseDocx(original, { preloadFonts: false });
    const out = await repackDocx(
      setDocumentWatermark(doc, getDocumentWatermark(doc)),
      {
        updateModifiedDate: false,
      },
    );
    expect((await validateDocx(out)).valid).toBe(true);

    const outZip = await ZipArchive.read(out);
    const header2Xml = await outZip.entry("word/header2.xml")!.text();
    const usedRId = /<v:imagedata[^>]*\br:id="(?<rid>[^"]+)"/u.exec(header2Xml)
      ?.groups?.["rid"];
    expect(usedRId).toBeDefined();
    const header2Rels = await outZip
      .entry("word/_rels/header2.xml.rels")!
      .text();
    // The watermark in header2 must resolve to the watermark image, not the logo.
    expect(header2Rels).toMatch(
      new RegExp(`Id="${usedRId}"[^>]*Target="media/watermark.png"`, "u"),
    );
  });

  test("writes a subdirectory header's image relationship to the correct rels path", async () => {
    // A header part in a subdirectory keeps its rels at
    // word/headers/_rels/header1.xml.rels, not a flattened word/_rels/...
    const zip = new ZipArchive();
    zip.set(
      "[Content_Types].xml",
      `${XML}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/headers/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>`,
    );
    zip.set(
      "_rels/.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/>
</Relationships>`,
    );
    zip.set(
      "word/_rels/document.xml.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId10" Type="${RELATIONSHIP_TYPES.header}" Target="headers/header1.xml"/>
</Relationships>`,
    );
    zip.set(
      "word/document.xml",
      `${XML}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body><w:p><w:r><w:t>x</w:t></w:r></w:p>
    <w:sectPr><w:headerReference w:type="default" r:id="rId10"/></w:sectPr>
  </w:body>
</w:document>`,
    );
    zip.set(
      "word/headers/header1.xml",
      `${XML}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>hdr</w:t></w:r></w:p></w:hdr>`,
    );
    zip.set(
      "word/styles.xml",
      `${XML}
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>`,
    );
    const original = (await zip.generate({ compression: "store" })).buffer;

    const doc = await parseDocx(original, { preloadFonts: false });
    // Insert a new (data-URL) image into the subdirectory header.
    const header = doc.package.headers?.get("rId10");
    expect(header).toBeDefined();
    if (header) {
      header.content = [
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
                    rId: fixtureRelationshipId("rId_img_1"),
                    src: `data:image/png;base64,${ONE_PIXEL_PNG_BASE64}`,
                    filename: "h.png",
                    size: { width: 9525, height: 9525 },
                    wrap: { type: "inline" },
                  },
                },
              ],
            },
          ],
        },
      ];
    }

    const out = await repackDocx(doc, { updateModifiedDate: false });
    const outZip = await ZipArchive.read(out);
    const paths = outZip.paths();
    // The image relationship landed in the subdirectory rels part...
    const subdirRels = await outZip
      .entry("word/headers/_rels/header1.xml.rels")
      ?.text();
    expect(subdirRels).toBeDefined();
    expect(subdirRels).toContain(`Type="${RELATIONSHIP_TYPES.image}"`);
    // Target is relative to word/headers/, so the media (word/media/...) is up one.
    expect(subdirRels).toMatch(/Target="\.\.\/media\/image\d+\.png"/u);
    expect(subdirRels).not.toMatch(/Target="media\/image\d+\.png"/u);
    // ...not the flattened, unattached path.
    expect(paths).not.toContain("word/_rels/headers/header1.xml.rels");
  });

  test("rebinds a subdirectory header with a target relative to that header", async () => {
    // header1 (root) owns the watermark image; header2 lives in a subdirectory.
    // The rebound relationship target must be relative to header2's part
    // (../media/...), or Word resolves it under word/headers/.
    const zip = new ZipArchive();
    zip.set(
      "[Content_Types].xml",
      `${XML}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/headers/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>`,
    );
    zip.set(
      "_rels/.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/>
</Relationships>`,
    );
    zip.set(
      "word/_rels/document.xml.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId10" Type="${RELATIONSHIP_TYPES.header}" Target="header1.xml"/>
  <Relationship Id="rId11" Type="${RELATIONSHIP_TYPES.header}" Target="headers/header2.xml"/>
</Relationships>`,
    );
    zip.set(
      "word/document.xml",
      `${XML}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body><w:p><w:r><w:t>x</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId10"/>
      <w:headerReference w:type="even" r:id="rId11"/>
    </w:sectPr>
  </w:body>
</w:document>`,
    );
    zip.set(
      "word/header1.xml",
      `${XML}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p><w:r><w:pict><v:shape id="WordPictureWatermark1" type="#_x0000_t75" style="position:absolute;width:300pt;height:400pt"><v:imagedata r:id="rIdImg" o:title=""/></v:shape></w:pict></w:r></w:p>
</w:hdr>`,
    );
    zip.set(
      "word/_rels/header1.xml.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg" Type="${RELATIONSHIP_TYPES.image}" Target="media/watermark.png"/>
</Relationships>`,
    );
    zip.set(
      "word/headers/header2.xml",
      `${XML}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>even</w:t></w:r></w:p></w:hdr>`,
    );
    zip.set("word/media/watermark.png", base64ToBytes(ONE_PIXEL_PNG_BASE64));
    zip.set(
      "word/styles.xml",
      `${XML}
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>`,
    );
    const original = (await zip.generate({ compression: "store" })).buffer;

    const doc = await parseDocx(original, { preloadFonts: false });
    const out = await repackDocx(
      setDocumentWatermark(doc, getDocumentWatermark(doc)),
      {
        updateModifiedDate: false,
      },
    );
    expect((await validateDocx(out)).valid).toBe(true);

    const outZip = await ZipArchive.read(out);
    const header2Rels = await outZip
      .entry("word/headers/_rels/header2.xml.rels")!
      .text();
    // Relative to word/headers/, the shared media is one level up.
    expect(header2Rels).toContain('Target="../media/watermark.png"');
    expect(header2Rels).not.toContain('Target="media/watermark.png"');
  });

  test("leaves an external (linked) picture watermark relationship intact", async () => {
    const zip = new ZipArchive();
    zip.set(
      "[Content_Types].xml",
      `${XML}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>`,
    );
    zip.set(
      "_rels/.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/>
</Relationships>`,
    );
    zip.set(
      "word/_rels/document.xml.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId10" Type="${RELATIONSHIP_TYPES.header}" Target="header1.xml"/>
</Relationships>`,
    );
    zip.set(
      "word/document.xml",
      `${XML}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body><w:p><w:r><w:t>x</w:t></w:r></w:p>
    <w:sectPr><w:headerReference w:type="default" r:id="rId10"/></w:sectPr>
  </w:body>
</w:document>`,
    );
    zip.set(
      "word/header1.xml",
      `${XML}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p><w:r><w:pict><v:shape id="WordPictureWatermark1" type="#_x0000_t75" style="position:absolute;width:300pt;height:400pt"><v:imagedata r:id="rIdImg" o:title=""/></v:shape></w:pict></w:r></w:p>
</w:hdr>`,
    );
    // The watermark image is a LINKED (external) relationship — a URL target.
    zip.set(
      "word/_rels/header1.xml.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg" Type="${RELATIONSHIP_TYPES.image}" Target="https://example.com/wm.png" TargetMode="External"/>
</Relationships>`,
    );
    zip.set(
      "word/styles.xml",
      `${XML}
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>`,
    );
    const original = (await zip.generate({ compression: "store" })).buffer;

    const doc = await parseDocx(original, { preloadFonts: false });
    // The external target is anchored as the URL, not a package path.
    const wm = getDocumentWatermark(doc);
    expect(wm?.kind).toBe("picture");
    if (wm?.kind === "picture") {
      expect(wm.imageTarget).toBe("https://example.com/wm.png");
      expect(wm.imageTargetExternal).toBe(true);
    }

    const out = await repackDocx(setDocumentWatermark(doc, wm), {
      updateModifiedDate: false,
    });
    expect((await validateDocx(out)).valid).toBe(true);

    const outZip = await ZipArchive.read(out);
    const rels = await outZip.entry("word/_rels/header1.xml.rels")!.text();
    // The external relationship is preserved, not rewritten into a bogus
    // internal "../https:/..." target.
    expect(rels).toContain('Target="https://example.com/wm.png"');
    expect(rels).toContain('TargetMode="External"');
    expect(rels).not.toContain("../https");
  });

  test("propagates an external picture watermark to sibling headers", async () => {
    const zip = new ZipArchive();
    zip.set(
      "[Content_Types].xml",
      `${XML}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>`,
    );
    zip.set(
      "_rels/.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="${RELATIONSHIP_TYPES.officeDocument}" Target="word/document.xml"/>
</Relationships>`,
    );
    zip.set(
      "word/_rels/document.xml.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId10" Type="${RELATIONSHIP_TYPES.header}" Target="header1.xml"/>
  <Relationship Id="rId11" Type="${RELATIONSHIP_TYPES.header}" Target="header2.xml"/>
</Relationships>`,
    );
    zip.set(
      "word/document.xml",
      `${XML}
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body><w:p><w:r><w:t>x</w:t></w:r></w:p>
    <w:sectPr>
      <w:headerReference w:type="default" r:id="rId10"/>
      <w:headerReference w:type="even" r:id="rId11"/>
    </w:sectPr>
  </w:body>
</w:document>`,
    );
    zip.set(
      "word/header1.xml",
      `${XML}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:p><w:r><w:pict><v:shape id="WordPictureWatermark1" type="#_x0000_t75" style="position:absolute;width:300pt;height:400pt"><v:imagedata r:id="rIdImg" o:title=""/></v:shape></w:pict></w:r></w:p>
</w:hdr>`,
    );
    zip.set(
      "word/_rels/header1.xml.rels",
      `${XML}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdImg" Type="${RELATIONSHIP_TYPES.image}" Target="https://example.com/wm.png" TargetMode="External"/>
</Relationships>`,
    );
    zip.set(
      "word/header2.xml",
      `${XML}
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>even</w:t></w:r></w:p></w:hdr>`,
    );
    zip.set(
      "word/styles.xml",
      `${XML}
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>`,
    );
    const original = (await zip.generate({ compression: "store" })).buffer;

    const doc = await parseDocx(original, { preloadFonts: false });
    const out = await repackDocx(
      setDocumentWatermark(doc, getDocumentWatermark(doc)),
      {
        updateModifiedDate: false,
      },
    );
    expect((await validateDocx(out)).valid).toBe(true);

    const outZip = await ZipArchive.read(out);
    const header2Xml = await outZip.entry("word/header2.xml")!.text();
    const usedRId = /<v:imagedata[^>]*\br:id="(?<rid>[^"]+)"/u.exec(header2Xml)
      ?.groups?.["rid"];
    expect(usedRId).toBeDefined();
    const header2Rels = await outZip
      .entry("word/_rels/header2.xml.rels")!
      .text();
    // The sibling header gets an external relationship to the same URL.
    expect(header2Rels).toMatch(
      new RegExp(
        `Id="${usedRId}"[^>]*Target="https://example.com/wm.png"[^>]*TargetMode="External"`,
        "u",
      ),
    );
  });
});
