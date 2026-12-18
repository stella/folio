/**
 * Header/footer part materialization on save.
 *
 * A header/footer created in memory (by the header editor, or by watermark
 * coverage) is keyed in `package.headers`/`footers` by an rId that has no
 * relationship in `word/_rels/document.xml.rels` yet. Without materialization
 * the full-repack path silently drops it (`collectHeaderFooterUpdates` skips
 * any rId it can't resolve) and the selective fast-path can't register the new
 * part either. Materialization promotes such an entry to a real part:
 * `word/headerN.xml` + a document relationship under its rId + a
 * `[Content_Types].xml` Override. Selective save must bail so the full-repack
 * path handles it. Prerequisite for watermark header coverage
 * (eigenpal/docx-editor#684) and a standalone fix for the editor's
 * add-header flow.
 */
import { describe, expect, test } from "bun:test";

import type { RelationshipId } from "@stll/docx-core/model";
import { ZipArchive } from "@stll/docx-core/zip";

import { fixtureRelationshipId } from "../../../../test/relationshipId";
import type { HeaderFooter } from "../types/document";
import { createEmptyHeaderFooter } from "../utils/headerFooter";
import { parseDocx } from "./parser";
import { RELATIONSHIP_TYPES } from "./relsParser";
import {
  createEmptyDocx,
  hasUnmaterializedHeaderFooter,
  repackDocx,
  repackDocxFromRaw,
  validateDocx,
} from "./rezip";
import { attemptSelectiveSave } from "./selectiveSave";
import { unzipDocx } from "./unzip";

const headerWithInlineImage = (rId: RelationshipId): HeaderFooter => ({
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
                rId,
                src: ONE_PIXEL_PNG_DATA_URL,
                filename: "header.png",
                size: { width: 9525, height: 9525 },
                wrap: { type: "inline" },
              },
            },
          ],
        },
      ],
    },
  ],
});

const ONE_PIXEL_PNG_DATA_URL =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII=";

const firstPageHeader: HeaderFooter = {
  type: "header",
  hdrFtrType: "first",
  content: [
    {
      type: "paragraph",
      content: [
        { type: "run", content: [{ type: "text", text: "TOP SECRET" }] },
      ],
    },
  ],
};

describe("header/footer part materialization on save", () => {
  test("writes the part, relationship, and Content_Types override for an in-memory header", async () => {
    const base = await createEmptyDocx();
    const doc = await parseDocx(base, { preloadFonts: false });

    const synthRId = "rId_new_first";
    doc.package.headers = new Map([[synthRId, firstPageHeader]]);
    doc.package.document.finalSectionProperties = {
      ...doc.package.document.finalSectionProperties,
      titlePg: true,
      headerReferences: [{ type: "first", rId: synthRId }],
    };

    const out = await repackDocx(doc, { updateModifiedDate: false });

    expect((await validateDocx(out)).valid).toBe(true);

    const zip = await ZipArchive.read(out);
    const headerFiles = zip
      .paths()
      .filter((p) => /^word\/header\d+\.xml$/u.test(p));
    expect(headerFiles).toHaveLength(1);
    const headerPath = headerFiles[0]!;
    expect(await zip.entry(headerPath)!.text()).toContain("TOP SECRET");

    const target = headerPath.replace(/^word\//u, "");
    const rels = await zip.entry("word/_rels/document.xml.rels")!.text();
    expect(rels).toContain(`Id="${synthRId}"`);
    expect(rels).toContain(`Target="${target}"`);

    expect(await zip.entry("[Content_Types].xml")!.text()).toContain(
      `PartName="/${headerPath}"`,
    );

    // The materialized header survives a full re-parse.
    const reparsed = await parseDocx(out, { preloadFonts: false });
    expect(reparsed.package.headers?.size).toBe(1);
  });

  test("does not re-materialize an already-resolvable parsed header", async () => {
    const base = await createEmptyDocx();
    const doc = await parseDocx(base, { preloadFonts: false });
    expect(hasUnmaterializedHeaderFooter(doc)).toBe(false);

    doc.package.headers = new Map([["rId_new_x", { ...firstPageHeader }]]);
    expect(hasUnmaterializedHeaderFooter(doc)).toBe(true);
  });

  test("processes an inserted image inside a newly materialized header", async () => {
    // Materialization must run before image processing: otherwise
    // collectImageParts cannot see the new header (no relationship yet) and the
    // inserted image would save with a dangling rId and no media part.
    const base = await createEmptyDocx();
    const doc = await parseDocx(base, { preloadFonts: false });

    const synthRId = "rId_new_default";
    doc.package.headers = new Map([
      [synthRId, headerWithInlineImage(fixtureRelationshipId("rId_img_1"))],
    ]);
    doc.package.document.finalSectionProperties = {
      ...doc.package.document.finalSectionProperties,
      headerReferences: [{ type: "default", rId: synthRId }],
    };

    const out = await repackDocx(doc, { updateModifiedDate: false });
    expect((await validateDocx(out)).valid).toBe(true);

    const zip = await ZipArchive.read(out);
    const headerPath = zip
      .paths()
      .find((p) => /^word\/header\d+\.xml$/u.test(p));
    expect(headerPath).toBeDefined();
    const headerRels = await zip
      .entry(`word/_rels/${headerPath!.replace(/^word\//u, "")}.rels`)!
      .text();
    // The inserted image got a media part + an image relationship in the new
    // header's own rels.
    expect(headerRels).toContain(`Type="${RELATIONSHIP_TYPES.image}"`);
    expect(zip.paths().some((p) => /^word\/media\/image\d+\./u.test(p))).toBe(
      true,
    );
  });

  test("materializes new header parts on the raw repack path too", async () => {
    // repackDocxFromRaw is a separate save path; it must materialize before
    // image processing just like repackDocx.
    const base = await createEmptyDocx();
    const raw = await unzipDocx(base);
    const doc = await parseDocx(base, { preloadFonts: false });

    doc.package.headers = new Map([
      [
        "rId_new_default",
        headerWithInlineImage(fixtureRelationshipId("rId_img_1")),
      ],
    ]);
    doc.package.document.finalSectionProperties = {
      ...doc.package.document.finalSectionProperties,
      headerReferences: [{ type: "default", rId: "rId_new_default" }],
    };

    const out = await repackDocxFromRaw(doc, raw, {
      updateModifiedDate: false,
    });
    expect((await validateDocx(out)).valid).toBe(true);

    const zip = await ZipArchive.read(out);
    const headerPath = zip
      .paths()
      .find((p) => /^word\/header\d+\.xml$/u.test(p));
    expect(headerPath).toBeDefined();
    const headerRels = await zip
      .entry(`word/_rels/${headerPath!.replace(/^word\//u, "")}.rels`)!
      .text();
    expect(headerRels).toContain(`Type="${RELATIONSHIP_TYPES.image}"`);
    expect(zip.paths().some((p) => /^word\/media\/image\d+\./u.test(p))).toBe(
      true,
    );
  });

  test("re-keys a materialized header whose rId collides with an existing relationship", async () => {
    const base = await createEmptyDocx();
    const doc = await parseDocx(base, { preloadFonts: false });
    expect(doc.package.relationships).toBeDefined();

    // An unrelated relationship already uses the would-be header id.
    doc.package.relationships?.set("rId_new_default", {
      id: "rId_new_default",
      type: RELATIONSHIP_TYPES.image,
      target: "media/decoration.png",
    });
    doc.package.headers = new Map([
      [
        "rId_new_default",
        { type: "header", hdrFtrType: "default", content: [] },
      ],
    ]);
    doc.package.document.finalSectionProperties = {
      ...doc.package.document.finalSectionProperties,
      headerReferences: [{ type: "default", rId: "rId_new_default" }],
    };

    const out = await repackDocx(doc, { updateModifiedDate: false });
    expect((await validateDocx(out)).valid).toBe(true);

    const zip = await ZipArchive.read(out);
    const docXml = await zip.entry("word/document.xml")!.text();
    const refRId = /<w:headerReference[^>]*\br:id="(?<rid>[^"]+)"/u.exec(docXml)
      ?.groups?.["rid"];
    expect(refRId).toBeDefined();
    // The section reference was re-pointed off the taken id to a fresh one...
    expect(refRId).not.toBe("rId_new_default");
    // ...and that fresh id maps to a header part.
    const rels = await zip.entry("word/_rels/document.xml.rels")!.text();
    expect(rels).toMatch(
      new RegExp(`Id="${refRId}"[^>]*Target="header\\d+\\.xml"`, "u"),
    );
  });

  test("selective save bails to full repack when a header is unmaterialized", async () => {
    const base = await createEmptyDocx();
    const doc = await parseDocx(base, { preloadFonts: false });
    doc.package.headers = new Map([
      ["rId_new_default", { ...firstPageHeader }],
    ]);

    const result = await attemptSelectiveSave(doc, base, {
      changedParaIds: new Set(),
      structuralChange: false,
      hasUntrackedChanges: false,
    });
    expect(result).toBeNull();
  });

  test("re-keying a colliding header does not overwrite another new header's id", async () => {
    const base = await createEmptyDocx();
    const doc = await parseDocx(base, { preloadFonts: false });

    // rId1 already exists (styles) — so the first header must be re-keyed. The
    // minted id must not land on rId2, which a second new header already uses.
    const para = (text: string): HeaderFooter["content"][number] => ({
      type: "paragraph",
      content: [{ type: "run", content: [{ type: "text", text }] }],
    });
    doc.package.headers = new Map([
      [
        "rId1",
        {
          type: "header",
          hdrFtrType: "default",
          content: [para("HEADER-ONE")],
        },
      ],
      [
        "rId2",
        { type: "header", hdrFtrType: "first", content: [para("HEADER-TWO")] },
      ],
    ]);
    doc.package.document.finalSectionProperties = {
      ...doc.package.document.finalSectionProperties,
      titlePg: true,
      headerReferences: [
        { type: "default", rId: "rId1" },
        { type: "first", rId: "rId2" },
      ],
    };

    const out = await repackDocx(doc, { updateModifiedDate: false });
    expect((await validateDocx(out)).valid).toBe(true);

    const zip = await ZipArchive.read(out);
    const headerFiles = zip
      .paths()
      .filter((p) => /^word\/header\d+\.xml$/u.test(p));
    // Two distinct header parts; neither header was overwritten/dropped.
    expect(headerFiles).toHaveLength(2);
    const allHeaderXml = (
      await Promise.all(headerFiles.map((p) => zip.entry(p)!.text()))
    ).join("\n");
    expect(allHeaderXml).toContain("HEADER-ONE");
    expect(allHeaderXml).toContain("HEADER-TWO");
  });

  test("materializes a header added through createEmptyHeaderFooter", async () => {
    // The editor's add-header flow enters through `createEmptyHeaderFooter`,
    // which leaves the new part unmaterialized. Anything that mints the
    // relationship earlier makes `hasUnmaterializedHeaderFooter` false, and the
    // save then writes neither the `.rels` entry nor the content-type override
    // while `w:headerReference` still names the rId.
    const base = await createEmptyDocx();
    const doc = await parseDocx(base, { preloadFonts: false });
    doc.package.document.finalSectionProperties = {
      ...doc.package.document.finalSectionProperties,
      marginTop: 1440,
    };

    const withHeader = createEmptyHeaderFooter(doc, "header", false);
    expect(withHeader).not.toBeNull();
    expect(hasUnmaterializedHeaderFooter(withHeader!)).toBe(true);

    const rId = [...(withHeader!.package.headers?.keys() ?? [])][0]!;
    const out = await repackDocx(withHeader!, { updateModifiedDate: false });
    expect((await validateDocx(out)).valid).toBe(true);

    const zip = await ZipArchive.read(out);
    const headerPath = zip
      .paths()
      .find((p) => /^word\/header\d+\.xml$/u.test(p));
    expect(headerPath).toBeDefined();

    const documentXml = await zip.entry("word/document.xml")!.text();
    expect(documentXml).toContain(`r:id="${rId}"`);

    const rels = await zip.entry("word/_rels/document.xml.rels")!.text();
    expect(rels).toContain(`Id="${rId}"`);
    expect(rels).toContain(`Target="${headerPath!.replace(/^word\//u, "")}"`);

    expect(await zip.entry("[Content_Types].xml")!.text()).toContain(
      `PartName="/${headerPath}"`,
    );
  });
});
