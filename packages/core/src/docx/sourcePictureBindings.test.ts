import { expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { fixtureRelationshipId } from "../../../../test/relationshipId";
import type { Document, Image } from "../types/document";
import { parseDocx } from "./parser";
import { RELATIONSHIP_TYPES } from "./relsParser";
import {
  CanonicalImageRelationshipRefusalError,
  createEmptyDocx,
  repackDocx,
} from "./rezip";

const DOCUMENT = "word/document.xml";
const RELS = "word/_rels/document.xml.rels";

/** Picture bindings a package may arrive with that name nothing the save could publish. */
const BINDINGS = {
  "a file link": {
    reference: 'r:link="rId990"',
    relationship: 'Target="file:///C:/pictures/logo.png" TargetMode="External"',
  },
  "a relative link": {
    reference: 'r:link="rId990"',
    relationship: 'Target="logo.png" TargetMode="External"',
  },
  "no relationship": { reference: 'r:embed="rId990"', relationship: null },
  "absent media": {
    reference: 'r:embed="rId990"',
    relationship: 'Target="media/absent.png"',
  },
} as const;

type Binding = (typeof BINDINGS)[keyof typeof BINDINGS];

const open = async ({ reference, relationship }: Binding) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    DOCUMENT,
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body><w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip ${reference}/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p><w:sectPr/></w:body></w:document>`,
  );
  const rels = (await zip.entry(RELS)?.text()) ?? "";
  zip.set(
    RELS,
    relationship === null
      ? rels
      : rels.replace(
          "</Relationships>",
          `<Relationship Id="rId990" Type="${RELATIONSHIP_TYPES.image}" ${relationship}/></Relationships>`,
        ),
  );
  const source = (await zip.generate({ compression: "store" })).buffer;
  return {
    rels: await zip.entry(RELS)?.text(),
    document: await parseDocx(source, { preloadFonts: false }),
  };
};

const pictureOf = (document: Document): Image => {
  for (const block of document.package.document.content) {
    if (block.type !== "paragraph") continue;
    for (const item of block.content) {
      if (item.type !== "run") continue;
      for (const content of item.content)
        if (content.type === "drawing") return content.image;
    }
  }
  throw new Error("The fixture has no picture");
};

const save = (document: Document) =>
  repackDocx(document, { bodyAuthority: "canonical" });

for (const [name, binding] of Object.entries(BINDINGS)) {
  test(`a picture that arrived with ${name} keeps its binding through a save`, async () => {
    const { document, rels } = await open(binding);
    const saved = await ZipArchive.read(await save(document));
    expect(await saved.entry(RELS)?.text()).toBe(rels);
    expect(await saved.entry(DOCUMENT)?.text()).toContain(binding.reference);
  });
}

test("a picture an edit binds to nothing or to a file link is refused", async () => {
  const dangling = await open(BINDINGS["a file link"]);
  pictureOf(dangling.document).rId = fixtureRelationshipId("rId991");
  await expect(save(dangling.document)).rejects.toBeInstanceOf(
    CanonicalImageRelationshipRefusalError,
  );

  const linked = await open(BINDINGS["a file link"]);
  linked.document.package.relationships?.set("rId990", {
    id: "rId990",
    type: RELATIONSHIP_TYPES.image,
    target: "file:///C:/pictures/other.png",
    targetMode: "External",
  });
  await expect(save(linked.document)).rejects.toBeInstanceOf(
    CanonicalImageRelationshipRefusalError,
  );
});
