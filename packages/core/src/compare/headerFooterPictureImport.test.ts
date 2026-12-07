/**
 * A header or footer only the revised document has comes into the base with
 * its embedded pictures: each picture lands in the new part with a
 * relationship and media of the base package, and accepting reproduces the
 * revised part while rejecting leaves the base without it.
 */
import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  parseRelationships,
  RELATIONSHIP_TYPES,
  resolveRelativePath,
} from "../docx/relsParser";
import { createDocx } from "../docx/rezip";
import type { HeaderFooter } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { compareDocx } from "./compare";

const PNG = Uint8Array.fromBase64(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII=",
);
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WP =
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";

const PICTURE = `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="7" name="Picture 7"/><a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdLogo"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

/** Where the picture stands in the part's one paragraph. */
const PLACEMENTS = {
  "picture alone": "",
  "picture after text": "<w:r><w:t>Letterhead</w:t></w:r>",
} as const satisfies Record<string, string>;

const PARTS = {
  header: { root: "hdr", reference: "headerReferences" },
  footer: { root: "ftr", reference: "footerReferences" },
} as const satisfies Record<
  HeaderFooter["type"],
  { root: string; reference: "headerReferences" | "footerReferences" }
>;

const withPicturePart = async (
  kind: HeaderFooter["type"],
  before: string,
): Promise<ArrayBuffer> => {
  const { root, reference } = PARTS[kind];
  const document = createEmptyDocument();
  document.package.document.finalSectionProperties = {
    ...document.package.document.finalSectionProperties,
    [reference]: [{ type: "default", rId: "rIdPart" }],
  };
  document.package[kind === "header" ? "headers" : "footers"] = new Map([
    [
      "rIdPart",
      {
        type: kind,
        hdrFtrType: "default",
        content: [{ type: "paragraph", content: [] }],
      },
    ],
  ]);
  const zip = await ZipArchive.read(await createDocx(document));
  zip.set(
    `word/${kind}1.xml`,
    `<w:${root} xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}"><w:p>${before}${PICTURE}</w:p></w:${root}>`,
  );
  zip.set(
    `word/_rels/${kind}1.xml.rels`,
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLogo" Type="${RELATIONSHIP_TYPES.image}" Target="media/logo.png"/></Relationships>`,
  );
  zip.set("word/media/logo.png", PNG);
  const contentTypes = zip.entry("[Content_Types].xml");
  if (!contentTypes) throw new Error("Missing content types");
  zip.set(
    "[Content_Types].xml",
    (await contentTypes.text()).replace(
      "</Types>",
      '<Default Extension="png" ContentType="image/png"/></Types>',
    ),
  );
  return (await zip.generate({ compression: "store" })).buffer;
};

/** The bytes of each picture the parts of `kind` embed, read back from the package. */
const embeddedPictures = async (
  buffer: ArrayBuffer,
  kind: HeaderFooter["type"],
): Promise<Uint8Array[]> => {
  const zip = await ZipArchive.read(buffer);
  const pictures: Uint8Array[] = [];
  for (const path of zip.paths()) {
    const part = /^word\/([^/]+\.xml)$/u.exec(path)?.at(1);
    if (part === undefined || !part.startsWith(kind)) continue;
    const xml = (await zip.entry(path)?.text()) ?? "";
    const rels = await zip.entry(`word/_rels/${part}.rels`)?.text();
    const relationships = rels === undefined ? null : parseRelationships(rels);
    for (const [, id] of xml.matchAll(/r:embed="([^"]+)"/gu)) {
      const target = id === undefined ? undefined : relationships?.get(id);
      const bytes =
        target === undefined
          ? undefined
          : await zip.entry(resolveRelativePath(path, target.target))?.bytes();
      if (bytes === undefined)
        throw new Error(`${path} names no picture ${id}`);
      pictures.push(bytes);
    }
  }
  return pictures;
};

describe("a header or footer only the revised document has", () => {
  for (const kind of Object.keys(PARTS) as HeaderFooter["type"][])
    for (const [placement, before] of Object.entries(PLACEMENTS))
      test(`${kind}, ${placement}: comes in with its picture`, async () => {
        const result = await compareDocx(
          await createDocx(createEmptyDocument()),
          await withPicturePart(kind, before),
          { author: "Reviewer", timestamp: "2026-12-07T12:00:00.000Z" },
        );
        if (result.isErr()) throw result.error;
        expect(result.value.verification).toEqual({ status: "verified" });
        for (const [decision, pictures] of [
          ["accept", [PNG]],
          ["reject", []],
        ] as const) {
          const reviewer = await FolioDocxReviewer.fromBuffer(
            result.value.buffer,
          );
          if (decision === "accept") reviewer.acceptAll();
          else reviewer.rejectAll();
          expect(
            await embeddedPictures(await reviewer.toBuffer(), kind),
          ).toEqual([...pictures]);
        }
      });
});
