/**
 * The `pdf-export` audit over a package built in memory, and over exports with
 * one item dropped on purpose.
 *
 * A clean export must audit clean, and every seeded drop must surface: an item
 * the display list never got, and an item the PDF writer never painted. A
 * drop the export reports is the one exception, and is asserted as such.
 */

import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";
import type {
  DisplayList,
  DisplayPrimitive,
} from "@stll/folio-core/display-list/types";
import { UNSUPPORTED_CONSTRUCT } from "@stll/folio-core/display-list/unsupportedConstructs";
import { createEmptyDocx } from "@stll/folio-core/docx/rezip";
import { writeDisplayListPdf } from "@stll/folio-core/export-pdf";
import { base64ToBytes } from "@stll/utf8-boundaries";

import { FIXED_TIMESTAMP, NO_FONTS } from "./lib/corpus-invariants/contract";
import {
  type AuditableExport,
  displayListDrops,
  exportForAudit,
  pageContentStreams,
  PDF_AUDIT_LAYERS,
  PDF_ITEM_KINDS,
  pdfDrops,
  placedItems,
  silentDrops,
} from "./lib/corpus-invariants/pdf-export";

const DOCUMENT_PART = "word/document.xml";
const DOCUMENT_RELS_PART = "word/_rels/document.xml.rels";

/** A 1x1 PNG, so the picture has media its relationship can reach. */
const PNG_1X1_BASE64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const PICTURE_RELATIONSHIP_ID = "rIdArt";

const WORDPROCESSING =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const OFFICE_RELATIONSHIP =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DRAWING_WORDPROCESSING =
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const DRAWING_MAIN = "http://schemas.openxmlformats.org/drawingml/2006/main";
const WORD_SHAPE =
  "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const DRAWING_PICTURE =
  "http://schemas.openxmlformats.org/drawingml/2006/picture";

const BODY_TEXT = "Body words";
const CELL_TEXT = "Cell words";
const BOX_TEXT = "Boxed words";
/** The text box fill, `FFEEAA`, as the display list spells a colour. */
const BOX_FILL = { r: 0xff, g: 0xee, b: 0xaa, a: 1 };

const PICTURE =
  `<w:p><w:r><w:drawing><wp:inline>` +
  `<wp:extent cx="1000000" cy="500000"/><wp:docPr id="3" name="Art 3"/>` +
  `<a:graphic><a:graphicData uri="${DRAWING_PICTURE}"><pic:pic>` +
  `<pic:nvPicPr><pic:cNvPr id="3" name="art.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="${PICTURE_RELATIONSHIP_ID}"/>` +
  `<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="500000"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
  `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

const TABLE =
  `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>` +
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>` +
  `<w:p><w:r><w:t>${CELL_TEXT}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;

const TEXT_BOX =
  `<w:p><w:r><w:drawing><wp:anchor behindDoc="0">` +
  `<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
  `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
  `<wp:extent cx="2000000" cy="600000"/><wp:wrapTopAndBottom/>` +
  `<wp:docPr id="5" name="Box 5"/>` +
  `<a:graphic><a:graphicData uri="${WORD_SHAPE}"><wps:wsp><wps:spPr>` +
  `<a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="600000"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
  `<a:solidFill><a:srgbClr val="FFEEAA"/></a:solidFill></wps:spPr>` +
  `<wps:txbx><w:txbxContent><w:p><w:r><w:t>${BOX_TEXT}</w:t></w:r></w:p>` +
  `</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
  `</wp:anchor></w:drawing></w:r></w:p>`;

const BODY =
  `<w:p><w:r><w:t>${BODY_TEXT}</w:t></w:r></w:p>` + PICTURE + TABLE + TEXT_BOX;

const packageWithBody = async (body: string): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const rels = await zip.entry(DOCUMENT_RELS_PART)?.text();
  if (rels === undefined) {
    throw new Error("the empty package has no main-part relationships");
  }
  zip.set(
    DOCUMENT_RELS_PART,
    rels.replace(
      "</Relationships>",
      `<Relationship Id="${PICTURE_RELATIONSHIP_ID}" Type="${OFFICE_RELATIONSHIP}/image" Target="media/art.png"/></Relationships>`,
    ),
  );
  zip.set("word/media/art.png", base64ToBytes(PNG_1X1_BASE64));
  zip.set(
    DOCUMENT_PART,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="${WORDPROCESSING}" xmlns:r="${OFFICE_RELATIONSHIP}" ` +
      `xmlns:wp="${DRAWING_WORDPROCESSING}" xmlns:a="${DRAWING_MAIN}" ` +
      `xmlns:wps="${WORD_SHAPE}" xmlns:pic="${DRAWING_PICTURE}">` +
      `<w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body>` +
      `</w:document>`,
  );
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
};

const exported = async (): Promise<AuditableExport> => {
  const result = await exportForAudit(await packageWithBody(BODY));
  if (result.isErr()) {
    throw result.error;
  }
  return result.value;
};

/**
 * The list with the first primitive `matches` accepts painted as nothing.
 *
 * Replaced by an empty group rather than removed, so every hit region's range
 * still addresses the primitives it did: what is seeded is a missing item,
 * not a list whose regions point at the wrong paint.
 */
const withFirstEmptied = (
  list: DisplayList,
  matches: (primitive: DisplayPrimitive) => boolean,
): DisplayList => {
  let emptied = false;
  const visit = (primitive: DisplayPrimitive): DisplayPrimitive => {
    if (emptied) {
      return primitive;
    }
    if (matches(primitive)) {
      emptied = true;
      return { kind: "opacityGroup", opacity: 1, children: [] };
    }
    switch (primitive.kind) {
      case "clipGroup":
      case "rotateGroup":
      case "opacityGroup":
        return { ...primitive, children: primitive.children.map(visit) };
      default:
        return primitive;
    }
  };
  const pages = list.pages.map((page) => ({
    ...page,
    primitives: page.primitives.map(visit),
  }));
  if (!emptied) {
    throw new Error("no primitive matched the seeded drop");
  }
  return { ...list, pages };
};

const isImage = (primitive: DisplayPrimitive): boolean =>
  primitive.kind === "image";

const isGlyphRunOf =
  (text: string) =>
  (primitive: DisplayPrimitive): boolean =>
    primitive.kind === "glyphRun" && primitive.text.includes(text);

const isBoxFill = (primitive: DisplayPrimitive): boolean =>
  primitive.kind === "rect" &&
  primitive.fill?.r === BOX_FILL.r &&
  primitive.fill.g === BOX_FILL.g &&
  primitive.fill.b === BOX_FILL.b;

const kindsAndLayers = (
  drops: readonly { kind: string; layer: string }[],
): string[] => drops.map(({ kind, layer }) => `${kind}/${layer}`);

describe("a clean export", () => {
  test("places every kind of item and drops none of them", async () => {
    const audit = await exported();
    const kinds = new Set(placedItems(audit.laidOut).map(({ kind }) => kind));
    expect([...kinds].sort()).toEqual(
      [
        PDF_ITEM_KINDS.picture,
        PDF_ITEM_KINDS.shape,
        PDF_ITEM_KINDS.text,
      ].sort(),
    );
    expect(silentDrops(audit).unwrap()).toEqual([]);
  });

  test("reads one content stream per page", async () => {
    const audit = await exported();
    expect(pageContentStreams(audit.written.bytes).unwrap()).toHaveLength(
      audit.list.pages.length,
    );
  });
});

describe("a seeded drop in the display list", () => {
  test("a picture the builder skipped is reported as dropped", async () => {
    const audit = await exported();
    const drops = displayListDrops(
      audit.laidOut,
      withFirstEmptied(audit.list, isImage),
    );
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.picture}/${PDF_AUDIT_LAYERS.displayList}`,
    ]);
    expect(drops.at(0)?.pageIndex).toBe(0);
  });

  test("a skipped picture the builder reported is not a silent drop", async () => {
    const audit = await exported();
    const seeded = withFirstEmptied(audit.list, isImage);
    const reported = {
      ...seeded,
      unsupported: [
        ...seeded.unsupported,
        {
          construct: UNSUPPORTED_CONSTRUCT.imageSource,
          pageIndex: 0,
          detail: "inline image: seeded",
        },
      ],
    };
    expect(displayListDrops(audit.laidOut, reported)).toEqual([]);
  });

  test("a table cell's text run the builder skipped names the run", async () => {
    const audit = await exported();
    const drops = displayListDrops(
      audit.laidOut,
      withFirstEmptied(audit.list, isGlyphRunOf(CELL_TEXT)),
    );
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.text}/${PDF_AUDIT_LAYERS.displayList}`,
    ]);
    expect(drops.at(0)?.item).toContain(JSON.stringify(CELL_TEXT));
  });

  test("a text box fill the builder skipped is reported as dropped", async () => {
    const audit = await exported();
    const drops = displayListDrops(
      audit.laidOut,
      withFirstEmptied(audit.list, isBoxFill),
    );
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.shape}/${PDF_AUDIT_LAYERS.displayList}`,
    ]);
  });
});

describe("a seeded drop in the PDF writer", () => {
  /** The PDF a painter that skipped one primitive would have written. */
  const writtenWithout = async (
    list: DisplayList,
    matches: (primitive: DisplayPrimitive) => boolean,
  ) =>
    (
      await writeDisplayListPdf(withFirstEmptied(list, matches), {
        fonts: NO_FONTS,
        timestamp: FIXED_TIMESTAMP,
      })
    ).unwrap();

  test("a picture the painter skipped is reported as dropped", async () => {
    const audit = await exported();
    const drops = pdfDrops(
      audit.list,
      await writtenWithout(audit.list, isImage),
    ).unwrap();
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.picture}/${PDF_AUDIT_LAYERS.pdf}`,
    ]);
  });

  test("a text run the painter skipped is reported as dropped", async () => {
    const audit = await exported();
    const drops = pdfDrops(
      audit.list,
      await writtenWithout(audit.list, isGlyphRunOf(BOX_TEXT)),
    ).unwrap();
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.text}/${PDF_AUDIT_LAYERS.pdf}`,
    ]);
  });

  test("a fill the painter skipped is reported as dropped", async () => {
    const audit = await exported();
    const drops = pdfDrops(
      audit.list,
      await writtenWithout(audit.list, isBoxFill),
    ).unwrap();
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.shape}/${PDF_AUDIT_LAYERS.pdf}`,
    ]);
  });
});
