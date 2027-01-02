/**
 * The `pdf-export` audit over a package built in memory, and over exports with
 * one item dropped on purpose.
 *
 * A clean export must audit clean, and every seeded drop must surface: an item
 * the display list never got, and an item the PDF writer never painted. A
 * drop the export reports is the one exception, and is asserted as such.
 */

import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";
import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, join } from "node:path";
import { deflateSync } from "node:zlib";

import { ZipArchive } from "@stll/docx-core/zip";
import { buildEveryPage } from "@stll/folio-core/display-list/build/buildDisplayList";
import type {
  DisplayList,
  DisplayPrimitive,
  DisplayUnsupported,
  DisplayUnsupportedItem,
} from "@stll/folio-core/display-list/types";
import {
  UNSUPPORTED_CONSTRUCT,
  UNSUPPORTED_ITEM_PARTS,
} from "@stll/folio-core/display-list/unsupportedConstructs";
import { createEmptyDocx } from "@stll/folio-core/docx/rezip";
import { writeDisplayListPdf } from "@stll/folio-core/export-pdf";
import { installHeadlessMeasureProvider } from "@stll/folio-core/fonts/headlessMeasure";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "@stll/folio-core/layout-engine/measure/measureProvider";
import { base64ToBytes } from "@stll/utf8-boundaries";

import { assertProperty, propertyTestTimeout } from "../test/property-testing";
import { loadExpectedRefusals } from "./corpus-gate";
import { auditCorpusEntry } from "./corpus-pdf-export";
import {
  type ExpectedPdfDrop,
  loadExpectedPdfDrops,
  partitionPdfDrops,
} from "./lib/corpus-expected-pdf-drops";
import { FIXED_TIMESTAMP, NO_FONTS } from "./lib/corpus-invariants/contract";
import {
  AUDIT_GAPS,
  type AuditableExport,
  auditFindings,
  auditPdfExport,
  displayListDrops,
  displayListFindings,
  exportForAudit,
  layoutInventory,
  pageContentStreams,
  PDF_AUDIT_LAYERS,
  PDF_ITEM_KINDS,
  pdfDrops,
} from "./lib/corpus-invariants/pdf-export";
import { loadCorpusLock } from "./lib/corpus-manifest";
import { isExpectedRefusal } from "./lib/corpus-refusals";

const DOCUMENT_PART = "word/document.xml";
const DOCUMENT_RELS_PART = "word/_rels/document.xml.rels";
const CONTENT_TYPES_PART = "[Content_Types].xml";
const ENDNOTES_PART = "word/endnotes.xml";

/** A 1x1 PNG, so the picture has media its relationship can reach. */
const PNG_1X1_BASE64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const PICTURE_RELATIONSHIP_ID = "rIdArt";

/** A 1x1 RGB TIFF, which the export converts before drawing it. */
const TIFF_1X1_BASE64 =
  "SUkqAAgAAAAKAAABBAABAAAAAQAAAAEBBAABAAAAAQAAAAIBAwADAAAAhgAAAAMBAwABAAAAAQAAAAYBAwABAAAAAgAAABEBBAABAAAAjAAAABUBAwABAAAAAwAAABYBBAABAAAAAQAAABcBBAABAAAAAwAAABwBAwABAAAAAQAAAAAAAAAIAAgACAD/AAA=";
const TIFF_RELATIONSHIP_ID = "rIdTiff";
/** A TIFF cut off after its header, which no conversion can read. */
const BROKEN_TIFF_RELATIONSHIP_ID = "rIdBrokenTiff";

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

const tableAround = (content: string): string =>
  TABLE.replace(`<w:p><w:r><w:t>${CELL_TEXT}</w:t></w:r></w:p>`, content);

/** Text, a picture anchored behind it, and more text, in one paragraph. */
const FLOATING_PICTURE_AND_TEXT = PICTURE.replace(
  "<wp:inline>",
  `<wp:anchor behindDoc="1">` +
    `<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>`,
)
  .replace(`<wp:docPr id="3"`, `<wp:wrapNone/><wp:docPr id="3"`)
  .replace("</wp:inline>", "</wp:anchor>")
  .replace("<w:p>", "<w:p><w:r><w:t>Before</w:t></w:r>")
  .replace("</w:p>", "<w:r><w:t>and the words after it</w:t></w:r></w:p>");

/** Underlined text and a line drawn beside it, four points thick. */
const STRAIGHT_LINE =
  `<w:p><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>Underlined</w:t></w:r><w:r><w:drawing><wp:anchor behindDoc="0">` +
  `<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
  `<wp:positionV relativeFrom="paragraph"><wp:posOffset>300000</wp:posOffset></wp:positionV>` +
  `<wp:extent cx="2000000" cy="0"/><wp:wrapNone/><wp:docPr id="6" name="Line 6"/>` +
  `<a:graphic><a:graphicData uri="${WORD_SHAPE}"><wps:wsp><wps:cNvCnPr/><wps:spPr>` +
  `<a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="0"/></a:xfrm>` +
  `<a:prstGeom prst="line"><a:avLst/></a:prstGeom>` +
  `<a:ln w="50800"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>` +
  `<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`;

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

/** The text box, filled and outlined with a dashed line. */
const DASHED_TEXT_BOX = TEXT_BOX.replace(
  "</a:solidFill></wps:spPr>",
  `</a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>` +
    `<a:prstDash val="dash"/></a:ln></wps:spPr>`,
);

const NAMESPACES =
  `xmlns:w="${WORDPROCESSING}" xmlns:r="${OFFICE_RELATIONSHIP}" ` +
  `xmlns:wp="${DRAWING_WORDPROCESSING}" xmlns:a="${DRAWING_MAIN}" ` +
  `xmlns:wps="${WORD_SHAPE}" xmlns:pic="${DRAWING_PICTURE}"`;

const WORDPROCESSING_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";

/** Header, footer, footnote 1 and endnote 1, each the given paragraph markup. */
type Stories = {
  readonly header?: string;
  readonly footer?: string;
  readonly footnote?: string;
  readonly endnote?: string;
};

const STORY_PARTS = {
  header: {
    relationshipId: "rIdHeader",
    part: "header1.xml",
    type: "header",
    root: "hdr",
  },
  footer: {
    relationshipId: "rIdFooter",
    part: "footer1.xml",
    type: "footer",
    root: "ftr",
  },
} as const;

const NOTE_SEPARATORS =
  `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
  `<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>`;

/** A package with `body` and the given header, footer and notes. */
const packageWithBody = async (
  body: string,
  stories: Stories = {},
): Promise<ArrayBuffer> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const rels = await zip.entry(DOCUMENT_RELS_PART)?.text();
  const types = await zip.entry(CONTENT_TYPES_PART)?.text();
  if (rels === undefined || types === undefined) {
    throw new Error("the empty package has no main-part relationships");
  }
  const pictureRelationship =
    `<Relationship Id="${PICTURE_RELATIONSHIP_ID}" Type="${OFFICE_RELATIONSHIP}/image" Target="media/art.png"/>` +
    `<Relationship Id="${TIFF_RELATIONSHIP_ID}" Type="${OFFICE_RELATIONSHIP}/image" Target="media/art.tif"/>` +
    `<Relationship Id="${BROKEN_TIFF_RELATIONSHIP_ID}" Type="${OFFICE_RELATIONSHIP}/image" Target="media/broken.tif"/>`;
  const relationships = [pictureRelationship];
  const overrides = [`<Default Extension="tif" ContentType="image/tiff"/>`];
  const references: string[] = [];
  for (const section of ["header", "footer"] as const) {
    const content = stories[section];
    if (content === undefined) {
      continue;
    }
    const { relationshipId, part, type, root } = STORY_PARTS[section];
    relationships.push(
      `<Relationship Id="${relationshipId}" Type="${OFFICE_RELATIONSHIP}/${type}" Target="${part}"/>`,
    );
    overrides.push(
      `<Override PartName="/word/${part}" ContentType="${WORDPROCESSING_TYPE}.${type}+xml"/>`,
    );
    references.push(
      `<w:${type}Reference w:type="default" r:id="${relationshipId}"/>`,
    );
    zip.set(
      `word/_rels/${part}.rels`,
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${pictureRelationship}</Relationships>`,
    );
    zip.set(`word/${part}`, `<w:${root} ${NAMESPACES}>${content}</w:${root}>`);
  }
  if (stories.footnote !== undefined) {
    relationships.push(
      `<Relationship Id="rIdFootnotes" Type="${OFFICE_RELATIONSHIP}/footnotes" Target="footnotes.xml"/>`,
    );
    overrides.push(
      `<Override PartName="/word/footnotes.xml" ContentType="${WORDPROCESSING_TYPE}.footnotes+xml"/>`,
    );
    zip.set(
      "word/footnotes.xml",
      `<w:footnotes ${NAMESPACES}>${NOTE_SEPARATORS}` +
        `<w:footnote w:id="1">${stories.footnote}</w:footnote></w:footnotes>`,
    );
  }
  if (stories.endnote !== undefined) {
    relationships.push(
      `<Relationship Id="rIdEndnotes" Type="${OFFICE_RELATIONSHIP}/endnotes" Target="endnotes.xml"/>`,
    );
    overrides.push(
      `<Override PartName="/${ENDNOTES_PART}" ContentType="${WORDPROCESSING_TYPE}.endnotes+xml"/>`,
    );
    zip.set(
      ENDNOTES_PART,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:endnotes ${NAMESPACES}><w:endnote w:id="1">${stories.endnote}</w:endnote></w:endnotes>`,
    );
  }
  zip.set(
    DOCUMENT_RELS_PART,
    rels.replace(
      "</Relationships>",
      `${relationships.join("")}</Relationships>`,
    ),
  );
  zip.set(
    CONTENT_TYPES_PART,
    types.replace("</Types>", `${overrides.join("")}</Types>`),
  );
  zip.set("word/media/art.png", base64ToBytes(PNG_1X1_BASE64));
  zip.set("word/media/art.tif", base64ToBytes(TIFF_1X1_BASE64));
  zip.set("word/media/broken.tif", base64ToBytes(TIFF_1X1_BASE64).slice(0, 8));
  zip.set(
    DOCUMENT_PART,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document ${NAMESPACES}>` +
      `<w:body>${body}<w:sectPr>${references.join("")}<w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body>` +
      `</w:document>`,
  );
  return zip.generate({ compression: "store" }).then((bytes) => bytes.buffer);
};

const exported = async (
  body = BODY,
  stories: Stories = {},
): Promise<AuditableExport> => {
  const result = await exportForAudit(await packageWithBody(body, stories));
  if (result.isErr()) {
    throw result.error;
  }
  return result.value;
};

/**
 * The list with the first primitive `matches` accepts, on `onPage` when given,
 * painted as nothing.
 *
 * Replaced by an empty group rather than removed, so every hit region's range
 * still addresses the primitives it did: what is seeded is a missing item,
 * not a list whose regions point at the wrong paint.
 */
const withFirstEmptied = (
  list: DisplayList,
  matches: (primitive: DisplayPrimitive) => boolean,
  onPage?: number,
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
  const pages = list.pages.map((page, pageIndex) =>
    onPage === undefined || onPage === pageIndex
      ? { ...page, primitives: page.primitives.map(visit) }
      : page,
  );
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

const isDashedOutline = (primitive: DisplayPrimitive): boolean =>
  primitive.kind === "rect" && primitive.stroke?.pattern === "dashed";

const kindsAndLayers = (
  drops: readonly { kind: string; layer: string }[],
): string[] => drops.map(({ kind, layer }) => `${kind}/${layer}`);

const itemsOf = (audit: AuditableExport) =>
  layoutInventory(audit.laidOut).items;

const BODY_STORY = { kind: "body" } as const;

/** How the builder names the export's one picture in a report about it. */
const pictureItem = (audit: AuditableExport): DisplayUnsupportedItem => {
  const picture = itemsOf(audit).find(
    ({ kind }) => kind === PDF_ITEM_KINDS.picture,
  );
  const blockId = picture?.scopes.at(0);
  if (picture === undefined || blockId === undefined) {
    throw new Error("the export places no picture");
  }
  return {
    story: BODY_STORY,
    blockId,
    ...(picture.run === undefined ? {} : { run: picture.run }),
  };
};

/** A table of two rows, each a page tall: its cell text, then `second`. */
const twoPageTable = (second: string): string => {
  const row = (content: string): string =>
    `<w:tr><w:trPr><w:trHeight w:val="12000" w:hRule="exact"/></w:trPr>` +
    `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
  return (
    `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>` +
    row(`<w:p><w:r><w:t>${CELL_TEXT}</w:t></w:r></w:p>`) +
    row(second) +
    `</w:tbl>`
  );
};

/** Each page's table fragments, as the rows they show. */
const tableRowsByPage = (audit: AuditableExport): number[][][] =>
  audit.laidOut.layout.pages.map((page) =>
    page.fragments.flatMap((fragment) =>
      fragment.kind === "table" ? [[fragment.fromRow, fragment.toRow]] : [],
    ),
  );

const FIELD_RESULT = "«GreetingLine»";

const MERGE_FIELD =
  `<w:p><w:fldSimple w:instr=" MERGEFIELD GreetingLine ">` +
  `<w:r><w:t>${FIELD_RESULT}</w:t></w:r></w:fldSimple></w:p>`;

/** The code points the audit expects of each field it placed. */
const fieldCodePointsOf = (audit: AuditableExport): string[][] =>
  itemsOf(audit).flatMap((placed) =>
    placed.kind === PDF_ITEM_KINDS.text &&
    /^(?:header:\w+: )?field /u.test(placed.item)
      ? [[...placed.codePoints]]
      : [],
  );

const withReports = (
  list: DisplayList,
  reports: readonly DisplayUnsupported[],
): DisplayList => ({ ...list, unsupported: [...list.unsupported, ...reports] });

describe("a clean export", () => {
  test("a header text box that paints nothing is no gap", async () => {
    const emptyBox = TEXT_BOX.replace(
      `<a:solidFill><a:srgbClr val="FFEEAA"/></a:solidFill>`,
      "<a:noFill/>",
    ).replace(`<w:r><w:t>${BOX_TEXT}</w:t></w:r>`, "");
    const audit = await exported(BODY, { header: emptyBox });
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test("a picture floating in a nested table is found with the outer one", async () => {
    const audit = await exported(
      tableAround(`${tableAround(FLOATING_PICTURE_AND_TEXT)}<w:p/>`),
    );
    expect(
      itemsOf(audit).filter(({ kind }) => kind === PDF_ITEM_KINDS.picture),
    ).toHaveLength(1);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
    expect(
      kindsAndLayers(
        displayListDrops(itemsOf(audit), {
          ...audit,
          list: withFirstEmptied(audit.list, isImage),
        }),
      ),
    ).toEqual([`${PDF_ITEM_KINDS.picture}/${PDF_AUDIT_LAYERS.displayList}`]);
  });

  test.each(["header", "footer"] as const)(
    "%s text after an anchored picture is drawn, in a cell or not",
    async (section) => {
      for (const content of [
        FLOATING_PICTURE_AND_TEXT,
        `${tableAround(FLOATING_PICTURE_AND_TEXT)}<w:p/>`,
      ]) {
        // oxlint-disable-next-line no-await-in-loop -- one export at a time:
        // the measure provider is process-wide.
        const audit = await exported(BODY, { [section]: content });
        expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
      }
    },
  );

  test("a page field after a header's anchored picture is expected with its page's number", async () => {
    const pageField = `<w:fldSimple w:instr=" PAGE "><w:r><w:t>9</w:t></w:r></w:fldSimple></w:p>`;
    const audit = await exported(BODY, {
      header: FLOATING_PICTURE_AND_TEXT.replace("</w:p>", pageField),
    });
    expect(fieldCodePointsOf(audit)).toEqual([["1"]]);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test.each([
    { place: "floating in the body", body: STRAIGHT_LINE, stories: {} },
    { place: "in a header", body: BODY, stories: { header: STRAIGHT_LINE } },
    {
      place: "in line with the text",
      body: STRAIGHT_LINE.replace(
        /<wp:anchor.*?<wp:extent/u,
        "<wp:inline><wp:extent",
      )
        .replace("<wp:wrapNone/>", "")
        .replace("</wp:anchor>", "</wp:inline>"),
      stories: {},
    },
  ])(
    "a straight line $place is expected as a stroke of its own",
    async ({ body, stories }) => {
      const audit = await exported(body, stories);
      expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
      const lines = itemsOf(audit).filter(({ item }) =>
        item.includes("line preview"),
      );
      expect(lines).toHaveLength(1);
      // The underlined text beside it leaves a stroke too, which is not the line.
      expect(
        displayListDrops(itemsOf(audit), {
          ...audit,
          list: withFirstEmptied(
            audit.list,
            (primitive) =>
              primitive.kind === "line" && primitive.stroke.thicknessPx > 3,
          ),
        }).map(({ item }) => item),
      ).toEqual(lines.map(({ item }) => item));
    },
  );

  test("a straight line without a stroke paints nothing to expect", async () => {
    const audit = await exported(
      STRAIGHT_LINE.replace(/<a:ln .*<\/a:ln>/u, ""),
    );
    expect(
      itemsOf(audit).filter(({ item }) => item.includes("line preview")),
    ).toEqual([]);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test("a no-break hyphen drawn with the hyphen glyph is no drop", async () => {
    const audit = await exported(
      `<w:p><w:r><w:t>ITU</w:t></w:r><w:r><w:noBreakHyphen/></w:r>` +
        `<w:r><w:t>T</w:t></w:r></w:p>`,
    );
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test("a field's result is expected as drawn", async () => {
    const audit = await exported(MERGE_FIELD);
    expect(fieldCodePointsOf(audit)).toEqual([[...FIELD_RESULT.toUpperCase()]]);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test("a page field is expected with the number of the page it is on", async () => {
    const audit = await exported(
      twoPageTable(
        `<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>`,
      ),
    );
    expect(tableRowsByPage(audit)).toEqual([[[0, 1]], [[1, 2]]]);
    expect(fieldCodePointsOf(audit)).toEqual([["2"]]);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test("a date field is expected as read at the export's timestamp", async () => {
    const audit = await exported(
      `<w:p><w:fldSimple w:instr=' DATE \\@ "yyyy" '><w:r><w:t>1999</w:t></w:r></w:fldSimple></w:p>`,
    );
    expect(fieldCodePointsOf(audit)).toEqual([
      [...String(new Date(FIXED_TIMESTAMP).getUTCFullYear())],
    ]);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test("a page field on several pages expects only what each would draw", async () => {
    const { laidOut } = await exported(
      `<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>`,
    );
    const page = laidOut.layout.pages.at(0);
    if (page === undefined) {
      throw new Error("the export has no page");
    }
    // Body fields are measured at a fixed text, so the field is measured
    // per page as a header's or footer's is, and its block shown on pages
    // numbered 11 and 12: "11" and "12" share one "1".
    const blockLookup = new Map(
      [...laidOut.blockLookup].map(([blockId, entry]) => [
        blockId,
        entry.measure.kind === "paragraph"
          ? {
              ...entry,
              measure: {
                ...entry.measure,
                lines: entry.measure.lines.map((line) =>
                  line.fieldText === undefined
                    ? line
                    : {
                        ...line,
                        fieldText: new Map(
                          [...line.fieldText.keys()].map((runIndex) => [
                            runIndex,
                            { type: "perPage", measureText: "12" } as const,
                          ]),
                        ),
                      },
                ),
              },
            }
          : entry,
      ]),
    );
    const pages = [
      { ...page, logicalNumber: 11 },
      { ...page, logicalNumber: 12 },
    ];
    const items = layoutInventory({
      ...laidOut,
      blockLookup,
      layout: { ...laidOut.layout, pages },
    }).items;
    expect(
      items.flatMap((placed) =>
        placed.kind === PDF_ITEM_KINDS.text ? [[...placed.codePoints]] : [],
      ),
    ).toEqual([["1"]]);
  });

  describe("a row split over pages whose only content is a PAGE field", () => {
    const splitRow = (cell: string): string =>
      `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>` +
      `<w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${cell}</w:tc></w:tr></w:tbl>`;
    const PAGE_FIELD = `<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>`;
    // Enough empty lines to carry the row onto a second page, not a third.
    const EMPTY_LINES = "<w:p/>".repeat(40);

    const fieldTexts = async (cell: string): Promise<string[][]> => {
      const audit = await exported(splitRow(cell));
      expect(tableRowsByPage(audit)).toEqual([[[0, 1]], [[0, 1]]]);
      expect(layoutInventory(audit.laidOut).gaps).toEqual([]);
      return itemsOf(audit).flatMap((placed) =>
        placed.kind === PDF_ITEM_KINDS.text ? [[...placed.codePoints]] : [],
      );
    };

    test("expects the page of its line, at the top of the row", async () => {
      expect(await fieldTexts(PAGE_FIELD + EMPTY_LINES)).toEqual([["1"]]);
    });

    test("expects the page of its line, below the cut", async () => {
      expect(await fieldTexts(EMPTY_LINES + PAGE_FIELD)).toEqual([["2"]]);
    });
  });

  test("a PAGE field in a repeated header row paints each copy's own page", async () => {
    const row = (content: string, properties: string): string =>
      `<w:tr><w:trPr>${properties}</w:trPr><w:tc>` +
      `<w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr>`;
    const bodyRow = row(
      `<w:p><w:r><w:t>${CELL_TEXT}</w:t></w:r></w:p>`,
      `<w:trHeight w:val="12000" w:hRule="exact"/>`,
    );
    const audit = await exported(
      `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>` +
        row(
          `<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r>` +
            `<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>`,
          "<w:tblHeader/>",
        ) +
        bodyRow.repeat(3) +
        `</w:tbl>`,
    );
    expect(audit.list.pages).toHaveLength(3);
    const glyphTexts = (primitives: readonly DisplayPrimitive[]): string[] =>
      primitives.flatMap((primitive) => {
        switch (primitive.kind) {
          case "glyphRun":
            return [primitive.text];
          case "clipGroup":
          case "rotateGroup":
          case "opacityGroup":
            return glyphTexts(primitive.children);
          default:
            return [];
        }
      });
    expect(
      audit.list.pages.map(({ primitives }) =>
        glyphTexts(primitives).filter((text) => /^\d+$/u.test(text)),
      ),
    ).toEqual([["1"], ["2"], ["3"]]);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test("places every kind of item and drops none of them", async () => {
    const audit = await exported();
    const kinds = new Set(itemsOf(audit).map(({ kind }) => kind));
    expect([...kinds].sort()).toEqual(
      [
        PDF_ITEM_KINDS.picture,
        PDF_ITEM_KINDS.shape,
        PDF_ITEM_KINDS.text,
      ].sort(),
    );
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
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
    const drops = displayListDrops(itemsOf(audit), {
      ...audit,
      list: withFirstEmptied(audit.list, isImage),
    });
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.picture}/${PDF_AUDIT_LAYERS.displayList}`,
    ]);
    expect(drops.at(0)?.pageIndex).toBe(0);
  });

  test("a field result the builder skipped is reported as dropped", async () => {
    const audit = await exported(`${MERGE_FIELD}${BODY}`);
    const drops = displayListDrops(itemsOf(audit), {
      ...audit,
      list: withFirstEmptied(audit.list, isGlyphRunOf(FIELD_RESULT)),
    });
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.text}/${PDF_AUDIT_LAYERS.displayList}`,
    ]);
    expect(drops.at(0)?.item).toContain("MERGEFIELD GreetingLine");
  });

  const TITLE = Array.from(
    { length: 40 },
    (_, index) => `Title${String(index)}`,
  );
  const titleField = (words: readonly string[]): string =>
    MERGE_FIELD.replace(FIELD_RESULT, words.join(" "));

  test("a line of a long field result the builder skipped is reported as dropped", async () => {
    const audit = await exported(`${titleField(TITLE)}${BODY}`);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
    for (const line of [TITLE.at(0), TITLE.at(20), TITLE.at(-1)]) {
      const drops = displayListDrops(itemsOf(audit), {
        ...audit,
        list: withFirstEmptied(audit.list, isGlyphRunOf(line ?? "")),
      });
      expect(drops).toEqual([
        expect.objectContaining({
          kind: PDF_ITEM_KINDS.text,
          item: expect.stringContaining("MERGEFIELD GreetingLine"),
        }),
      ]);
    }
  });

  test("a long field result in a header is expected once on every page", async () => {
    const audit = await exported(
      `<w:p><w:r><w:t>${BODY_TEXT}</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>${BODY}`,
      { header: titleField(TITLE) },
    );
    expect(audit.list.pages.length).toBeGreaterThan(1);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
    expect(
      new Set(fieldCodePointsOf(audit).map((points) => points.join(""))),
    ).toEqual(new Set([TITLE.join("").toUpperCase()]));
  });

  test("a long field result in a footnote is expected on each page line by line", async () => {
    const words = Array.from(
      { length: 1500 },
      (_, index) => `Note${String(index)}`,
    );
    const audit = await exported(
      `<w:p><w:r><w:t>${BODY_TEXT}</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`,
      { footnote: titleField(words) },
    );
    expect(audit.laidOut.layout.pages.at(1)?.footnoteWindows).toHaveLength(1);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
    for (const [word, pageIndex] of [
      ["Note0 ", 0],
      ["Note1499", audit.list.pages.length - 1],
    ] as const) {
      const drops = displayListDrops(itemsOf(audit), {
        ...audit,
        list: withFirstEmptied(audit.list, isGlyphRunOf(word)),
      });
      expect(new Set(drops.map((drop) => drop.pageIndex))).toEqual(
        new Set([pageIndex]),
      );
    }
  });

  test("a skipped picture the builder reported by item is not a silent drop", async () => {
    const audit = await exported();
    const reported = withReports(withFirstEmptied(audit.list, isImage), [
      {
        construct: UNSUPPORTED_CONSTRUCT.imageSource,
        pageIndex: 0,
        detail: "inline image: seeded",
        item: pictureItem(audit),
      },
    ]);
    expect(
      displayListDrops(itemsOf(audit), { ...audit, list: reported }),
    ).toEqual([]);
  });

  test("a report on the same page that names no item, or another one, excuses nothing", async () => {
    const audit = await exported();
    const picture = pictureItem(audit);
    const unrelated = [
      { item: undefined },
      { item: { ...picture, blockId: `${picture.blockId}-other` } },
      { item: { ...picture, story: { kind: "header", rId: "rId1" } } },
      { item: { story: BODY_STORY, blockId: picture.blockId } },
    ] as const;
    for (const { item } of unrelated) {
      const reported = withReports(withFirstEmptied(audit.list, isImage), [
        {
          construct: UNSUPPORTED_CONSTRUCT.imageSource,
          pageIndex: 0,
          detail: "inline image: unrelated",
          ...(item === undefined ? {} : { item }),
        },
      ]);
      expect(
        kindsAndLayers(
          displayListDrops(itemsOf(audit), { ...audit, list: reported }),
        ),
      ).toEqual([`${PDF_ITEM_KINDS.picture}/${PDF_AUDIT_LAYERS.displayList}`]);
    }
  });

  test("one report about an item excuses one missing item", async () => {
    const audit = await exported(PICTURE);
    const reported = withReports(withFirstEmptied(audit.list, isImage), [
      {
        construct: UNSUPPORTED_CONSTRUCT.imageSource,
        pageIndex: 0,
        detail: "inline image: seeded",
        item: pictureItem(audit),
      },
    ]);
    // The same picture placed twice, as two items the one report names.
    const items = itemsOf(audit);
    expect(
      kindsAndLayers(
        displayListDrops([...items, ...items], { ...audit, list: reported }),
      ),
    ).toEqual([`${PDF_ITEM_KINDS.picture}/${PDF_AUDIT_LAYERS.displayList}`]);
  });

  test("a report that a block was not painted covers what it holds", async () => {
    const audit = await exported();
    const cellText = itemsOf(audit).find(
      (placed) =>
        placed.kind === PDF_ITEM_KINDS.text &&
        placed.item.includes(JSON.stringify(CELL_TEXT)),
    );
    const table = cellText?.scopes.at(1);
    if (table === undefined) {
      throw new Error("the cell text has no enclosing table");
    }
    const reported = withReports(
      withFirstEmptied(audit.list, isGlyphRunOf(CELL_TEXT)),
      [
        {
          construct: UNSUPPORTED_CONSTRUCT.measureMismatch,
          pageIndex: 0,
          detail: "seeded",
          item: { story: BODY_STORY, blockId: table },
        },
      ],
    );
    expect(
      displayListDrops(itemsOf(audit), { ...audit, list: reported }),
    ).toEqual([]);
  });

  test("a report that a table was not painted on one page excuses no row on another", async () => {
    const audit = await exported(
      twoPageTable(`<w:p><w:r><w:t>${BODY_TEXT}</w:t></w:r></w:p>`),
    );
    expect(tableRowsByPage(audit)).toEqual([[[0, 1]], [[1, 2]]]);
    const table = itemsOf(audit)
      .find(({ item }) => item.includes(JSON.stringify(BODY_TEXT)))
      ?.scopes.at(1);
    if (table === undefined) {
      throw new Error("the second row's text has no enclosing table");
    }
    const reported = withReports(
      withFirstEmptied(audit.list, isGlyphRunOf(BODY_TEXT)),
      [
        {
          construct: UNSUPPORTED_CONSTRUCT.measureMismatch,
          pageIndex: 0,
          detail: "seeded",
          item: { story: BODY_STORY, blockId: table },
        },
      ],
    );
    const drops = displayListDrops(itemsOf(audit), {
      ...audit,
      list: reported,
    });
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.text}/${PDF_AUDIT_LAYERS.displayList}`,
    ]);
    expect(drops.at(0)?.pageIndex).toBe(1);
  });

  test("a picture whose media is missing is reported by item and is no drop", async () => {
    const audit = await exported(
      PICTURE.replace(PICTURE_RELATIONSHIP_ID, "rIdMissing"),
    );
    expect(
      audit.list.unsupported.filter(({ item }) => item !== undefined),
    ).not.toEqual([]);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test("a floating picture in an endnote flowed with the body is reported by its note", async () => {
    const floating = PICTURE.replace(PICTURE_RELATIONSHIP_ID, "rIdMissing")
      .replace(
        "<wp:inline>",
        `<wp:anchor behindDoc="0">` +
          `<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
          `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>`,
      )
      .replace("<wp:docPr", '<wp:wrapSquare wrapText="bothSides"/><wp:docPr')
      .replace("</wp:inline>", "</wp:anchor>");
    const audit = await exported(
      `<w:p><w:r><w:t>${BODY_TEXT}</w:t></w:r>` +
        `<w:r><w:endnoteReference w:id="1"/></w:r></w:p>`,
      { endnote: floating },
    );
    const stories = audit.list.unsupported.flatMap(({ item }) =>
      item === undefined ? [] : [item.story],
    );
    expect(stories).toEqual([{ kind: "endnote", id: 1 }]);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test("two alike pictures in one endnote paragraph are reported apart", async () => {
    const pictureRun = PICTURE.replace(PICTURE_RELATIONSHIP_ID, "rIdMissing")
      .replace("<w:p>", "")
      .replace("</w:p>", "");
    const audit = await exported(
      `<w:p><w:r><w:t>${BODY_TEXT}</w:t></w:r>` +
        `<w:r><w:endnoteReference w:id="1"/></w:r></w:p>`,
      { endnote: `<w:p>${pictureRun}${pictureRun}</w:p>` },
    );
    const reportedRuns = audit.list.unsupported.flatMap(({ item }) =>
      item?.run === undefined ? [] : [item.run],
    );
    expect(reportedRuns).toHaveLength(2);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test("a table cell's text run the builder skipped names the run", async () => {
    const audit = await exported();
    const drops = displayListDrops(itemsOf(audit), {
      ...audit,
      list: withFirstEmptied(audit.list, isGlyphRunOf(CELL_TEXT)),
    });
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.text}/${PDF_AUDIT_LAYERS.displayList}`,
    ]);
    expect(drops.at(0)?.item).toContain(JSON.stringify(CELL_TEXT));
  });

  test("a text box fill the builder skipped is reported as dropped", async () => {
    const audit = await exported();
    const drops = displayListDrops(itemsOf(audit), {
      ...audit,
      list: withFirstEmptied(audit.list, isBoxFill),
    });
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.shape}/${PDF_AUDIT_LAYERS.displayList}`,
    ]);
  });

  test("a text box outline the builder skipped is reported apart from its fill", async () => {
    const audit = await exported(DASHED_TEXT_BOX);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
    const drops = displayListDrops(itemsOf(audit), {
      ...audit,
      list: withFirstEmptied(audit.list, isDashedOutline),
    });
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.shape}/${PDF_AUDIT_LAYERS.displayList}`,
    ]);
    expect(drops.at(0)?.item).toContain("outline");
  });

  describe("a picture in a rotated text box", () => {
    /** A text box holding `content` beside its text. */
    const boxWith = (content: string): string =>
      TEXT_BOX.replace(
        `<w:p><w:r><w:t>${BOX_TEXT}</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>${BOX_TEXT}</w:t></w:r></w:p>${content}`,
      );

    /** The export rebuilt with its text box turned a quarter. */
    const rotated = async (content: string): Promise<AuditableExport> => {
      const audit = await exported(boxWith(content));
      const { layout, blockLookup, documentFeatures, furniture } =
        audit.laidOut;
      const turned = new Map(
        [...blockLookup].map(([id, entry]) => [
          id,
          entry.block.kind === "textBox"
            ? {
                ...entry,
                block: { ...entry.block, transform: "rotate(90deg)" },
              }
            : entry,
        ]),
      );
      const callerProvider = getMeasureProvider();
      installHeadlessMeasureProvider(NO_FONTS);
      try {
        const builder = buildEveryPage({
          cellTextMode: "print",
          layout,
          blockLookup: turned,
          documentFeatures,
          ...furniture,
        });
        const list = builder.snapshot();
        expect(
          list.pages
            .at(0)
            ?.primitives.some(({ kind }) => kind === "rotateGroup"),
        ).toBe(true);
        return { ...audit, list, imageOf: builder.imageOf };
      } finally {
        setMeasureProvider(callerProvider);
      }
    };

    test("is owned by its own paragraph through the rotation", async () => {
      const audit = await rotated(PICTURE);
      expect(
        itemsOf(audit).filter(({ kind }) => kind === PDF_ITEM_KINDS.picture),
      ).toHaveLength(1);
      expect(displayListFindings(itemsOf(audit), audit)).toEqual({
        drops: [],
        gaps: [],
      });
    });

    test("takes no paint of a picture in another paragraph of the box", async () => {
      const audit = await rotated(`${PICTURE}${PICTURE}`);
      const drops = displayListDrops(itemsOf(audit), {
        ...audit,
        list: withFirstEmptied(audit.list, isImage),
      });
      expect(kindsAndLayers(drops)).toEqual([
        `${PDF_ITEM_KINDS.picture}/${PDF_AUDIT_LAYERS.displayList}`,
      ]);
    });
  });

  test("a picture the export converts is matched by what it was converted to", async () => {
    const audit = await exported(
      PICTURE.replace(PICTURE_RELATIONSHIP_ID, TIFF_RELATIONSHIP_ID),
    );
    expect(audit.list.images.map(({ format }) => format)).toEqual(["png"]);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
    const drops = displayListDrops(itemsOf(audit), {
      ...audit,
      list: withFirstEmptied(audit.list, isImage),
    });
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.picture}/${PDF_AUDIT_LAYERS.displayList}`,
    ]);
  });

  test("a picture the export could not convert is excused only by its report", async () => {
    const audit = await exported(
      PICTURE.replace(PICTURE_RELATIONSHIP_ID, BROKEN_TIFF_RELATIONSHIP_ID),
    );
    expect(audit.list.images).toEqual([]);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
    const drops = displayListDrops(itemsOf(audit), {
      ...audit,
      list: { ...audit.list, unsupported: [] },
    });
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.picture}/${PDF_AUDIT_LAYERS.displayList}`,
    ]);
  });

  test("a paragraph of math is audited as its plain text", async () => {
    const audit = await exported(
      `<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">` +
        `<m:r><m:t>x=1</m:t></m:r></m:oMath></w:p>`,
    );
    expect(
      itemsOf(audit)
        .map(({ item }) => item)
        .join(),
    ).toContain(JSON.stringify("x=1"));
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
    const drops = displayListDrops(itemsOf(audit), {
      ...audit,
      list: withFirstEmptied(audit.list, isGlyphRunOf("x")),
    });
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.text}/${PDF_AUDIT_LAYERS.displayList}`,
    ]);
  });

  test("a hidden run is not expected on the page", async () => {
    const audit = await exported(
      `<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden words</w:t></w:r>` +
        `<w:r><w:t>${BODY_TEXT}</w:t></w:r></w:p>`,
    );
    expect(
      itemsOf(audit)
        .map(({ item }) => item)
        .join(),
    ).not.toContain("Hidden words");
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });
});

describe("headers, footers and footnotes", () => {
  const HEADER_TEXT = "Masthead words";
  const FOOTER_TEXT = "Footline words";
  const NOTE_TEXT = "Noted words";
  const BEHIND_TEXT = "Letterhead words";

  /** A text box behind the header's text, painted before the header slot. */
  const BEHIND_BOX = TEXT_BOX.replace('behindDoc="0"', 'behindDoc="1"')
    .replace("<wp:wrapTopAndBottom/>", "<wp:wrapNone/>")
    .replace(BOX_TEXT, BEHIND_TEXT);

  const TWO_PAGES =
    `<w:p><w:r><w:t>${BODY_TEXT}</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>` +
    `<w:p><w:r><w:br w:type="page"/></w:r><w:r><w:t>${BODY_TEXT}</w:t></w:r></w:p>`;

  const STORIES = {
    header: `<w:p><w:r><w:t>${HEADER_TEXT}</w:t></w:r></w:p>${PICTURE}${BEHIND_BOX}`,
    footer: `<w:p><w:r><w:t>${FOOTER_TEXT}</w:t></w:r></w:p>`,
    footnote: `<w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${NOTE_TEXT}</w:t></w:r></w:p>`,
  } as const satisfies Stories;

  const withStories = () => exported(TWO_PAGES, STORIES);

  const pagesOf = (audit: AuditableExport, text: string): number[] =>
    itemsOf(audit)
      .filter(({ item }) => item.includes(text))
      .flatMap(({ pages }) => Array.from(pages))
      .toSorted((left, right) => left - right);

  test("are expected on every page that shows them, and a clean export drops none", async () => {
    const audit = await withStories();
    expect(audit.list.pages).toHaveLength(2);
    expect(pagesOf(audit, HEADER_TEXT)).toEqual([0, 1]);
    expect(pagesOf(audit, BEHIND_TEXT)).toEqual([0, 1]);
    expect(pagesOf(audit, FOOTER_TEXT)).toEqual([0, 1]);
    expect(pagesOf(audit, NOTE_TEXT)).toEqual([0]);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test.each([0, 1])(
    "a header picture the builder skipped on page %i is a drop on that page",
    async (pageIndex) => {
      const audit = await withStories();
      const drops = displayListDrops(itemsOf(audit), {
        ...audit,
        list: withFirstEmptied(audit.list, isImage, pageIndex),
      });
      expect(drops).toEqual([
        {
          pageIndex,
          kind: PDF_ITEM_KINDS.picture,
          layer: PDF_AUDIT_LAYERS.displayList,
          item: expect.stringContaining("header:rIdHeader: "),
        },
      ]);
    },
  );

  test("drops come in page order, whatever story they are in", async () => {
    const audit = await withStories();
    const list = withFirstEmptied(
      withFirstEmptied(audit.list, isGlyphRunOf(BODY_TEXT), 1),
      isImage,
      0,
    );
    expect(
      displayListDrops(itemsOf(audit), { ...audit, list }).map(
        ({ pageIndex, kind }) => [pageIndex, kind],
      ),
    ).toEqual([
      [0, PDF_ITEM_KINDS.picture],
      [1, PDF_ITEM_KINDS.text],
    ]);
  });

  test("a header picture reported on one page does not take the one drawn on the next", async () => {
    const audit = await withStories();
    const picture = itemsOf(audit).find(
      ({ kind, pages }) => kind === PDF_ITEM_KINDS.picture && pages.has(0),
    );
    const blockId = picture?.scopes.at(0);
    if (picture === undefined || blockId === undefined) {
      throw new Error("the header places no picture on the first page");
    }
    const reported = withReports(withFirstEmptied(audit.list, isImage, 0), [
      {
        construct: UNSUPPORTED_CONSTRUCT.imageSource,
        pageIndex: 0,
        detail: "header image: seeded",
        item: {
          story: picture.story,
          blockId,
          ...(picture.run === undefined ? {} : { run: picture.run }),
        },
      },
    ]);
    expect(
      displayListDrops(itemsOf(audit), { ...audit, list: reported }),
    ).toEqual([]);
  });

  test.each([
    ["header", HEADER_TEXT, 1],
    ["header", BEHIND_TEXT, 0],
    ["footer", FOOTER_TEXT, 1],
    ["footnote", NOTE_TEXT, 0],
  ] as const)(
    "%s text the builder skipped is a drop on its page, whatever the body paints",
    async (story, text, pageIndex) => {
      const audit = await withStories();
      const drops = displayListDrops(itemsOf(audit), {
        ...audit,
        list: withFirstEmptied(audit.list, isGlyphRunOf(text), pageIndex),
      });
      expect(drops).toEqual([
        {
          pageIndex,
          kind: PDF_ITEM_KINDS.text,
          layer: PDF_AUDIT_LAYERS.displayList,
          item: expect.stringContaining(`${story}:`),
        },
      ]);
    },
  );

  describe("a footnote continued on the next page", () => {
    const NOTE_LINES = Array.from(
      { length: 60 },
      (_, index) =>
        `Annotation${String.fromCodePoint(0x41 + (index % 26))}${String(index)}`,
    );
    const LONG_NOTE =
      `<w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${NOTE_LINES[0] ?? ""}</w:t></w:r></w:p>` +
      NOTE_LINES.slice(1)
        .map((line) => `<w:p><w:r><w:t>${line}</w:t></w:r></w:p>`)
        .join("");
    const withLongNote = () =>
      exported(
        `<w:p><w:r><w:t>${BODY_TEXT}</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>`,
        { footnote: LONG_NOTE },
      );

    /** The pages the audit expects a note line on. */
    const notePages = (audit: AuditableExport, line: string): number[] =>
      itemsOf(audit)
        .filter(({ item }) => item.includes(`${line}" in block`))
        .flatMap(({ pages }) => Array.from(pages));

    test("each line is expected once, on the page that shows it, and a clean export drops none", async () => {
      const audit = await withLongNote();
      expect(audit.laidOut.layout.pages.at(1)?.footnoteWindows).toHaveLength(1);
      const pages = NOTE_LINES.map((line) => notePages(audit, line));
      expect(pages.every((linePages) => linePages.length === 1)).toBe(true);
      // In note order, from the reference's page through every page after it.
      const lastPage = audit.list.pages.length - 1;
      expect(pages.flat()).toEqual(pages.flat().toSorted((a, b) => a - b));
      expect(new Set(pages.flat())).toEqual(
        new Set(Array.from({ length: lastPage + 1 }, (_, index) => index)),
      );
      expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
    });

    test("a line the builder skipped on a later page is a drop there", async () => {
      const audit = await withLongNote();
      const lastPage = audit.list.pages.length - 1;
      expect(lastPage).toBeGreaterThan(0);
      const line = NOTE_LINES.at(-1) ?? "";
      expect(notePages(audit, line)).toEqual([lastPage]);
      const drops = displayListDrops(itemsOf(audit), {
        ...audit,
        list: withFirstEmptied(audit.list, isGlyphRunOf(line), lastPage),
      });
      expect(drops).toEqual([
        {
          pageIndex: lastPage,
          kind: PDF_ITEM_KINDS.text,
          layer: PDF_AUDIT_LAYERS.displayList,
          item: expect.stringContaining(`footnote:1: text run "${line}"`),
        },
      ]);
    });
  });
});

describe("a layout the audit cannot enumerate fails", () => {
  test("a layout with no pages", async () => {
    const { laidOut } = await exported();
    const empty = { ...laidOut, layout: { ...laidOut.layout, pages: [] } };
    expect(layoutInventory(empty).gaps).toEqual([{ kind: AUDIT_GAPS.noPages }]);
  });

  test("a fragment whose block the lookup lacks", async () => {
    const { laidOut } = await exported();
    const fragment = laidOut.layout.pages.at(0)?.fragments.at(0);
    if (fragment === undefined) {
      throw new Error("the first page places nothing");
    }
    const blockLookup = new Map(laidOut.blockLookup);
    blockLookup.delete(String(fragment.blockId));
    expect(layoutInventory({ ...laidOut, blockLookup }).gaps).toContainEqual({
      kind: AUDIT_GAPS.missingBlock,
      pageIndex: 0,
      blockId: String(fragment.blockId),
    });
  });

  test("a table row of only a field that draws nothing, on a page of its own, holds nothing", async () => {
    const audit = await exported(
      twoPageTable(`<w:p><w:fldSimple w:instr=" MERGEFIELD Empty "/></w:p>`),
    );
    expect(tableRowsByPage(audit)).toEqual([[[0, 1]], [[1, 2]]]);
    expect(layoutInventory(audit.laidOut).gaps).toEqual([]);
  });

  test("a page whose only content is a field that draws nothing holds nothing", async () => {
    const audit = await exported(
      `<w:p><w:fldSimple w:instr=" MERGEFIELD Empty "/></w:p>`,
    );
    expect(layoutInventory(audit.laidOut).gaps).toEqual([]);
  });
});

describe("a story the audit checks nothing in fails", () => {
  const EMPTY_FIELD = `<w:p><w:fldSimple w:instr=" MERGEFIELD Empty "/></w:p>`;
  const HEADER_STORY = { kind: "header", rId: "rIdHeader" } as const;
  const ONE_PAGE = `<w:p><w:r><w:t>${BODY_TEXT}</w:t></w:r></w:p>`;

  test("a header of only a field that draws nothing holds no content", async () => {
    const audit = await exported(ONE_PAGE, { header: EMPTY_FIELD });
    expect(
      itemsOf(audit).filter(({ story }) => story.kind === "header"),
    ).toEqual([]);
    expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
  });

  test("a header field that draws text the builder skipped is a drop", async () => {
    const audit = await exported(ONE_PAGE, { header: MERGE_FIELD });
    const drops = displayListDrops(itemsOf(audit), {
      ...audit,
      list: withFirstEmptied(audit.list, isGlyphRunOf(FIELD_RESULT), 0),
    });
    expect(drops).toEqual([
      {
        pageIndex: 0,
        kind: PDF_ITEM_KINDS.text,
        layer: PDF_AUDIT_LAYERS.displayList,
        item: expect.stringContaining("header:rIdHeader: field"),
      },
    ]);
  });

  /** The export with its first picture on the first page unpainted, and reported. */
  const withPictureReported = (
    audit: AuditableExport,
    story: DisplayUnsupportedItem["story"],
    construct: DisplayUnsupported["construct"],
  ): AuditableExport => {
    const picture = itemsOf(audit).find(
      ({ kind }) => kind === PDF_ITEM_KINDS.picture,
    );
    const blockId = picture?.scopes.at(0);
    if (picture === undefined || blockId === undefined) {
      throw new Error("the export places no picture");
    }
    return {
      ...audit,
      list: withReports(withFirstEmptied(audit.list, isImage, 0), [
        {
          construct,
          pageIndex: 0,
          detail: "image: seeded",
          item: {
            story,
            blockId,
            ...(picture.run === undefined ? {} : { run: picture.run }),
          },
        },
      ]),
    };
  };

  test.each([
    ["a document", PICTURE, {}, BODY_STORY],
    ["a header", ONE_PAGE, { header: PICTURE }, HEADER_STORY],
  ] as const)(
    "%s whose every item a layout integrity report excuses",
    async (_, body, stories, story) => {
      const audit = withPictureReported(
        await exported(body, stories),
        story,
        UNSUPPORTED_CONSTRUCT.missingBlock,
      );
      expect(auditFindings(audit).unwrap()).toEqual({
        drops: [],
        gaps: [{ kind: AUDIT_GAPS.excusedStory, pageIndex: 0, story }],
      });
    },
  );

  test.each([
    ["a document", PICTURE, {}, BODY_STORY],
    ["a header", ONE_PAGE, { header: PICTURE }, HEADER_STORY],
  ] as const)(
    "%s whose every item an item-level report excuses is a known gap, not an audit gap",
    async (_, body, stories, story) => {
      const audit = withPictureReported(
        await exported(body, stories),
        story,
        UNSUPPORTED_CONSTRUCT.imageFormat,
      );
      expect(auditFindings(audit).unwrap()).toEqual({ drops: [], gaps: [] });
    },
  );

  test("a reported picture does not take the paint of an identical one drawn beside it", async () => {
    const audit = await exported(ONE_PAGE, { header: `${PICTURE}${PICTURE}` });
    const pictures = itemsOf(audit).filter(
      ({ kind }) => kind === PDF_ITEM_KINDS.picture,
    );
    expect(pictures).toHaveLength(2);
    const reported = withPictureReported(
      audit,
      HEADER_STORY,
      UNSUPPORTED_CONSTRUCT.imageFormat,
    );
    expect(
      displayListDrops(itemsOf(audit), { ...audit, list: reported.list }),
    ).toEqual([]);
  });
});

describe("an item claims only its own report and its own paint", () => {
  const HEADER_STORY = { kind: "header", rId: "rIdHeader" } as const;
  const HEADER_TEXT = "Masthead words";
  const PICTURE_RUN = PICTURE.replace("<w:p>", "").replace("</w:p>", "");
  /** A paragraph that opens with the picture and runs onto the next page. */
  const SPANNING = `<w:p>${PICTURE_RUN}<w:r><w:t>${"Spanning words ".repeat(250)}</w:t></w:r></w:p>`;
  const TWIN = "Twin";
  /** Two alike runs of one paragraph, which glyphs cannot tell apart. */
  const TWINS = `<w:p><w:r><w:t>${TWIN}</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>${TWIN}</w:t></w:r></w:p>`;

  const spanningPicture = (audit: AuditableExport) => {
    const picture = itemsOf(audit).find(
      ({ kind, pages }) => kind === PDF_ITEM_KINDS.picture && pages.size > 1,
    );
    if (picture === undefined) {
      throw new Error("no picture is placed on more than one page");
    }
    return picture;
  };

  /** The spanning paragraph reported unpainted on its second page. */
  const spanningReport = (audit: AuditableExport): DisplayUnsupported => ({
    construct: UNSUPPORTED_CONSTRUCT.measureMismatch,
    pageIndex: 1,
    detail: "seeded",
    item: { story: BODY_STORY, blockId: spanningPicture(audit).scopes[0] },
  });

  /**
   * The text box's outline left unpainted and reported as the builder reports
   * an outline colour it cannot resolve, its drawn fill kept.
   */
  const withOutlineReported = (
    audit: AuditableExport,
    list = audit.list,
  ): DisplayList => {
    const outline = itemsOf(audit).find(
      (placed) =>
        placed.kind === PDF_ITEM_KINDS.shape &&
        placed.shape === UNSUPPORTED_ITEM_PARTS.textBoxOutline,
    );
    if (outline === undefined) {
      throw new Error("the export places no text box outline");
    }
    return withReports(withFirstEmptied(list, isDashedOutline), [
      {
        construct: UNSUPPORTED_CONSTRUCT.unresolvedColor,
        pageIndex: Math.min(...outline.pages),
        detail: "text box outline: seeded",
        item: {
          story: BODY_STORY,
          blockId: outline.scopes[0],
          part: UNSUPPORTED_ITEM_PARTS.textBoxOutline,
        },
      },
    ]);
  };

  test("a text box's drawn fill is not excused by the report about its outline", async () => {
    const audit = await exported(DASHED_TEXT_BOX);
    expect(
      displayListFindings(itemsOf(audit), {
        ...audit,
        list: withOutlineReported(audit),
      }),
    ).toEqual({ drops: [], gaps: [] });
  });

  test("a reported picture on two pages leaves its paint to no other picture", async () => {
    const audit = await exported(`${PICTURE}${SPANNING}`);
    expect([...spanningPicture(audit).pages]).toEqual([0, 1]);
    const list = withReports(withFirstEmptied(audit.list, isImage, 0), [
      spanningReport(audit),
    ]);
    expect(displayListDrops(itemsOf(audit), { ...audit, list: list })).toEqual([
      {
        pageIndex: 0,
        kind: PDF_ITEM_KINDS.picture,
        layer: PDF_AUDIT_LAYERS.displayList,
        item: expect.not.stringContaining(spanningPicture(audit).scopes[0]),
      },
    ]);
  });

  test(
    "the order of the items and of the reports changes no finding",
    async () => {
      const audit = await exported(
        `${PICTURE}${SPANNING}${DASHED_TEXT_BOX}${TWINS}`,
        { header: `<w:p><w:r><w:t>${HEADER_TEXT}</w:t></w:r></w:p>` },
      );
      const headerText = itemsOf(audit).find(
        ({ story, pages }) => story.kind === HEADER_STORY.kind && pages.has(0),
      );
      if (headerText === undefined) {
        throw new Error("the header places no text on the first page");
      }
      const list = withReports(
        withOutlineReported(
          audit,
          withFirstEmptied(
            withFirstEmptied(audit.list, isGlyphRunOf(TWIN)),
            isImage,
            0,
          ),
        ),
        [
          spanningReport(audit),
          {
            construct: UNSUPPORTED_CONSTRUCT.missingBlock,
            pageIndex: 0,
            detail: "seeded",
            item: { story: HEADER_STORY, blockId: headerText.scopes[0] },
          },
        ],
      );
      const items = itemsOf(audit);
      const sorted = <T>(values: readonly T[]): string[] =>
        values.map((value) => JSON.stringify(value)).toSorted();
      const findingsOf = (
        ordered: readonly (typeof items)[number][],
        reports: readonly DisplayUnsupported[],
      ) => {
        const { drops, gaps } = displayListFindings(ordered, {
          ...audit,
          list: {
            ...list,
            unsupported: reports,
          },
        });
        return { drops: sorted(drops), gaps: sorted(gaps) };
      };
      const expected = findingsOf(items, list.unsupported);
      expect(
        displayListFindings(items, { ...audit, list: list }).drops.map(
          ({ kind }) => kind,
        ),
      ).toEqual([PDF_ITEM_KINDS.picture, PDF_ITEM_KINDS.text]);
      expect(expected.gaps).toEqual(
        sorted([
          { kind: AUDIT_GAPS.excusedStory, pageIndex: 0, story: HEADER_STORY },
        ]),
      );
      const permutationOf = <T>(values: readonly T[]) =>
        fc.shuffledSubarray([...values], {
          minLength: values.length,
          maxLength: values.length,
        });
      await assertProperty(
        fc.property(
          permutationOf(items),
          permutationOf(list.unsupported),
          (ordered, reports) => {
            expect(findingsOf(ordered, reports)).toEqual(expected);
          },
        ),
        { id: "pdf-export claims do not depend on item or report order" },
      );
    },
    propertyTestTimeout(5_000),
  );
});

describe("content streams", () => {
  /** A one-page PDF whose page content stream has the given filter entry. */
  const pdfWith = (filter: string, data: Uint8Array): Uint8Array => {
    const head =
      `%PDF-1.7\n1 0 obj\n<</Type /Catalog /Pages 2 0 R>>\nendobj\n` +
      `2 0 obj\n<</Type /Pages /Kids [3 0 R] /Count 1>>\nendobj\n` +
      `3 0 obj\n<</Type /Page /Parent 2 0 R /Contents 4 0 R>>\nendobj\n` +
      `4 0 obj\n<<${filter}/Length ${String(data.length)}>>\nstream\n`;
    const tail = `\nendstream\nendobj\n%%EOF\n`;
    return new Uint8Array([
      ...Buffer.from(head, "latin1"),
      ...data,
      ...Buffer.from(tail, "latin1"),
    ]);
  };
  const CONTENT = Buffer.from("BT\nET\n", "latin1");

  test.each([
    { name: "no filter", filter: "", data: CONTENT },
    {
      name: "FlateDecode",
      filter: "/Filter /FlateDecode",
      data: deflateSync(CONTENT),
    },
  ])("reads a stream with $name", ({ filter, data }) => {
    expect(pageContentStreams(pdfWith(filter, data)).unwrap()).toEqual([
      "BT\nET\n",
    ]);
  });

  test.each([
    { name: "another filter", filter: "/Filter /LZWDecode", data: CONTENT },
    {
      name: "a filter array",
      filter: "/Filter [/FlateDecode]",
      data: deflateSync(CONTENT),
    },
    {
      name: "data that does not inflate",
      filter: "/Filter /FlateDecode",
      data: CONTENT,
    },
  ])("fails a stream with $name, without throwing", ({ filter, data }) => {
    expect(pageContentStreams(pdfWith(filter, data)).isErr()).toBe(true);
  });

  test("a text object that shows no text is not a painted text run", async () => {
    const audit = await exported(
      `<w:p><w:r><w:t>${BODY_TEXT}</w:t></w:r></w:p>`,
    );
    const [stream = ""] = pageContentStreams(audit.written.bytes).unwrap();
    const written = (content: string) => ({
      bytes: pdfWith("", Buffer.from(content, "latin1")),
      unsupported: [],
    });
    expect(pdfDrops(audit.list, written(stream)).unwrap()).toEqual([]);
    const withoutText = stream
      .split("\n")
      .filter((line) => !/ T[Jj]$/u.test(line))
      .join("\n");
    expect(withoutText).toContain("BT");
    expect(
      kindsAndLayers(pdfDrops(audit.list, written(withoutText)).unwrap()),
    ).toEqual([`${PDF_ITEM_KINDS.text}/${PDF_AUDIT_LAYERS.pdf}`]);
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

  test("a dashed outline the painter skipped is reported as dropped", async () => {
    const audit = await exported(DASHED_TEXT_BOX);
    expect(pdfDrops(audit.list, audit.written).unwrap()).toEqual([]);
    const drops = pdfDrops(
      audit.list,
      await writtenWithout(audit.list, isDashedOutline),
    ).unwrap();
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.shape}/${PDF_AUDIT_LAYERS.pdf}`,
    ]);
  });

  test("a drawn picture's reported omission does not excuse the painter skipping it", async () => {
    const audit = await exported(PICTURE);
    const [source] = audit.list.images;
    if (source === undefined) {
      throw new Error("the export holds no image");
    }
    // The export's picture, as a vector picture that leaves one part out.
    const list: DisplayList = {
      ...audit.list,
      images: [
        {
          bytes: source.bytes,
          pixelWidth: source.pixelWidth,
          pixelHeight: source.pixelHeight,
          format: "svg",
          vector: {
            status: "drawn",
            picture: {
              widthPx: 10,
              heightPx: 10,
              marks: [],
              omissions: ["seeded omission"],
            },
          },
        },
      ],
    };
    const written = (
      await writeDisplayListPdf(list, {
        fonts: NO_FONTS,
        timestamp: FIXED_TIMESTAMP,
      })
    ).unwrap();
    expect(written.unsupported).not.toEqual([]);
    expect(pdfDrops(list, written).unwrap()).toEqual([]);
    const drops = pdfDrops(list, {
      bytes: (await writtenWithout(list, isImage)).bytes,
      unsupported: written.unsupported,
    }).unwrap();
    expect(kindsAndLayers(drops)).toEqual([
      `${PDF_ITEM_KINDS.picture}/${PDF_AUDIT_LAYERS.pdf}`,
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

describe("a corpus file", () => {
  test("that cannot be read is unreadable rather than an export failure", async () => {
    const directory = mkdtempSync(join(tmpdir(), "pdf-export-audit-"));
    const outcome = await auditCorpusEntry({
      absolutePath: join(directory, "absent.docx"),
      sha256: "0".repeat(64),
    });
    expect(outcome.kind).toBe("unreadable");
  });
});

describe("an export that fails", () => {
  test("is an expected refusal only by the parser error the list names", async () => {
    const nested = "<w:sdt><w:sdtContent>".repeat(3000);
    const closed = "</w:sdtContent></w:sdt>".repeat(3000);
    const audit = await auditPdfExport(
      await packageWithBody(`${nested}<w:p/>${closed}`),
    );
    if (audit.status !== "export-failed") {
      throw new Error("the nested package was exported");
    }
    const refusals = await loadExpectedRefusals();
    expect(isExpectedRefusal(refusals, audit.cause)).toBe(true);
    expect(isExpectedRefusal(refusals, new Error("another failure"))).toBe(
      false,
    );
    expect(isExpectedRefusal(refusals, undefined)).toBe(false);
  });
});

describe("the expected drops", () => {
  const entry = {
    document: "source/a.docx",
    sha256: "a".repeat(64),
    page: 1,
    kind: "text",
    item: 'text run "cut"',
    reason: "The row is too low.",
  } as const satisfies ExpectedPdfDrop;
  const dropAt = (position: string) => ({
    ...entry,
    item: `${entry.item} in block ${position}`,
  });
  const drop = dropAt("block-4, model 7-10");
  const checked = new Set([entry.sha256]);

  test("name files and drops as the corpus and the audit do", async () => {
    const drops = await loadExpectedPdfDrops();
    const { sources } = await loadCorpusLock();
    const locked = new Set(
      sources.flatMap(({ files }) =>
        files.map((file) => `${basename(file.path)} ${file.sha256}`),
      ),
    );
    for (const { document, sha256, item } of drops) {
      expect(locked).toContain(`${document} ${sha256}`);
      expect(item).not.toContain(" in block ");
    }
  });

  test("answer for their item wherever it stands, once", () => {
    const moved = dropAt("block-9, model 70-73");
    expect(
      partitionPdfDrops({ drops: [moved], expected: [entry], checked }),
    ).toEqual({ unexpected: [], expected: [moved], gone: [] });
    expect(
      partitionPdfDrops({ drops: [drop, moved], expected: [entry], checked }),
    ).toEqual({ unexpected: [moved], expected: [drop], gone: [] });
  });

  test("answer for no other file, page, kind or text", () => {
    for (const other of [
      { sha256: "b".repeat(64) },
      { page: 2 },
      { kind: "picture" as const },
      { item: 'text run "other" in block block-4, model 7-10' },
    ])
      expect(
        partitionPdfDrops({
          drops: [{ ...drop, ...other }],
          expected: [entry],
          checked,
        }),
      ).toEqual({
        unexpected: [{ ...drop, ...other }],
        expected: [],
        gone: [entry],
      });
  });

  test("are gone only once their file was checked", () => {
    const run = (files: ReadonlySet<string>) =>
      partitionPdfDrops({ drops: [], expected: [entry], checked: files }).gone;
    expect(run(checked)).toEqual([entry]);
    expect(run(new Set())).toEqual([]);
  });
});
