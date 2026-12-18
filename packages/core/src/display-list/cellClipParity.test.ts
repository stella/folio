/**
 * Both painters clip a table cell the same way: the display list a PDF is
 * written from, and the editor's page painter. A cell clips content that
 * overflows its box; a cell that floats content of its own clips only its
 * flow content and paints the floating content above it, and above every
 * later cell of the table. Each clip case marks one paragraph and counts the
 * copies each painter leaves visible.
 */

import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { installHeadlessMeasureProvider } from "../fonts/headlessMeasure";
import { layoutDocxHeadless } from "../headless-layout";
import { clearAllCaches } from "../layout-engine/measure/cache";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "../layout-engine/measure/measureProvider";
import {
  fakeDocument,
  type FakeElement,
} from "../layout-painter/__tests__/fakeDom";
import { renderPage } from "../layout-painter/renderPage";
import { TABLE_CLASS_NAMES } from "../layout-painter/renderTable";
import { LAYOUT_IMAGE_CLASSES } from "../render-dom/imageClassNames";
import { buildDisplayList } from "./build/buildDisplayList";
import type { DisplayGlyphRun, DisplayList, DisplayPrimitive } from "./types";

const WORDPROCESSING =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const RELATIONSHIPS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATIONSHIPS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const DRAWING =
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const DRAWINGML = "http://schemas.openxmlformats.org/drawingml/2006/main";
const SHAPES =
  "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const PICTURE = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const IMAGE_RELATIONSHIP = `${RELATIONSHIPS}/image`;
/** A real 1x1 PNG, so both painters have a picture to decode. */
const ONE_PIXEL_PNG_BASE64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

const OPEN_MARK = "AAQ";
const CLOSE_MARK = "QBB";
const MARKED = new RegExp(`${OPEN_MARK}(.*?)${CLOSE_MARK}`, "gu");
const marks = (text: string): number =>
  [...text.replace(/\s+/gu, "").matchAll(MARKED)].length;

const text = (value: string): string =>
  `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const paragraph = (content: string): string => `<w:p>${content}</w:p>`;
const MARKED_TEXT = text(`${OPEN_MARK} marked ${CLOSE_MARK}`);
const table = (rows: string): string =>
  `<w:tbl><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>${rows}</w:tbl>`;
const tableRow = (
  content: string,
  properties = "",
  cellProperties = "",
): string =>
  `<w:tr><w:trPr>${properties}</w:trPr><w:tc>` +
  `<w:tcPr><w:tcW w:w="9000" w:type="dxa"/>${cellProperties}</w:tcPr>` +
  `${content}</w:tc></w:tr>`;
/** 12 pt top and bottom borders: the widest a cell border takes. */
const THICK_BORDERS =
  "<w:tcBorders>" +
  '<w:top w:val="single" w:sz="96" w:color="000000"/>' +
  '<w:bottom w:val="single" w:sz="96" w:color="000000"/>' +
  "</w:tcBorders>";
const TWIPS_PER_PX = 15;
/** A fixed row height (`w:hRule="exact"`) of `twips`. */
const exactRow = (twips: number): string =>
  `<w:trHeight w:val="${String(twips)}" w:hRule="exact"/>`;
/** Two inches: past any one-line cell. */
const BELOW_THE_CELL_EMU = 1_828_800;
/** Lines a 300-twip fixed row cannot hold. */
const OVERFLOWING_LINES = paragraph(text("Fixed")).repeat(4);

/** A text box floating `offsetEmu` below its paragraph, holding `content`. */
const floatingTextBox = (content: string, offsetEmu = 0): string =>
  '<w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${String(offsetEmu)}</wp:posOffset></wp:positionV>` +
  '<wp:extent cx="1828800" cy="457200"/><wp:wrapNone/><wp:docPr id="1" name="Text box"/>' +
  `<a:graphic><a:graphicData uri="${SHAPES}"><wps:wsp>` +
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
  `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/>` +
  "</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";

/** A picture floating from its paragraph, laid out in its cell. */
const FLOATING_PICTURE =
  '<w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="457200" cy="457200"/><wp:wrapNone/><wp:docPr id="2" name="Picture"/>' +
  `<a:graphic><a:graphicData uri="${PICTURE}"><pic:pic>` +
  '<pic:nvPicPr><pic:cNvPr id="2" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rIdPicture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
  "</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>";

const packageOf = async (body: string): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<Relationships xmlns="${PACKAGE_RELATIONSHIPS}"><Relationship Id="rId1" Type="${RELATIONSHIPS}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `<Relationships xmlns="${PACKAGE_RELATIONSHIPS}"><Relationship Id="rIdPicture" Type="${IMAGE_RELATIONSHIP}" Target="media/picture.png"/></Relationships>`,
  );
  zip.set(
    "word/media/picture.png",
    new Uint8Array(Buffer.from(ONE_PIXEL_PNG_BASE64, "base64")),
  );
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="${WORDPROCESSING}" xmlns:r="${RELATIONSHIPS}" xmlns:wp="${DRAWING}" xmlns:a="${DRAWINGML}" xmlns:wps="${SHAPES}" xmlns:pic="${PICTURE}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
  );
  return (await zip.generate()).buffer;
};

/** The glyph runs a page shows: a clip group hides those it cuts off. */
const glyphRunsOf = (
  primitives: readonly DisplayPrimitive[],
  visible = { top: -Infinity, bottom: Infinity },
): DisplayGlyphRun[] =>
  primitives.flatMap((primitive) => {
    switch (primitive.kind) {
      case "glyphRun":
        return visible.top <= primitive.baselineYPx &&
          primitive.baselineYPx < visible.bottom
          ? [primitive]
          : [];
      case "clipGroup":
        return glyphRunsOf(primitive.children, {
          top: Math.max(visible.top, primitive.rect.yPx),
          bottom: Math.min(
            visible.bottom,
            primitive.rect.yPx + primitive.rect.heightPx,
          ),
        });
      case "rotateGroup":
      case "opacityGroup":
        return glyphRunsOf(primitive.children, visible);
      default:
        return [];
    }
  });

const pxOf = (value: string | undefined): number | undefined =>
  value?.endsWith("px") === true ? Number.parseFloat(value) : undefined;

const offsetOf = (element: FakeElement): number =>
  element.style["position"] === "absolute"
    ? (pxOf(element.style["top"]) ?? 0)
    : 0;

/** A CSS border's width, from its `width style color` shorthand. */
const cssBorderOf = (value: string | undefined): number =>
  pxOf(value?.split(" ").at(0)) ?? 0;

/**
 * Where a cell's content element starts, from the top of the cell: absolute
 * content sits at its `top` in the padding box, inside the CSS top border.
 */
const contentTopIn = (cell: FakeElement, content: FakeElement): number =>
  content.style["position"] === "absolute"
    ? cssBorderOf(cell.style["borderTop"]) + offsetOf(content)
    : (pxOf((cell.style["padding"] ?? "").split(" ").at(0)) ?? 0);

const holdsCell = (element: FakeElement): boolean =>
  element.className === TABLE_CLASS_NAMES.cell ||
  element.children.some((child) => holdsCell(child));

/**
 * The marked copies the page painter's CSS leaves visible in table cells, read
 * off the styles it sets, with `top` the element's offset and `clipBottom`
 * what its ancestors clip below, both from the same origin. A cell clips its
 * content with `overflow: hidden`, or a cell that floats content clips its
 * content element instead and paints its floating layers unclipped. Absolute
 * elements sit at their `top`; content blocks stack by their explicit heights.
 */
const visibleInPainterCells = (
  element: FakeElement,
  top = 0,
  clipBottom = Number.POSITIVE_INFINITY,
): number => {
  if (element.className !== TABLE_CLASS_NAMES.cell) {
    let visible = 0;
    for (const child of element.children) {
      visible += visibleInPainterCells(
        child,
        top + offsetOf(child),
        clipBottom,
      );
    }
    return visible;
  }
  const height = pxOf(element.style["height"]) ?? Number.POSITIVE_INFINITY;
  const cellBottom =
    element.style["overflow"] === "hidden"
      ? Math.min(clipBottom, top + height)
      : clipBottom;
  let visible = 0;
  for (const child of element.children) {
    // A floating layer covers the cell; each box in it sits at its own top.
    if (child.className !== TABLE_CLASS_NAMES.cellContent) {
      const layerTop = top + offsetOf(child);
      for (const floating of child.children) {
        if (layerTop + offsetOf(floating) < cellBottom) {
          visible += marks(floating.textContent ?? "");
        }
      }
      continue;
    }
    const contentTop = top + contentTopIn(element, child);
    let contentBottom = cellBottom;
    if (child.style["overflow"] === "hidden") {
      contentBottom = Math.min(
        contentBottom,
        contentTop + (pxOf(child.style["height"]) ?? Infinity),
      );
    }
    let y = contentTop;
    for (const block of child.children) {
      if (holdsCell(block)) {
        visible += visibleInPainterCells(block, y, contentBottom);
      } else if (y + (pxOf(block.style["paddingTop"]) ?? 0) < contentBottom) {
        visible += marks(block.textContent ?? "");
      }
      y += pxOf(block.style["height"]) ?? 0;
    }
  }
  return visible;
};

type Painted = {
  readonly list: DisplayList;
  readonly pages: readonly FakeElement[];
};

/**
 * Lays out and paints with the headless measurer, then puts back whichever
 * provider was installed, and empties the measure caches on both sides, so
 * neither this file nor later ones read measurements another provider made.
 */
const paint = async (body: string): Promise<Painted> => {
  const installed = getMeasureProvider();
  clearAllCaches();
  installHeadlessMeasureProvider({ load: () => [] });
  try {
    return await paintHeadless(body);
  } finally {
    setMeasureProvider(installed);
    clearAllCaches();
  }
};

const paintHeadless = async (body: string): Promise<Painted> => {
  const laidOut = await layoutDocxHeadless(await packageOf(body), {
    pageGap: 0,
  });
  if (laidOut.isErr()) {
    throw laidOut.error;
  }
  const { layout, blockLookup, documentFeatures, furniture, embeddedFonts } =
    laidOut.value;
  const list = buildDisplayList({
    layout,
    blockLookup,
    documentFeatures,
    ...furniture,
    embeddedFonts,
  });
  // SAFETY: the fake implements every DOM member the painter calls.
  const document = fakeDocument as unknown as Document;
  const pages = layout.pages.map(
    (page) =>
      // SAFETY: the painter built the element with the fake document.
      renderPage(
        page,
        {
          pageNumber: page.logicalNumber,
          totalPages: layout.pages.length,
          section: "body",
        },
        { blockLookup, document },
      ) as unknown as FakeElement,
  );
  return { list, pages };
};

type Visible = { readonly displayList: number; readonly pagePainter: number };

const visibleCopies = async (body: string): Promise<Visible> => {
  const { list, pages } = await paint(body);
  const displayList = list.pages.reduce(
    (sum, page) =>
      sum +
      marks(
        glyphRunsOf(page.primitives)
          .map((run) => run.text)
          .join(""),
      ),
    0,
  );
  let pagePainter = 0;
  for (const page of pages) {
    pagePainter += visibleInPainterCells(page);
  }
  return { displayList, pagePainter };
};

/** The pictures the display list paints. */
const imagesOf = (primitives: readonly DisplayPrimitive[]): number => {
  let count = 0;
  for (const primitive of primitives) {
    switch (primitive.kind) {
      case "image":
        count += 1;
        break;
      case "clipGroup":
      case "rotateGroup":
      case "opacityGroup":
        count += imagesOf(primitive.children);
        break;
      default:
        break;
    }
  }
  return count;
};

/** The pictures the page painter floats out of table cells. */
const cellFloatingPicturesOf = (element: FakeElement): number => {
  let count =
    element.className === LAYOUT_IMAGE_CLASSES.cellFloatingImage ? 1 : 0;
  for (const child of element.children) {
    count += cellFloatingPicturesOf(child);
  }
  return count;
};

/** The display list's glyph runs in paint order. */
const glyphRunOrder = (
  primitives: readonly DisplayPrimitive[],
): readonly string[] =>
  primitives.flatMap((primitive) => {
    switch (primitive.kind) {
      case "glyphRun":
        return [primitive.text];
      case "clipGroup":
      case "rotateGroup":
      case "opacityGroup":
        return glyphRunOrder(primitive.children);
      default:
        return [];
    }
  });

const zIndexOf = (element: FakeElement): number | undefined => {
  const position = element.style["position"];
  const zIndex = element.style["zIndex"];
  return position !== undefined &&
    position !== "" &&
    position !== "static" &&
    zIndex !== undefined &&
    zIndex !== "" &&
    zIndex !== "auto"
    ? Number(zIndex)
    : undefined;
};

const ownTextOf = (element: FakeElement): string => {
  const childText = element.children.map((child) => child.textContent).join("");
  return element.textContent.slice(
    0,
    element.textContent.length - childText.length,
  );
};

/**
 * The page painter's text in CSS paint order, for the positioned layers it
 * uses: an element with a `z-index` paints as one stacking context after the
 * flow content of the context it sits in, in `z-index` order.
 */
const textPaintOrder = (context: FakeElement): readonly string[] => {
  const flow: string[] = [];
  const stacked: { readonly zIndex: number; readonly element: FakeElement }[] =
    [];
  const visit = (element: FakeElement): void => {
    const own = ownTextOf(element);
    if (own !== "") {
      flow.push(own);
    }
    for (const child of element.children) {
      const zIndex = zIndexOf(child);
      if (zIndex === undefined) {
        visit(child);
      } else {
        stacked.push({ zIndex, element: child });
      }
    }
  };
  visit(context);
  const ordered = stacked.toSorted((a, b) => a.zIndex - b.zIndex);
  return [
    ...ordered
      .filter(({ zIndex }) => zIndex < 0)
      .flatMap(({ element }) => textPaintOrder(element)),
    ...flow,
    ...ordered
      .filter(({ zIndex }) => zIndex >= 0)
      .flatMap(({ element }) => textPaintOrder(element)),
  ];
};

/** Where `top` paints against the last of `bottom`, compared without spaces. */
const stacking = (
  order: readonly string[],
  { top, bottom }: { readonly top: string; readonly bottom: string },
): "above" | "below" | "missing" => {
  const squeezed = order.map((value) => value.replace(/\s+/gu, ""));
  const topAt = squeezed.findIndex((value) => value.includes(top));
  const bottomAt = squeezed.findLastIndex((value) => value.includes(bottom));
  if (topAt === -1 || bottomAt === -1) {
    return "missing";
  }
  return topAt > bottomAt ? "above" : "below";
};

describe("both painters clip a table cell the same way", () => {
  test.each([
    {
      name: "content that fits",
      body: table(tableRow(paragraph(MARKED_TEXT))),
      visible: 1,
    },
    {
      name: "content past a fixed row",
      body: table(
        tableRow(OVERFLOWING_LINES + paragraph(MARKED_TEXT), exactRow(300)),
      ),
      visible: 0,
    },
    {
      name: "flow content past a fixed row whose cell floats a box",
      body: table(
        tableRow(
          paragraph(text("Fixed") + floatingTextBox(paragraph(text("Box")))) +
            OVERFLOWING_LINES +
            paragraph(MARKED_TEXT),
          exactRow(300),
        ),
      ),
      visible: 0,
    },
    {
      name: "a floating box anchored past a fixed row",
      body: table(
        tableRow(
          OVERFLOWING_LINES +
            paragraph(text("Fixed") + floatingTextBox(paragraph(MARKED_TEXT))),
          exactRow(300),
        ),
      ),
      visible: 1,
    },
    {
      name: "a box floating in a nested table past a fixed row",
      body: table(
        tableRow(
          OVERFLOWING_LINES +
            table(
              tableRow(
                paragraph(
                  text("Fixed") + floatingTextBox(paragraph(MARKED_TEXT)),
                ),
              ),
            ),
          exactRow(300),
        ),
      ),
      visible: 0,
    },
    {
      name: "a box floating in a nested table past a cell that fits",
      body: table(
        tableRow(
          table(
            tableRow(
              paragraph(
                text("Fixed") +
                  floatingTextBox(paragraph(MARKED_TEXT), BELOW_THE_CELL_EMU),
              ),
            ),
          ),
        ),
      ),
      visible: 0,
    },
  ])("$name", async ({ body, visible }) => {
    expect(await visibleCopies(body)).toEqual({
      displayList: visible,
      pagePainter: visible,
    });
  });
});

/** The first cell under `element` that holds a marked block. */
const markedCellOf = (element: FakeElement): FakeElement | undefined =>
  element.className === TABLE_CLASS_NAMES.cell &&
  marks(element.textContent ?? "") > 0
    ? element
    : element.children
        .map((child) => markedCellOf(child))
        .find((cell) => cell !== undefined);

/**
 * In the page painter, from the top of the marked cell: where the marked
 * block starts, and how much of the cell lies below its content box.
 */
const markedBlockGeometry = (
  page: FakeElement,
): { readonly markTop: number; readonly belowContent: number } => {
  const cell = markedCellOf(page);
  const content = cell?.children.find(
    (child) => child.className === TABLE_CLASS_NAMES.cellContent,
  );
  const cellHeight = pxOf(cell?.style["height"]);
  const contentHeight = pxOf(content?.style["height"]);
  if (!cell || !content || cellHeight === undefined || !contentHeight) {
    throw new Error("Expected a marked cell with a sized content box");
  }
  const contentTop = contentTopIn(cell, content);
  let y = contentTop;
  for (const block of content.children) {
    if (marks(block.textContent ?? "") > 0) {
      return {
        markTop: y + (pxOf(block.style["paddingTop"]) ?? 0),
        belowContent: cellHeight - contentTop - contentHeight,
      };
    }
    y += pxOf(block.style["height"]) ?? 0;
  }
  throw new Error("Expected the marked block in the cell's content");
};

describe("both painters clip a cell with thick borders the same way", () => {
  // The cell floats a box, so both painters clip its flow content alone, at
  // the box inside its 12 pt border bands and padding.
  const body = (rowTwips: number): string =>
    table(
      tableRow(
        paragraph(text("Fixed") + floatingTextBox(paragraph(text("Box")))) +
          paragraph(MARKED_TEXT),
        exactRow(rowTwips),
        THICK_BORDERS,
      ),
    );

  test("a line just below the content box, above the bottom border", async () => {
    const roomy = await paint(body(3000));
    const page = roomy.pages.at(0);
    if (!page) throw new Error("Expected a painted page");
    const { markTop, belowContent } = markedBlockGeometry(page);
    // The row ends half a pixel short of the marked line's top plus what
    // lies below the content box: the line starts below the content box, and
    // its baseline still lies above the bottom border band's lower edge.
    const rowTwips = Math.floor((markTop + belowContent - 0.5) * TWIPS_PER_PX);
    expect(await visibleCopies(body(3000))).toEqual({
      displayList: 1,
      pagePainter: 1,
    });
    expect(await visibleCopies(body(rowTwips))).toEqual({
      displayList: 0,
      pagePainter: 0,
    });
  });
});

describe("both painters paint floating content above later cells", () => {
  test("a floating box overlapping the next row", async () => {
    // The 48 px box floats out of a 20 px row, over the row below it.
    const { list, pages } = await paint(
      table(
        tableRow(
          paragraph(text("Anchor") + floatingTextBox(paragraph(MARKED_TEXT))),
          exactRow(300),
        ) + tableRow(paragraph(text("Covered"))),
      ),
    );
    const pair = { top: `${OPEN_MARK}marked${CLOSE_MARK}`, bottom: "Covered" };
    expect({
      displayList: list.pages.map((page) =>
        stacking(glyphRunOrder(page.primitives), pair),
      ),
      pagePainter: pages.map((page) => stacking(textPaintOrder(page), pair)),
    }).toEqual({ displayList: ["above"], pagePainter: ["above"] });
  });
});

describe("both painters paint pictures floating in a cell", () => {
  test("a floating picture in a cell", async () => {
    const { list, pages } = await paint(
      table(tableRow(paragraph(text("Anchor") + FLOATING_PICTURE))),
    );
    expect({
      displayList: list.pages.map((page) => imagesOf(page.primitives)),
      pagePainter: pages.map((page) => cellFloatingPicturesOf(page)),
    }).toEqual({ displayList: [1], pagePainter: [1] });
  });
});
