/**
 * Both painters clip a table cell the same way: the display list a PDF is
 * written from, and the editor's page painter. A cell clips its content, and
 * content floating in tables nested in it, to its box inside the border
 * bands; content a cell floats of its own paints unclipped above it, and
 * above every later cell of the table. Each case marks one paragraph or
 * floats one picture and counts the copies each painter leaves visible.
 */

import { describe, expect, test } from "bun:test";

import { ZipArchive } from "@stll/docx-core/zip";

import { readCellClipRect } from "../../../../tests/support/cellClipInset";
import { layoutPageFieldContext } from "../fields/paintedFieldText";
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
import type { CellTextMode } from "./build/buildContext";
import { buildDisplayList } from "./build/buildDisplayList";
import type {
  DisplayGlyphRun,
  DisplayHitRegion,
  DisplayImagePrimitive,
  DisplayList,
  DisplayPrimitive,
} from "./types";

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

/** A text box floating `offsetEmu` below its paragraph (or `from`), holding `content`. */
const floatingTextBox = (
  content: string,
  offsetEmu = 0,
  from: "paragraph" | "margin" = "paragraph",
): string =>
  '<w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  `<wp:positionV relativeFrom="${from}"><wp:posOffset>${String(offsetEmu)}</wp:posOffset></wp:positionV>` +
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

type Point = { readonly x: number; readonly y: number };
type Rect = {
  readonly left: number;
  readonly right: number;
  readonly top: number;
  readonly bottom: number;
};
const EVERYWHERE: Rect = {
  left: -Infinity,
  right: Infinity,
  top: -Infinity,
  bottom: Infinity,
};
const intersect = (a: Rect, b: Rect): Rect => ({
  left: Math.max(a.left, b.left),
  right: Math.min(a.right, b.right),
  top: Math.max(a.top, b.top),
  bottom: Math.min(a.bottom, b.bottom),
});
const contains = (rect: Rect, { x, y }: Point): boolean =>
  rect.left <= x && x < rect.right && rect.top <= y && y < rect.bottom;

/** CSS `rotate(degrees)` about `origin`, in y-down page space. */
const rotated = (point: Point, degrees: number, origin: Point): Point => {
  const radians = (degrees * Math.PI) / 180;
  const dx = point.x - origin.x;
  const dy = point.y - origin.y;
  return {
    x: origin.x + dx * Math.cos(radians) - dy * Math.sin(radians),
    y: origin.y + dx * Math.sin(radians) + dy * Math.cos(radians),
  };
};

type ShownPaint = DisplayGlyphRun | DisplayImagePrimitive;

/**
 * The glyph runs and pictures a page shows: a clip group hides a run whose
 * start on the baseline it cuts off, and a picture whose top-left corner it
 * cuts off. `place` maps a point in the current group's space to the page, so
 * a run in a rotated group is tested where it paints.
 */
const shownPaintsOf = (
  primitives: readonly DisplayPrimitive[],
  visible: Rect = EVERYWHERE,
  place: (point: Point) => Point = (point) => point,
): ShownPaint[] =>
  primitives.flatMap((primitive) => {
    switch (primitive.kind) {
      case "glyphRun":
        return contains(
          visible,
          place({ x: primitive.xPx + 1, y: primitive.baselineYPx }),
        )
          ? [primitive]
          : [];
      case "image":
        return contains(
          visible,
          place({ x: primitive.rect.xPx + 1, y: primitive.rect.yPx + 1 }),
        )
          ? [primitive]
          : [];
      case "clipGroup": {
        const { xPx, yPx, widthPx, heightPx } = primitive.rect;
        return shownPaintsOf(
          primitive.children,
          intersect(visible, {
            left: xPx,
            right: xPx + widthPx,
            top: yPx,
            bottom: yPx + heightPx,
          }),
          place,
        );
      }
      case "rotateGroup": {
        const origin = { x: primitive.originXPx, y: primitive.originYPx };
        return shownPaintsOf(primitive.children, visible, (point) =>
          place(rotated(point, primitive.degrees, origin)),
        );
      }
      case "opacityGroup":
        return shownPaintsOf(primitive.children, visible, place);
      default:
        return [];
    }
  });

const pxOf = (value: string | undefined): number | undefined =>
  value?.endsWith("px") === true ? Number.parseFloat(value) : undefined;

const offsetOf = (element: FakeElement, side: "left" | "top"): number =>
  element.style["position"] === "absolute"
    ? (pxOf(element.style[side]) ?? 0)
    : 0;

/** A CSS border's width, from its `width style color` shorthand. */
const cssBorderOf = (value: string | undefined): number =>
  pxOf(value?.split(" ").at(0)) ?? 0;

/** A cell's CSS borders: absolute children sit in the padding box inside them. */
const cssBordersOf = (cell: FakeElement) => ({
  left: cssBorderOf(cell.style["borderLeft"]),
  right: cssBorderOf(cell.style["borderRight"]),
  top: cssBorderOf(cell.style["borderTop"]),
  bottom: cssBorderOf(cell.style["borderBottom"]),
});

/** An element's `clip-path` in its own box, `width` by `height`. */
const clipPathRect = (
  element: FakeElement,
  width: number,
  height: number,
): Rect => {
  const clipPath = element.style["clipPath"];
  if (clipPath === undefined || clipPath === "") {
    return EVERYWHERE;
  }
  return readCellClipRect(clipPath, { width, height });
};

/** The quarter turn a content element's `transform` puts on it, if any. */
const turnOf = (element: FakeElement): number =>
  Number(
    /rotate\((-?\d+)deg\)/u.exec(element.style["transform"] ?? "")?.[1] ?? 0,
  );

const holdsCell = (element: FakeElement): boolean =>
  element.className === TABLE_CLASS_NAMES.cell ||
  element.children.some((child) => holdsCell(child));

/**
 * The marked copies the page painter's CSS leaves visible in table cells, read
 * off the styles it sets, as a browser applies them: `origin` is where the
 * element's containing block starts on the page and `clip` what its
 * ancestors clip. A cell clips at its padding box when it sets
 * `overflow: hidden`; a content element clips to its `clip-path`, read in its
 * own box, turned with it when it turns. A paragraph shows when the start of
 * its first line does; a floating box when its top-left corner does.
 */
/** What one painted element counts: marked copies, or floated pictures. */
type CountShown = (element: FakeElement) => number;
const markedCopiesIn: CountShown = (element) =>
  marks(element.textContent ?? "");
const floatedPictureIn: CountShown = (element) =>
  element.className === LAYOUT_IMAGE_CLASSES.cellFloatingImage ? 1 : 0;

/**
 * Whoever draws over a cell reads the mark on its content instead of the
 * clip, so the mark is the clip, and a cell without one cuts nothing.
 */
const expectMarkIsClip = ({
  content,
  top,
  clip,
  contentHeight,
  turn,
}: {
  content: FakeElement;
  /** Where the content starts in the cell's border box. */
  top: number;
  clip: Rect;
  contentHeight: number;
  turn: number;
}): void => {
  const { shownTop, shownBottom, shownContent } = content.dataset;
  if (turn !== 0) {
    expect(shownContent).toBe("turned");
    return;
  }
  if (shownContent === undefined) {
    expect(clip.top).toBeLessThanOrEqual(0.01);
    expect(clip.bottom).toBeGreaterThanOrEqual(contentHeight - 0.02);
    return;
  }
  expect(shownContent).toBe("upright");
  expect(Number(shownTop)).toBeCloseTo(top + clip.top, 3);
  expect(Number(shownBottom)).toBeCloseTo(top + clip.bottom, 3);
};

/** What a reader of the page cuts by: the painted clips, or only their marks. */
type CutBy = "clips" | "marks";

const visibleInPainterCells = (
  element: FakeElement,
  count: CountShown,
  origin: Point = { x: 0, y: 0 },
  clip: Rect = EVERYWHERE,
): number => {
  const visible = visibleCutBy("clips", element, count, origin, clip);
  expect(visibleCutBy("marks", element, count, origin, clip)).toBe(visible);
  return visible;
};

const visibleCutBy = (
  cutBy: CutBy,
  element: FakeElement,
  count: CountShown,
  origin: Point,
  clip: Rect,
): number => {
  const at = {
    x: origin.x + offsetOf(element, "left"),
    y: origin.y + offsetOf(element, "top"),
  };
  if (element.className !== TABLE_CLASS_NAMES.cell) {
    let visible = 0;
    for (const child of element.children) {
      visible += visibleCutBy(cutBy, child, count, at, clip);
    }
    return visible;
  }
  const width = pxOf(element.style["width"]) ?? 0;
  const height = pxOf(element.style["height"]) ?? 0;
  const borders = cssBordersOf(element);
  const paddingBox = {
    x: at.x + borders.left,
    y: at.y + borders.top,
    width: width - borders.left - borders.right,
    height: height - borders.top - borders.bottom,
  };
  const cellClip =
    element.style["overflow"] === "hidden"
      ? intersect(clip, {
          left: paddingBox.x,
          right: paddingBox.x + paddingBox.width,
          top: paddingBox.y,
          bottom: paddingBox.y + paddingBox.height,
        })
      : clip;
  let visible = 0;
  for (const child of element.children) {
    if (child.className !== TABLE_CLASS_NAMES.cellContent) {
      // A floating layer covers the padding box; each box in it sits at its
      // own corner.
      const layer = {
        x: paddingBox.x + offsetOf(child, "left"),
        y: paddingBox.y + offsetOf(child, "top"),
      };
      for (const floating of child.children) {
        const corner = {
          x: layer.x + offsetOf(floating, "left") + 1,
          y: layer.y + offsetOf(floating, "top"),
        };
        if (contains(cellClip, corner)) {
          visible += count(floating);
        }
      }
      continue;
    }
    const contentWidth = pxOf(child.style["width"]) ?? 0;
    const contentHeight = child.children.reduce(
      (sum, block) => sum + (pxOf(block.style["height"]) ?? 0),
      0,
    );
    const sizedHeight = pxOf(child.style["height"]) ?? contentHeight;
    const painted = clipPathRect(child, contentWidth, sizedHeight);
    const paintedClip =
      child.style["overflow"] === "hidden"
        ? intersect(painted, {
            left: 0,
            right: contentWidth,
            top: 0,
            bottom: sizedHeight,
          })
        : painted;
    const isUnmarked =
      cutBy === "marks" && child.dataset["shownContent"] === undefined;
    const ownClip = isUnmarked ? EVERYWHERE : paintedClip;
    const turn = turnOf(child);
    // A turned element is centred on the padding box, then turned about its
    // centre; an upright one sits at its `left` and `top`.
    const topLeft =
      turn === 0
        ? {
            x: paddingBox.x + offsetOf(child, "left"),
            y: paddingBox.y + offsetOf(child, "top"),
          }
        : {
            x: paddingBox.x + (paddingBox.width - contentWidth) / 2,
            y: paddingBox.y + (paddingBox.height - sizedHeight) / 2,
          };
    const center = {
      x: topLeft.x + contentWidth / 2,
      y: topLeft.y + sizedHeight / 2,
    };
    expectMarkIsClip({
      content: child,
      top: topLeft.y - at.y,
      clip: clipPathRect(child, contentWidth, sizedHeight),
      contentHeight,
      turn,
    });
    const onPage = (local: Point): Point =>
      rotated({ x: topLeft.x + local.x, y: topLeft.y + local.y }, turn, center);
    let y = 0;
    for (const block of child.children) {
      if (holdsCell(block) && turn === 0) {
        visible += visibleCutBy(
          cutBy,
          block,
          count,
          { x: topLeft.x, y: topLeft.y + y },
          intersect(cellClip, {
            left: topLeft.x + ownClip.left,
            right: topLeft.x + ownClip.right,
            top: topLeft.y + ownClip.top,
            bottom: topLeft.y + ownClip.bottom,
          }),
        );
      } else {
        const start = { x: 1, y: y + (pxOf(block.style["paddingTop"]) ?? 0) };
        if (
          count === markedCopiesIn &&
          contains(ownClip, start) &&
          contains(cellClip, onPage(start))
        ) {
          visible += count(block);
        }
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
const paint = async (
  body: string,
  cellTextMode: CellTextMode = "interactive",
): Promise<Painted> => {
  const installed = getMeasureProvider();
  clearAllCaches();
  installHeadlessMeasureProvider({ load: () => [] });
  try {
    return await paintHeadless(body, cellTextMode);
  } finally {
    setMeasureProvider(installed);
    clearAllCaches();
  }
};

const paintHeadless = async (
  body: string,
  cellTextMode: CellTextMode,
): Promise<Painted> => {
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
    cellTextMode,
  });
  // SAFETY: the fake implements every DOM member the painter calls.
  const document = fakeDocument as unknown as Document;
  const pages = layout.pages.map(
    (page) =>
      // SAFETY: the painter built the element with the fake document.
      renderPage(
        page,
        {
          ...layoutPageFieldContext({
            page,
            totalPages: layout.pages.length,
            sectionPageCounts: new Map(),
            runningStyleReferences: undefined,
          }),
          section: "body",
        },
        { blockLookup, document },
      ) as unknown as FakeElement,
  );
  return { list, pages };
};

type Visible = { readonly displayList: number; readonly pagePainter: number };

/** The marked copies the display list leaves visible. */
const markedCopiesShownBy = (list: DisplayList): number =>
  list.pages.reduce(
    (sum, page) =>
      sum +
      marks(
        shownPaintsOf(page.primitives)
          .flatMap((shown) => (shown.kind === "glyphRun" ? [shown.text] : []))
          .join(""),
      ),
    0,
  );

const visibleCopies = async (
  body: string,
  cellTextMode: CellTextMode = "interactive",
): Promise<Visible> => {
  const { list, pages } = await paint(body, cellTextMode);
  const displayList = markedCopiesShownBy(list);
  let pagePainter = 0;
  for (const page of pages) {
    pagePainter += visibleInPainterCells(page, markedCopiesIn);
  }
  return { displayList, pagePainter };
};

/** The floated pictures each painter leaves visible. */
const visiblePictures = async (body: string): Promise<Visible> => {
  const { list, pages } = await paint(body);
  let pagePainter = 0;
  for (const page of pages) {
    pagePainter += visibleInPainterCells(page, floatedPictureIn);
  }
  return {
    displayList: list.pages.reduce(
      (sum, page) =>
        sum +
        shownPaintsOf(page.primitives).filter(({ kind }) => kind === "image")
          .length,
      0,
    ),
    pagePainter,
  };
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
 * block's first line starts, and the cell's CSS bottom border.
 */
const markedBlockGeometry = (
  page: FakeElement,
): { readonly markTop: number; readonly bottomBorder: number } => {
  const cell = markedCellOf(page);
  const content = cell?.children.find(
    (child) => child.className === TABLE_CLASS_NAMES.cellContent,
  );
  if (!cell || !content) {
    throw new Error("Expected a marked cell with a content element");
  }
  const borders = cssBordersOf(cell);
  let y = borders.top + offsetOf(content, "top");
  for (const block of content.children) {
    if (marks(block.textContent ?? "") > 0) {
      return {
        markTop: y + (pxOf(block.style["paddingTop"]) ?? 0),
        bottomBorder: borders.bottom,
      };
    }
    y += pxOf(block.style["height"]) ?? 0;
  }
  throw new Error("Expected the marked block in the cell's content");
};

/** A table of one fixed row whose cell has 12 pt top and bottom borders. */
type BorderedRow = (rowTwips: number) => string;

/**
 * The fixed row height, in twips, that ends the row half a pixel past where
 * the marked line starts plus the bottom border: the line starts inside the
 * bottom border band, its baseline below the row's end.
 */
const rowEndingInsideBorder = async (body: BorderedRow): Promise<number> => {
  const page = (await paint(body(3000))).pages.at(0);
  if (!page) throw new Error("Expected a painted page");
  const { markTop, bottomBorder } = markedBlockGeometry(page);
  return Math.floor((markTop + bottomBorder - 0.5) * TWIPS_PER_PX);
};

describe("both painters clip a cell with thick borders the same way", () => {
  test.each([
    {
      name: "a cell of flow content alone",
      body: (rowTwips: number) =>
        table(
          tableRow(
            paragraph(text("Fixed")) + paragraph(MARKED_TEXT),
            exactRow(rowTwips),
            THICK_BORDERS,
          ),
        ),
    },
    {
      name: "a cell that floats a box",
      body: (rowTwips: number) =>
        table(
          tableRow(
            paragraph(text("Fixed") + floatingTextBox(paragraph(text("Box")))) +
              paragraph(MARKED_TEXT),
            exactRow(rowTwips),
            THICK_BORDERS,
          ),
        ),
    },
  ])(
    "$name hides a line that starts in its bottom border",
    async ({ body }) => {
      expect(await visibleCopies(body(3000))).toEqual({
        displayList: 1,
        pagePainter: 1,
      });
      expect(
        await visibleCopies(body(await rowEndingInsideBorder(body))),
      ).toEqual({
        displayList: 0,
        pagePainter: 0,
      });
    },
  );
});

/** A picture floating half an inch above its paragraph. */
const PICTURE_ABOVE_ITS_PARAGRAPH = FLOATING_PICTURE.replace(
  "<wp:posOffset>0</wp:posOffset></wp:positionV>",
  "<wp:posOffset>-457200</wp:posOffset></wp:positionV>",
);

describe("both painters clip an aligned cell the same way", () => {
  // The cell floats a box of its own and aligns its content low in a tall
  // row; a picture floating up out of a nested table lands in the spare
  // height above the content, inside the cell's border bands.
  test.each(["center", "bottom"])("%s alignment", async (alignment) => {
    const body = table(
      tableRow(
        paragraph(text("Fixed") + floatingTextBox(paragraph(text("Box")))) +
          table(
            tableRow(paragraph(text("Nested") + PICTURE_ABOVE_ITS_PARAGRAPH)),
          ),
        exactRow(3000),
        `<w:vAlign w:val="${alignment}"/>`,
      ),
    );
    expect(await visiblePictures(body)).toEqual({
      displayList: 1,
      pagePainter: 1,
    });
  });
});

/** 12 pt left and right borders. */
const THICK_SIDE_BORDERS =
  "<w:tcBorders>" +
  '<w:left w:val="single" w:sz="96" w:color="000000"/>' +
  '<w:right w:val="single" w:sz="96" w:color="000000"/>' +
  "</w:tcBorders>";
const SIDE_BORDER_PX = 16;

/**
 * One fixed row of bottom-to-top text with thick sides: three lines, an empty
 * paragraph `spacerTwips` tall, then the marked line. Turned text stacks its
 * lines rightwards about the cell's centre, so the spacer moves the marked
 * line across the cell's right edge.
 */
const turnedTable = (spacerTwips: number): string =>
  '<w:tbl><w:tblGrid><w:gridCol w:w="1500"/></w:tblGrid>' +
  `<w:tr><w:trPr>${exactRow(1500)}</w:trPr><w:tc>` +
  '<w:tcPr><w:tcW w:w="1500" w:type="dxa"/>' +
  `<w:textDirection w:val="btLr"/>${THICK_SIDE_BORDERS}</w:tcPr>` +
  paragraph(text("Turned")).repeat(3) +
  `<w:p><w:pPr><w:spacing w:line="${String(spacerTwips)}" w:lineRule="exact"/></w:pPr></w:p>` +
  paragraph(MARKED_TEXT) +
  "</w:tc></w:tr></w:tbl>";

/** The marked glyph run's baseline in the rotated group that holds it, unturned. */
const markedTurnedBaseline = (
  primitives: readonly DisplayPrimitive[],
): { readonly baselineYPx: number; readonly originYPx: number } | undefined => {
  for (const primitive of primitives) {
    switch (primitive.kind) {
      case "rotateGroup": {
        const run = primitive.children.find(
          (child): child is DisplayGlyphRun =>
            child.kind === "glyphRun" && marks(child.text) > 0,
        );
        if (run) {
          return {
            baselineYPx: run.baselineYPx,
            originYPx: primitive.originYPx,
          };
        }
        break;
      }
      case "clipGroup":
      case "opacityGroup": {
        const found = markedTurnedBaseline(primitive.children);
        if (found) return found;
        break;
      }
      default:
        break;
    }
  }
  return undefined;
};

/**
 * Where the marked turned line lies across the cell, from its left edge:
 * its top as the page painter places it, its baseline as the display list
 * does, and the cell's width.
 */
const turnedLine = async (
  spacerTwips: number,
): Promise<{ top: number; baseline: number; cellWidth: number }> => {
  const painted = await paint(turnedTable(spacerTwips), "print");
  const page = painted.pages.at(0);
  const cell = page && markedCellOf(page);
  const content = cell?.children.find(
    (child) => child.className === TABLE_CLASS_NAMES.cellContent,
  );
  const turned = markedTurnedBaseline(
    painted.list.pages.at(0)?.primitives ?? [],
  );
  const cellWidth = pxOf(cell?.style["width"]);
  if (!content || !turned || cellWidth === undefined) {
    throw new Error("Expected turned marked text");
  }
  const heights = content.children.map(
    (block) => pxOf(block.style["height"]) ?? 0,
  );
  const stacked = heights.reduce((sum, height) => sum + height, 0);
  const marked = content.children.at(-1);
  const lineTop =
    stacked - (heights.at(-1) ?? 0) + (pxOf(marked?.style["paddingTop"]) ?? 0);
  // Both painters turn the content about the centre of the cell, between its
  // equal side borders: the page painter's element by its box height, the
  // display list's group about its origin.
  const boxHeight = pxOf(content.style["height"]) ?? stacked;
  return {
    top: cellWidth / 2 + lineTop - boxHeight / 2,
    baseline: cellWidth / 2 + turned.baselineYPx - turned.originYPx,
    cellWidth,
  };
};

describe("both painters clip a cell of turned text the same way", () => {
  test("a line past the padding box, inside the right border", async () => {
    const first = await turnedLine(20);
    // A spacer taller by `d` moves the line right by `d / 2`: centre the
    // line's top and baseline in the right border, outside the padding box.
    const target =
      first.cellWidth - (SIDE_BORDER_PX + (first.baseline - first.top)) / 2;
    const spacerTwips = Math.round(
      20 + 2 * (target - first.top) * TWIPS_PER_PX,
    );
    const placed = await turnedLine(spacerTwips);
    expect(placed.top).toBeGreaterThan(placed.cellWidth - SIDE_BORDER_PX);
    expect(placed.baseline).toBeLessThan(placed.cellWidth);
    expect(await visibleCopies(turnedTable(spacerTwips), "print")).toEqual({
      displayList: 1,
      pagePainter: 1,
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

/** `box` with its column offset set to `emu` instead of 0. */
const shiftedRight = (box: string, emu: number): string =>
  box.replace(
    '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset>',
    `<wp:positionH relativeFrom="column"><wp:posOffset>${String(emu)}</wp:posOffset>`,
  );

/** An element's absolute `left` and `top` inside its containing block. */
const absoluteOffset = (element: FakeElement): Point => ({
  x: offsetOf(element, "left"),
  y: offsetOf(element, "top"),
});

/**
 * Where the page painter puts each text box a top-level cell floats: the
 * floating layer sits at its offset in the cell's padding box, each box at its
 * own `left` and `top` in the layer.
 */
const painterFloatingBoxCorners = (
  element: FakeElement,
  origin: Point = { x: 0, y: 0 },
): Point[] => {
  const at = {
    x: origin.x + absoluteOffset(element).x,
    y: origin.y + absoluteOffset(element).y,
  };
  if (element.className !== TABLE_CLASS_NAMES.cell) {
    return element.children.flatMap((child) =>
      painterFloatingBoxCorners(child, at),
    );
  }
  const borders = cssBordersOf(element);
  return element.children
    .filter((child) => child.className !== TABLE_CLASS_NAMES.cellContent)
    .flatMap((layer) =>
      layer.children.map((floating) => ({
        x:
          at.x +
          borders.left +
          offsetOf(layer, "left") +
          offsetOf(floating, "left"),
        y:
          at.y +
          borders.top +
          offsetOf(layer, "top") +
          offsetOf(floating, "top"),
      })),
    );
};

/** Where the display list puts each text box, from its hit regions. */
const displayListTextBoxCorners = (
  regions: readonly DisplayHitRegion[],
): Point[] =>
  regions.flatMap((region) => [
    ...(region.kind === "textBox"
      ? [{ x: region.rect.xPx, y: region.rect.yPx }]
      : []),
    ...displayListTextBoxCorners(region.children),
  ]);

const roundedPoints = (points: readonly Point[]): Point[] =>
  points.map(({ x, y }) => ({
    x: Math.round(x * 100) / 100,
    y: Math.round(y * 100) / 100,
  }));

describe("both painters place a text box floating in a cell at its offsets from its paragraph", () => {
  test.each([
    {
      name: "a box at no offset from its paragraph",
      body: table(
        tableRow(
          paragraph(text("Anchor") + floatingTextBox(paragraph(MARKED_TEXT))) +
            paragraph(text("After")),
        ),
      ),
    },
    {
      name: "a box an inch below its paragraph's top",
      body: table(
        tableRow(
          paragraph(
            text("Anchor") + floatingTextBox(paragraph(MARKED_TEXT), 914_400),
          ) + paragraph(text("After")),
        ),
      ),
    },
    {
      name: "a box anchored in the cell's second paragraph",
      body: table(
        tableRow(
          paragraph(text("First")) +
            paragraph(
              text("Anchor") + floatingTextBox(paragraph(MARKED_TEXT), 91_440),
            ),
        ),
      ),
    },
    {
      name: "a box half an inch right of the column",
      body: table(
        tableRow(
          paragraph(
            text("Anchor") +
              shiftedRight(floatingTextBox(paragraph(MARKED_TEXT)), 457_200),
          ),
        ),
      ),
    },
  ])("$name", async ({ body }) => {
    const { list, pages } = await paint(body);
    const painter = pages.flatMap((page) => painterFloatingBoxCorners(page));
    expect(painter).toHaveLength(1);
    expect(
      roundedPoints(
        list.pages.flatMap((page) => displayListTextBoxCorners(page.regions)),
      ),
    ).toEqual(roundedPoints(painter));
  });
});

type PainterContentClipOptions = {
  /** The painted element to search, `cell` or one holding it. */
  readonly element: FakeElement;
  readonly cell: FakeElement;
  /** Where `element`'s parent sits on the page. */
  readonly origin?: Point;
};

/** Where the page painter's `clip-path` lets `cell`'s upright content show, on the page. */
const painterContentClipOf = ({
  element,
  cell,
  origin = { x: 0, y: 0 },
}: PainterContentClipOptions): Rect | undefined => {
  const at = {
    x: origin.x + absoluteOffset(element).x,
    y: origin.y + absoluteOffset(element).y,
  };
  if (element !== cell) {
    return element.children
      .map((child) =>
        painterContentClipOf({ element: child, cell, origin: at }),
      )
      .find((clip) => clip !== undefined);
  }
  const content = cell.children.find(
    (child) => child.className === TABLE_CLASS_NAMES.cellContent,
  );
  if (!content || turnOf(content) !== 0) {
    throw new Error("Expected an upright content element in the cell");
  }
  const borders = cssBordersOf(cell);
  const left = at.x + borders.left + offsetOf(content, "left");
  const top = at.y + borders.top + offsetOf(content, "top");
  const width = pxOf(content.style["width"]) ?? 0;
  const height = pxOf(content.style["height"]) ?? 0;
  const own = clipPathRect(content, width, height);
  return {
    left: left + own.left,
    right: left + own.right,
    top: top + own.top,
    bottom: top + own.bottom,
  };
};

/** Every glyph run the display list paints, clipped or not. */
const glyphRunsOf = (
  primitives: readonly DisplayPrimitive[],
): DisplayGlyphRun[] =>
  primitives.flatMap((primitive) => {
    switch (primitive.kind) {
      case "glyphRun":
        return [primitive];
      case "clipGroup":
      case "rotateGroup":
      case "opacityGroup":
        return glyphRunsOf(primitive.children);
      default:
        return [];
    }
  });

const BOLD_MARKED_TEXT = `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${OPEN_MARK} marked ${CLOSE_MARK}</w:t></w:r>`;
/** Two columns: a narrow first cell and a wide second one. */
const twoCellRow = (first: string, second: string): string =>
  '<w:tbl><w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>' +
  `<w:tc><w:tcPr><w:tcW w:w="1440" w:type="dxa"/></w:tcPr>${first}</w:tc>` +
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${second}</w:tc>` +
  "</w:tr></w:tbl>";
const indented = (indent: string, content: string): string =>
  `<w:p><w:pPr><w:ind ${indent}/></w:pPr>${content}</w:p>`;

/**
 * A row that fits, with a line the cell's indents carry past one of its sides.
 * The page painter's `clip-path` holds the cell's content to its box across;
 * the display list must hide the same marked run. Both painters lay the line
 * out from one measure, so the run starts at the display list's `xPx` in both.
 */
describe("both painters clip a line running past a cell's side", () => {
  test.each([
    {
      name: "a line inside the cell",
      body: twoCellRow(paragraph(text("Filler")), paragraph(BOLD_MARKED_TEXT)),
      visible: 1,
    },
    {
      name: "a line past the cell's right side",
      body: twoCellRow(
        indented(
          'w:right="-3000"',
          text("Filler filler filler") + BOLD_MARKED_TEXT,
        ),
        paragraph(text("Next")),
      ),
      visible: 0,
    },
    {
      name: "a line past the cell's left side",
      body: twoCellRow(
        paragraph(text("Before")),
        indented('w:left="-1800"', BOLD_MARKED_TEXT),
      ),
      visible: 0,
    },
  ])("$name", async ({ body, visible }) => {
    const { list, pages } = await paint(body);
    const page = pages.at(0);
    const cell = page && markedCellOf(page);
    const clip = page && cell && painterContentClipOf({ element: page, cell });
    const start = list.pages
      .flatMap((displayPage) => glyphRunsOf(displayPage.primitives))
      .find((run) => run.text.includes(OPEN_MARK));
    if (!clip || !start) throw new Error("Expected a marked cell and run");
    const shownByPainter = contains(clip, {
      x: start.xPx + 1,
      y: start.baselineYPx,
    })
      ? 1
      : 0;
    expect({
      displayList: markedCopiesShownBy(list),
      pagePainter: shownByPainter,
    }).toEqual({ displayList: visible, pagePainter: visible });
    const content = cell.children.find(
      (child) => child.className === TABLE_CLASS_NAMES.cellContent,
    );
    if (visible === 0) {
      expect(content?.dataset["shownContent"]).toBe("upright");
    }
  });
});

/** A 96 px first cell that does not widen for its content. */
const fixedTwoCellRow = (first: string): string =>
  twoCellRow(first, paragraph(text("Next"))).replace(
    "<w:tblGrid>",
    '<w:tblPr><w:tblW w:w="5440" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>',
  );

describe("the page painter marks the cells whose sides cut content", () => {
  test.each([
    {
      name: "a line inside the cell",
      cell: paragraph(text("Filler")),
      mark: undefined,
    },
    {
      name: "a hanging indent inside the cell",
      cell: indented('w:left="300" w:hanging="300"', text("Filler")),
      mark: undefined,
    },
    {
      name: "a first-line indent that pushes the line past the side",
      cell: indented('w:firstLine="1500"', text("Fi")),
      mark: "upright",
    },
    {
      name: "a right-to-left line hung past its start side",
      cell: '<w:p><w:pPr><w:bidi/><w:ind w:right="900" w:hanging="900"/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>Fi</w:t></w:r></w:p>',
      mark: "upright",
    },
    {
      name: "a box floating in a nested table",
      cell:
        table(tableRow(paragraph(floatingTextBox(paragraph(text("Box")))))) +
        paragraph(""),
      mark: "upright",
    },
  ])("$name", async ({ cell, mark }) => {
    const { pages } = await paint(fixedTwoCellRow(cell));
    const firstContent = (element: FakeElement): FakeElement | undefined =>
      element.className === TABLE_CLASS_NAMES.cellContent
        ? element
        : element.children
            .map((child) => firstContent(child))
            .find((content) => content !== undefined);
    const page = pages.at(0);
    if (!page) throw new Error("Expected a page");

    expect(firstContent(page)?.dataset["shownContent"]).toBe(mark);
  });
});

/** 7 px of side padding. */
const SIDE_PADDING =
  '<w:tcMar><w:left w:w="105" w:type="dxa"/><w:right w:w="105" w:type="dxa"/></w:tcMar>';
/** A 9 pt (12 px) right paragraph border at no distance from the text. */
const RIGHT_RULE_SZ = 72;
const RIGHT_RULE_PX = 12;
const rightRuled = (content: string): string =>
  `<w:p><w:pPr><w:pBdr><w:right w:val="single" w:sz="${String(RIGHT_RULE_SZ)}" w:space="0" w:color="000000"/></w:pBdr></w:pPr>${content}</w:p>`;
const paddedTwoCellRow = (first: string, second: string): string =>
  '<w:tbl><w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>' +
  `<w:tc><w:tcPr><w:tcW w:w="1440" w:type="dxa"/>${SIDE_PADDING}</w:tcPr>${first}</w:tc>` +
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${second}</w:tc>` +
  "</w:tr></w:tbl>";

type StrokeRightEdge = {
  /** Where the stroke paints to. */
  readonly painted: number;
  /** Where it shows to, once the clips it sits in cut it. */
  readonly shown: number;
};

/** How far right each stroke of `thicknessPx` paints, and shows. */
const strokeRightEdges = (
  primitives: readonly DisplayPrimitive[],
  thicknessPx: number,
  clipRight = Number.POSITIVE_INFINITY,
): StrokeRightEdge[] =>
  primitives.flatMap((primitive) => {
    switch (primitive.kind) {
      case "line": {
        if (primitive.stroke.thicknessPx !== thicknessPx) return [];
        const painted =
          Math.max(primitive.x1Px, primitive.x2Px) + thicknessPx / 2;
        return [{ painted, shown: Math.min(clipRight, painted) }];
      }
      case "clipGroup":
        return strokeRightEdges(
          primitive.children,
          thicknessPx,
          Math.min(clipRight, primitive.rect.xPx + primitive.rect.widthPx),
        );
      case "opacityGroup":
        return strokeRightEdges(primitive.children, thicknessPx, clipRight);
      default:
        return [];
    }
  });

const firstCellRight = (regions: readonly DisplayHitRegion[]): number[] =>
  regions.flatMap((region) => [
    ...(region.kind === "tableCell" && region.model?.columnIndex === 0
      ? [region.rect.xPx + region.rect.widthPx]
      : []),
    ...firstCellRight(region.children),
  ]);

/**
 * A stroke whose centre line stays inside a cell can still paint past its
 * side: the page painter's clip-path cuts it at the cell's box, so the display
 * list must too.
 */
describe("both painters clip a stroke running past a cell's side", () => {
  test("a thick paragraph rule at the padding edge", async () => {
    const { list, pages } = await paint(
      paddedTwoCellRow(rightRuled(MARKED_TEXT), paragraph(text("Next"))),
    );
    const page = list.pages.at(0);
    const cellRight = page && firstCellRight(page.regions).at(0);
    const edges = page ? strokeRightEdges(page.primitives, RIGHT_RULE_PX) : [];
    const painterPage = pages.at(0);
    const painterCell = painterPage && markedCellOf(painterPage);
    const painterClip =
      painterPage &&
      painterCell &&
      painterContentClipOf({ element: painterPage, cell: painterCell });
    if (cellRight === undefined || edges.length === 0 || !painterClip) {
      throw new Error("Expected the ruled first cell");
    }
    // The rule paints past the cell's side, and both painters stop it there.
    expect(Math.max(...edges.map(({ painted }) => painted))).toBeGreaterThan(
      cellRight,
    );
    expect(painterClip.right).toBeLessThanOrEqual(cellRight + 1e-6);
    for (const { shown } of edges) {
      expect(shown).toBeLessThanOrEqual(cellRight + 1e-6);
    }
  });
});
