import { describe, expect, test } from "bun:test";
/**
 * Both painters draw a table cell's edges the same way: the display list a
 * PDF is written from, and the editor's page painter. Each case lays a
 * document out once and reads the band each painter gives the same cell's
 * edge.
 */
import * as fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { layoutPageFieldContext } from "../fields/paintedFieldText";
import { installHeadlessMeasureProvider } from "../fonts/headlessMeasure";
import { layoutDocxHeadless } from "../headless-layout";
import { layoutDocument } from "../layout-engine/index";
import { withFakeTextMeasure } from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { clearAllCaches } from "../layout-engine/measure/cache";
import { measureBlocks } from "../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "../layout-engine/measure/measureProvider";
import { resolveEffectiveParagraphSpacingTree } from "../layout-engine/paragraphSpacing";
import {
  type CellBorders,
  type CellBorderSpec,
  resolveTableCellPadding,
  type TableBlock,
  type TableCell,
} from "../layout-engine/types";
import {
  fakeDocument,
  type FakeElement,
} from "../layout-painter/__tests__/fakeDom";
import { testPageFields } from "../layout-painter/__tests__/testPageFields";
import { renderPage } from "../layout-painter/renderPage";
import {
  renderTableFragment,
  TABLE_CLASS_NAMES,
} from "../layout-painter/renderTable";
import type { CellTextMode } from "./build/buildContext";
import { buildDisplayList } from "./build/buildDisplayList";
import { STROKE_DASH_FACTORS } from "./primitives";
import type {
  DisplayHitRegion,
  DisplayLine,
  DisplayList,
  DisplayPrimitive,
  DisplayRect,
} from "./types";

const WORDPROCESSING =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const RELATIONSHIPS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATIONSHIPS =
  "http://schemas.openxmlformats.org/package/2006/relationships";

const text = (value: string): string =>
  `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const paragraph = (content: string): string => `<w:p>${content}</w:p>`;

const BORDER_SIDES = [
  "top",
  "left",
  "bottom",
  "right",
  "insideH",
  "insideV",
] as const;
/** Single borders of `eighths` eighths of a point on every edge. */
const tableBorders = (eighths: number): string =>
  `<w:tblBorders>${BORDER_SIDES.map(
    (side) =>
      `<w:${side} w:val="single" w:sz="${String(eighths)}" w:space="0" w:color="000000"/>`,
  ).join("")}</w:tblBorders>`;

type TableOptions = {
  /** `w:tblBorders`, or nothing for a table whose cells state their own. */
  readonly borders: string;
  readonly rows: string;
};

const table = ({ borders, rows }: TableOptions): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/>${borders}</w:tblPr>` +
  `<w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`;

const cell = (content: string, properties = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${properties}</w:tcPr>${content}</w:tc>`;
const tableRow = (cells: string, properties = ""): string =>
  `<w:tr><w:trPr>${properties}</w:trPr>${cells}</w:tr>`;

const packageOf = async (body: string): Promise<ArrayBuffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<Relationships xmlns="${PACKAGE_RELATIONSHIPS}"><Relationship Id="rId1" Type="${RELATIONSHIPS}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `<w:document xmlns:w="${WORDPROCESSING}" xmlns:r="${RELATIONSHIPS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
  );
  return (await zip.generate()).buffer;
};

type Painted = {
  readonly list: DisplayList;
  readonly pages: readonly FakeElement[];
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

const cellKey = (rowIndex: number, columnIndex: number): string =>
  `${String(rowIndex)}:${String(columnIndex)}`;

type DisplayCell = {
  readonly rect: DisplayRect;
  readonly primitives: readonly DisplayPrimitive[];
};

/** Every table cell a display list page paints, by row and column. */
const displayCells = (
  primitives: readonly DisplayPrimitive[],
  regions: readonly DisplayHitRegion[],
  cells = new Map<string, DisplayCell>(),
): Map<string, DisplayCell> => {
  for (const region of regions) {
    const { rowIndex, columnIndex } = region.model ?? {};
    if (
      region.kind === "tableCell" &&
      rowIndex !== undefined &&
      columnIndex !== undefined
    ) {
      cells.set(cellKey(rowIndex, columnIndex), {
        rect: region.rect,
        primitives: primitives.slice(region.from, region.to),
      });
    }
    displayCells(primitives, region.children, cells);
  }
  for (const primitive of primitives) {
    if (primitive.kind === "clipGroup") {
      displayCells(primitive.children, primitive.regions ?? [], cells);
    }
  }
  return cells;
};

const EDGE_SIDES = {
  top: {
    cssBorder: "borderTop",
    cssPadding: "paddingTop",
    shorthandIndex: 0,
    across: true,
    atEnd: false,
  },
  right: {
    cssBorder: "borderRight",
    cssPadding: "paddingRight",
    shorthandIndex: 1,
    across: false,
    atEnd: true,
  },
  bottom: {
    cssBorder: "borderBottom",
    cssPadding: "paddingBottom",
    shorthandIndex: 2,
    across: true,
    atEnd: true,
  },
  left: {
    cssBorder: "borderLeft",
    cssPadding: "paddingLeft",
    shorthandIndex: 3,
    across: false,
    atEnd: false,
  },
} as const satisfies Record<
  string,
  {
    cssBorder: string;
    cssPadding: string;
    shorthandIndex: number;
    /** The edge runs across the cell: a horizontal line. */
    across: boolean;
    /** The edge lies at the far end of its axis: the bottom or the right. */
    atEnd: boolean;
  }
>;
type EdgeSide = keyof typeof EDGE_SIDES;

/** The line the display list strokes along a cell's `side`, if any. */
const displayEdge = (
  { rect, primitives }: DisplayCell,
  side: EdgeSide,
): DisplayLine | undefined => {
  const { across, atEnd } = EDGE_SIDES[side];
  return primitives.find((primitive): primitive is DisplayLine => {
    if (primitive.kind !== "line") {
      return false;
    }
    const half = primitive.stroke.thicknessPx / 2;
    const start = across ? rect.yPx : rect.xPx;
    const size = across ? rect.heightPx : rect.widthPx;
    const expected = atEnd ? start + size - half : start + half;
    const [from, to] = across
      ? [primitive.y1Px, primitive.y2Px]
      : [primitive.x1Px, primitive.x2Px];
    return from === to && Math.abs(from - expected) < 1e-6;
  });
};

/** The band the display list strokes along a cell's `side`, `0` for none. */
const displayInset = (displayCell: DisplayCell, side: EdgeSide): number =>
  displayEdge(displayCell, side)?.stroke.thicknessPx ?? 0;

const pxOf = (value: string | undefined): number | undefined =>
  value?.endsWith("px") === true ? Number.parseFloat(value) : undefined;

/** Every table cell element a painted page holds, by row and column. */
const painterCells = (
  element: FakeElement,
  rowIndex: number | undefined = undefined,
  cells = new Map<string, FakeElement>(),
): Map<string, FakeElement> => {
  const ownRow =
    element.className === TABLE_CLASS_NAMES.row
      ? Number(element.dataset["rowIndex"])
      : rowIndex;
  const column = element.dataset["columnIndex"];
  if (
    element.className === TABLE_CLASS_NAMES.cell &&
    ownRow !== undefined &&
    column !== undefined
  ) {
    cells.set(cellKey(ownRow, Number(column)), element);
  }
  for (const child of element.children) {
    painterCells(child, ownRow, cells);
  }
  return cells;
};

/**
 * The band the page painter's CSS reserves along a cell's `side`: its CSS
 * border, or the padding a background-painted edge adds to the cell's own.
 */
const painterInset = (cellEl: FakeElement, side: EdgeSide): number => {
  const { cssBorder, cssPadding, shorthandIndex } = EDGE_SIDES[side];
  const border = cellEl.style[cssBorder];
  if (border !== undefined && border !== "" && border !== "none") {
    return pxOf(border.split(" ").at(0)) ?? 0;
  }
  const padding = pxOf(cellEl.style[cssPadding]);
  const shorthand =
    pxOf(cellEl.style["padding"]?.split(" ").at(shorthandIndex)) ?? 0;
  return padding === undefined ? 0 : padding - shorthand;
};

type Insets = {
  readonly displayList: number;
  readonly pagePainter: number;
};

type InsetsAtOptions = {
  readonly pageIndex: number;
  readonly key: string;
  readonly side: EdgeSide;
};

const insetsAt = (
  { list, pages }: Painted,
  { pageIndex, key, side }: InsetsAtOptions,
): Insets => {
  const page = list.pages[pageIndex];
  const pageEl = pages[pageIndex];
  if (!page || !pageEl) {
    throw new Error(`page ${String(pageIndex)} was not painted`);
  }
  const displayCell = displayCells(page.primitives, page.regions).get(key);
  const cellEl = painterCells(pageEl).get(key);
  if (!displayCell || !cellEl) {
    throw new Error(`cell ${key} was not painted on both sides`);
  }
  return {
    displayList: displayInset(displayCell, side),
    pagePainter: painterInset(cellEl, side),
  };
};

const BODY_ROWS = 80;
type OneLineRowOptions = {
  readonly rowProperties?: string;
  readonly cellProperties?: string;
};
const oneLineRow = (
  label: string,
  { rowProperties = "", cellProperties = "" }: OneLineRowOptions = {},
): string =>
  tableRow(
    cell(paragraph(text(label)), cellProperties),
    `<w:cantSplit/>${rowProperties}`,
  );

/** The first body row of the table fragment a painted page holds. */
const fragmentFromRow = (element: FakeElement): number | undefined => {
  if (element.className === TABLE_CLASS_NAMES.table) {
    return Number(element.dataset["fromRow"]);
  }
  for (const child of element.children) {
    const fromRow = fragmentFromRow(child);
    if (fromRow !== undefined) {
      return fromRow;
    }
  }
  return undefined;
};

/** Top insets of the first body row a continuation shows on page two. */
const continuationTopInsets = async (
  options: TableOptions,
): Promise<Insets> => {
  const painted = await paint(table(options));
  const secondPage = painted.pages[1];
  const fromRow = secondPage ? fragmentFromRow(secondPage) : undefined;
  expect(fromRow).toBeGreaterThan(0);
  return insetsAt(painted, {
    pageIndex: 1,
    key: cellKey(fromRow ?? 0, 0),
    side: "top",
  });
};

const NO_EDGE: Insets = { displayList: 0, pagePainter: 0 };
/** `w:sz="12"`: a 1.5 pt border. */
const BORDER_PX = 2;
const BORDERED = tableBorders(12);
const REPEATED_HEADER = oneLineRow("Header", {
  rowProperties: "<w:tblHeader/>",
});

const oneLineRows = (cellProperties = ""): string =>
  Array.from({ length: BODY_ROWS }, (_, index) =>
    oneLineRow(`Row ${String(index)}`, { cellProperties }),
  ).join("");

describe("table top edges on both painters", () => {
  test("a continuation's repeated header row owns the edge above its first body row", async () => {
    expect(
      await continuationTopInsets({
        borders: BORDERED,
        rows: REPEATED_HEADER + oneLineRows(),
      }),
    ).toEqual(NO_EDGE);
  });

  test("a repeated header row owns the edge above a body row that tops itself", async () => {
    const header = oneLineRow("Header", {
      rowProperties: "<w:tblHeader/>",
      cellProperties:
        '<w:tcBorders><w:bottom w:val="single" w:sz="12" w:color="000000"/></w:tcBorders>',
    });
    const bodyRows = oneLineRows(
      '<w:tcBorders><w:top w:val="single" w:sz="12" w:color="000000"/></w:tcBorders>',
    );

    expect(
      await continuationTopInsets({ borders: "", rows: header + bodyRows }),
    ).toEqual(NO_EDGE);
  });

  test("a row cut below a repeated header keeps the edge it had above the cut", async () => {
    const cutRow = tableRow(
      cell(
        Array.from({ length: BODY_ROWS }, (_, index) =>
          paragraph(text(`Line ${String(index)}`)),
        ).join(""),
      ),
    );

    expect(
      await continuationTopInsets({
        borders: BORDERED,
        rows: REPEATED_HEADER + cutRow,
      }),
    ).toEqual(NO_EDGE);
  });

  test("a repeated header row without a bottom edge leaves the edge to the body row", async () => {
    const edges = (sides: string): string =>
      `<w:tcBorders>${sides}</w:tcBorders>`;
    const header = oneLineRow("Header", { rowProperties: "<w:tblHeader/>" });
    const bodyRows = oneLineRows(
      edges(
        '<w:top w:val="single" w:sz="12" w:color="000000"/>' +
          '<w:bottom w:val="single" w:sz="12" w:color="000000"/>',
      ),
    );

    expect(
      await continuationTopInsets({ borders: "", rows: header + bodyRows }),
    ).toEqual({ displayList: BORDER_PX, pagePainter: BORDER_PX });
  });

  test("a continuation without a repeated header opens with its own edge", async () => {
    expect(
      await continuationTopInsets({
        borders: BORDERED,
        rows: oneLineRow("First") + oneLineRows(),
      }),
    ).toEqual({ displayList: BORDER_PX, pagePainter: BORDER_PX });
  });
});

/** Splits a CSS list at its top-level commas, not those inside a function. */
const cssLayers = (value: string | undefined): string[] => {
  const layers: string[] = [];
  let depth = 0;
  let current = "";
  for (const char of value ?? "") {
    if (char === "," && depth === 0) {
      layers.push(current.trim());
      current = "";
      continue;
    }
    if (char === "(") depth += 1;
    if (char === ")") depth -= 1;
    current += char;
  }
  if (current.trim() !== "") layers.push(current.trim());
  return layers;
};

type PainterBand = {
  readonly image: string;
  /** How thick the band is across its edge. */
  readonly widthPx: number;
};

/** The background layer the page painter paints a cell's `side` edge with. */
const painterBand = (
  cellEl: FakeElement,
  side: EdgeSide,
): PainterBand | undefined => {
  const layer = cssLayers(cellEl.style["backgroundPosition"]).indexOf(side);
  if (layer < 0) {
    return undefined;
  }
  const image = cssLayers(cellEl.style["backgroundImage"]).at(layer);
  const [width, height] = (
    cssLayers(cellEl.style["backgroundSize"]).at(layer) ?? ""
  ).split(" ");
  const widthPx = pxOf(EDGE_SIDES[side].across ? height : width);
  return image === undefined || widthPx === undefined
    ? undefined
    : { image, widthPx };
};

/** The ink and gap lengths of one cycle of a `repeating-linear-gradient`. */
const gradientCycle = (image: string): number[] =>
  [...image.matchAll(/ ([\d.]+)px ([\d.]+)px/gu)].map(
    ([, start = "0", end = "0"]) => Number(end) - Number(start),
  );

const SUB_PIXEL_EDGE_SIDES = ["top", "right", "bottom", "left"] as const;

describe("table bottom edges on both painters", () => {
  test("a table whose last tied row ends with its page keeps its bottom edge", async () => {
    // The spacer leaves less of the page than the last row's minimum height.
    const spacer = `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="11000" w:lineRule="exact"/></w:pPr>${text("Above")}</w:p>`;
    const rows =
      tableRow(
        cell(paragraph(text("Merged")), '<w:vMerge w:val="restart"/>') +
          cell(paragraph(text("First"))),
      ) +
      tableRow(
        cell(paragraph(""), "<w:vMerge/>") + cell(paragraph(text("Last"))),
        '<w:trHeight w:val="3000" w:hRule="atLeast"/>',
      );
    const tied =
      `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/>${BORDERED}</w:tblPr>` +
      `<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`;
    const painted = await paint(spacer + tied + paragraph(text("After")));
    const [first, second] = painted.list.pages;
    if (!first || !second) {
      throw new Error("The text after the table was not placed on page two");
    }
    const pageBottom = 1056 - 96;

    expect(painted.pages).toHaveLength(2);
    expect(displayCells(second.primitives, second.regions).size).toBe(0);
    for (const key of [cellKey(0, 0), cellKey(1, 1)]) {
      const rect = displayCells(first.primitives, first.regions).get(key)?.rect;
      expect((rect?.yPx ?? 0) + (rect?.heightPx ?? 0)).toBeCloseTo(
        pageBottom,
        6,
      );
      expect(insetsAt(painted, { pageIndex: 0, key, side: "bottom" })).toEqual({
        displayList: BORDER_PX,
        pagePainter: BORDER_PX,
      });
    }
  });
});

describe("sub-pixel table borders on both painters", () => {
  test.each(SUB_PIXEL_EDGE_SIDES)(
    "a %s border thinner than a pixel paints a band of its own width",
    async (side) => {
      const painted = await paint(
        table({ borders: tableBorders(4), rows: oneLineRow("Thin") }),
      );
      const { displayList, pagePainter } = insetsAt(painted, {
        pageIndex: 0,
        key: cellKey(0, 0),
        side,
      });
      const { cellEl } = paintedCellAt(painted, cellKey(0, 0));

      expect(displayList).toBeCloseTo(2 / 3, 6);
      expect(pagePainter).toBeCloseTo(displayList, 6);
      expect(painterBand(cellEl, side)?.widthPx).toBeCloseTo(displayList, 6);
    },
  );

  test("a dotted border thinner than a pixel paints the display list's dots", async () => {
    const painted = await paint(
      table({
        borders: "",
        rows: oneLineRow("Dotted", {
          cellProperties:
            '<w:tcBorders><w:top w:val="dotted" w:sz="4" w:color="000000"/></w:tcBorders>',
        }),
      }),
    );
    const { displayCell, cellEl } = paintedCellAt(painted, cellKey(0, 0));
    const stroke = displayEdge(displayCell, "top")?.stroke;
    const band = painterBand(cellEl, "top");
    const factors =
      stroke === undefined ? null : STROKE_DASH_FACTORS[stroke.pattern];
    if (!stroke || !factors) {
      throw new Error("The display list strokes no dotted top edge");
    }

    expect(stroke.thicknessPx).toBeCloseTo(2 / 3, 6);
    expect(band?.widthPx).toBeCloseTo(stroke.thicknessPx, 6);
    const cycle = gradientCycle(band?.image ?? "");
    expect(cycle).toHaveLength(2);
    expect(cycle[0]).toBeCloseTo(stroke.thicknessPx * factors.dash, 6);
    expect(cycle[1]).toBeCloseTo(stroke.thicknessPx * factors.gap, 6);
  });
});

type Point = { readonly x: number; readonly y: number };

/** The point a display list cell turns its content about, from the cell's corner. */
const displayTurnCenter = ({
  rect,
  primitives,
}: DisplayCell): Point | undefined => {
  for (const primitive of primitives) {
    switch (primitive.kind) {
      case "rotateGroup":
        return {
          x: primitive.originXPx - rect.xPx,
          y: primitive.originYPx - rect.yPx,
        };
      case "clipGroup":
      case "opacityGroup": {
        const found = displayTurnCenter({
          rect,
          primitives: primitive.children,
        });
        if (found) return found;
        break;
      }
      case "glyphRun":
      case "rect":
      case "line":
      case "polygon":
      case "polyline":
      case "image":
        break;
      default:
        primitive satisfies never;
        return expect.unreachable("unhandled display primitive");
    }
  }
  return undefined;
};

/** A CSS length of `px`, or a percentage of `size`. */
const lengthOf = (value: string | undefined, size: number): number => {
  if (value?.endsWith("%") === true) {
    return (Number.parseFloat(value) / 100) * size;
  }
  const px = pxOf(value);
  if (px === undefined) {
    throw new Error(`Unread CSS length: ${String(value)}`);
  }
  return px;
};

/** A CSS border's width, from its `width style color` shorthand. */
const cssBorderOf = (value: string | undefined): number =>
  pxOf(value?.split(" ").at(0)) ?? 0;

/**
 * Where the page painter anchors a cell's content element, from the cell's
 * corner: its `left` and `top`, measured in the padding box inside the CSS
 * borders. Turned content translates by half itself, so this is its centre;
 * horizontal content starts here.
 */
const painterContentAnchor = (cellEl: FakeElement): Point => {
  const content = cellEl.children.find(
    (child) => child.className === TABLE_CLASS_NAMES.cellContent,
  );
  if (!content) {
    throw new Error("The page painter painted no cell content");
  }
  const left = cssBorderOf(cellEl.style["borderLeft"]);
  const right = cssBorderOf(cellEl.style["borderRight"]);
  const top = cssBorderOf(cellEl.style["borderTop"]);
  const bottom = cssBorderOf(cellEl.style["borderBottom"]);
  const width = pxOf(cellEl.style["width"]) ?? 0;
  const height = pxOf(cellEl.style["height"]) ?? 0;
  return {
    x: left + lengthOf(content.style["left"], width - left - right),
    y: top + lengthOf(content.style["top"], height - top - bottom),
  };
};

const cellBorders = (sizes: Record<EdgeSide, number>): string =>
  `<w:tcBorders>${Object.entries(sizes)
    .map(
      ([side, eighths]) =>
        `<w:${side} w:val="single" w:sz="${String(eighths)}" w:color="000000"/>`,
    )
    .join("")}</w:tcBorders>`;

describe("turned table cells on both painters", () => {
  test("content turns about the centre between unequal edge bands", async () => {
    const turned = tableRow(
      cell(
        paragraph(text("Turned")),
        '<w:textDirection w:val="btLr"/>' +
          cellBorders({ top: 4, left: 4, bottom: 24, right: 24 }),
      ),
      '<w:trHeight w:val="1500" w:hRule="exact"/>',
    );
    const painted = await paint(table({ borders: "", rows: turned }), "print");
    const page = painted.list.pages[0];
    const pageEl = painted.pages[0];
    const displayCell =
      page && displayCells(page.primitives, page.regions).get(cellKey(0, 0));
    const cellEl = pageEl && painterCells(pageEl).get(cellKey(0, 0));
    if (!displayCell || !cellEl) {
      throw new Error("The turned cell was not painted on both sides");
    }
    const displayList = displayTurnCenter(displayCell);
    const pagePainter = painterContentAnchor(cellEl);

    expect(displayList?.x).toBeCloseTo(pagePainter.x, 6);
    expect(displayList?.y).toBeCloseTo(pagePainter.y, 6);
  });
});

/** Lays out and paints one table built from blocks, with fixed-width text. */
const paintBlock = (
  block: TableBlock,
  cellTextMode: CellTextMode = "interactive",
): Painted => {
  let painted: Painted | undefined;
  withFakeTextMeasure(() => {
    const pageSize = { w: 480, h: 640 };
    const margins = { top: 40, right: 40, bottom: 40, left: 40 };
    const measures = measureBlocks(
      resolveEffectiveParagraphSpacingTree([block]),
      pageSize.w - margins.left - margins.right,
      NO_FIELD_VALUES,
    );
    const measure = measures.at(0);
    if (measure?.kind !== "table") {
      throw new Error("Expected a table measure");
    }
    const layout = layoutDocument([block], measures, { pageSize, margins });
    const fragment = layout.pages.at(0)?.fragments.at(0);
    if (fragment?.kind !== "table") {
      throw new Error("Expected a table fragment");
    }
    const list = buildDisplayList({
      layout,
      blockLookup: new Map([[String(block.id), { block, measure }]]),
      cellTextMode,
    });
    const tableEl = renderTableFragment(
      fragment,
      block,
      measure,
      { ...testPageFields(), section: "body" },
      { document: fakeDocument },
      // SAFETY: the painter built this element through `fakeDocument`.
    ) as unknown as FakeElement;
    painted = { list, pages: [tableEl] };
  });
  if (!painted) {
    throw new Error("Expected a painted table");
  }
  return painted;
};

type PaintedCell = {
  readonly displayCell: DisplayCell;
  readonly cellEl: FakeElement;
};

const paintedCellAt = ({ list, pages }: Painted, key: string): PaintedCell => {
  const page = list.pages[0];
  const pageEl = pages[0];
  const displayCell =
    page && displayCells(page.primitives, page.regions).get(key);
  const cellEl = pageEl && painterCells(pageEl).get(key);
  if (!displayCell || !cellEl) {
    throw new Error(`cell ${key} was not painted on both sides`);
  }
  return { displayCell, cellEl };
};

/** Elements under `element` whose class list holds `className`. */
const withClass = (element: FakeElement, className: string): FakeElement[] => [
  ...(element.className.split(" ").includes(className) ? [element] : []),
  ...element.children.flatMap((child) => withClass(child, className)),
];

const CENTERED_SIDE_RULE_CLASS = "layout-table-cell-centered-side-rule";
const DIAGONAL_BORDER_CLASS = "layout-table-cell-diagonal-border";

describe("centred side rules on both painters", () => {
  test("a side rule with no stated width paints the hairline", () => {
    const unsized: CellBorderSpec = { style: "solid", color: "#000000" };
    const painted = paintBlock({
      kind: "table",
      id: "centred",
      columnWidths: [120],
      sideBorderAlignment: "gridCenter",
      rows: [
        {
          id: "row",
          cells: [
            {
              id: "cell",
              borders: { left: unsized, right: unsized },
              blocks: [
                {
                  kind: "paragraph",
                  id: "line",
                  runs: [{ kind: "text", text: "Ruled" }],
                },
              ],
            },
          ],
        },
      ],
    });
    const { displayCell } = paintedCellAt(painted, cellKey(0, 0));
    const gridLine = displayCell.primitives.find(
      (primitive): primitive is DisplayLine =>
        primitive.kind === "line" &&
        primitive.x1Px === primitive.x2Px &&
        Math.abs(primitive.x1Px - displayCell.rect.xPx) < 1e-6,
    );
    const rules = painted.pages.flatMap((pageEl) =>
      withClass(pageEl, CENTERED_SIDE_RULE_CLASS).filter(
        (rule) => rule.dataset["side"] === "left",
      ),
    );

    expect({
      displayList: gridLine?.stroke.thicknessPx ?? 0,
      pagePainter: rules.map((rule) => pxOf(rule.style["width"]) ?? 0),
    }).toEqual({ displayList: 1, pagePainter: [1] });
  });
});

describe("cell diagonals on both painters", () => {
  test("a diagonal thinner than a pixel keeps its width", async () => {
    const painted = await paint(
      table({
        borders: "",
        rows: tableRow(
          cell(
            paragraph(text("Crossed")),
            '<w:tcBorders><w:tl2br w:val="single" w:sz="4" w:color="000000"/></w:tcBorders>',
          ),
        ),
      }),
    );
    const { displayCell, cellEl } = paintedCellAt(painted, cellKey(0, 0));
    const diagonal = displayCell.primitives.find(
      (primitive): primitive is DisplayLine =>
        primitive.kind === "line" &&
        primitive.x1Px !== primitive.x2Px &&
        primitive.y1Px !== primitive.y2Px,
    );
    const painterDiagonals = withClass(cellEl, DIAGONAL_BORDER_CLASS);

    expect(diagonal?.stroke.thicknessPx).toBeCloseTo(2 / 3, 6);
    expect(painterDiagonals).toHaveLength(1);
    expect(pxOf(painterDiagonals[0]?.style["height"])).toBeCloseTo(
      diagonal?.stroke.thicknessPx ?? NaN,
      6,
    );
  });
});

describe("nested table top edges on both painters", () => {
  test("a nested table its cell's page break cuts opens at the first row it shows whole", async () => {
    const nested = table({ borders: BORDERED, rows: oneLineRows() });
    const painted = await paint(
      table({
        borders: "",
        rows: tableRow(
          cell(paragraph(text("Lead")) + nested + paragraph(text("Tail"))),
        ),
      }),
    );
    const page = painted.list.pages[1];
    // The outer cell is row 0; the nested rows page two shows come after it.
    const firstNestedRow = Math.min(
      ...[...(page ? displayCells(page.primitives, page.regions).keys() : [])]
        .map((key) => Number(key.split(":").at(0)))
        .filter((rowIndex) => rowIndex > 0),
    );

    expect(
      insetsAt(painted, {
        pageIndex: 1,
        key: cellKey(firstNestedRow, 0),
        side: "top",
      }),
    ).toEqual({ displayList: BORDER_PX, pagePainter: BORDER_PX });
  });
});

describe("non-painting table edges on both painters", () => {
  test("a compound edge styled none paints nothing", () => {
    const painted = paintBlock({
      kind: "table",
      id: "unstyled",
      columnWidths: [120],
      rows: [
        {
          id: "row",
          cells: [
            {
              id: "cell",
              borders: {
                top: {
                  style: "none",
                  authoredStyle: "double",
                  width: 3,
                  color: "#000000",
                },
              },
              blocks: [
                {
                  kind: "paragraph",
                  id: "line",
                  runs: [{ kind: "text", text: "Plain" }],
                },
              ],
            },
          ],
        },
      ],
    });

    expect(
      insetsAt(painted, { pageIndex: 0, key: cellKey(0, 0), side: "top" }),
    ).toEqual(NO_EDGE);
  });
});

/**
 * An edge a property case gives a cell: absent (`0`), solid of a width, a
 * solid hairline of width `0` (`w:sz="0"`) or one with no stated width, or
 * one styled `none` that states a width but paints nothing.
 */
const CELL_EDGES = [
  0,
  0.5,
  1,
  2,
  6,
  "zeroHairline",
  "unsizedHairline",
  "unpainted",
] as const;

type CellEdge = (typeof CELL_EDGES)[number];

type CellPlacementScenario = {
  readonly top: CellEdge;
  readonly bottom: CellEdge;
  readonly left: CellEdge;
  readonly right: CellEdge;
  /** The side edges beside a merged cell's second row. */
  readonly lowerLeft: CellEdge;
  readonly lowerRight: CellEdge;
  readonly sideAlignment: "inside" | "gridCenter";
  /** `merged`: the cell spans two rows, so its side edges paint per row. */
  readonly span: "single" | "merged";
  readonly direction: "horizontal" | "btLr" | "tbRl";
};

const cellEdgeArbitrary = fc.constantFrom(...CELL_EDGES);

const cellPlacementArbitrary = fc.record({
  top: cellEdgeArbitrary,
  bottom: cellEdgeArbitrary,
  left: cellEdgeArbitrary,
  right: cellEdgeArbitrary,
  lowerLeft: cellEdgeArbitrary,
  lowerRight: cellEdgeArbitrary,
  sideAlignment: fc.constantFrom("inside", "gridCenter"),
  span: fc.constantFrom("single", "merged"),
  direction: fc.constantFrom("horizontal", "btLr", "tbRl"),
}) satisfies fc.Arbitrary<CellPlacementScenario>;

const cellEdgeSpec = (edge: Exclude<CellEdge, 0>): CellBorderSpec => {
  if (edge === "zeroHairline") {
    return { style: "solid", width: 0, color: "#000000" };
  }
  if (edge === "unsizedHairline") return { style: "solid", color: "#000000" };
  if (edge === "unpainted") {
    return {
      style: "none",
      authoredStyle: "double",
      width: 3,
      color: "#000000",
    };
  }
  return { style: "solid", width: edge, color: "#000000" };
};

/**
 * The band an edge takes in the cell box. A solid edge takes its width. A
 * hairline with no positive width paints a 1 px stroke over the box edge and
 * takes no band; an edge styled `none` takes none whatever width it states.
 */
const cellEdgeBand = (edge: CellEdge): number => {
  switch (edge) {
    case "zeroHairline":
    case "unsizedHairline":
    case "unpainted":
      return 0;
    default:
      return edge;
  }
};

/** The given edges; an absent one is left out. */
const cellEdges = (edges: Partial<Record<EdgeSide, CellEdge>>): CellBorders => {
  const borders: CellBorders = {};
  for (const side of ["top", "left", "bottom", "right"] as const) {
    const edge = edges[side];
    if (edge !== undefined && edge !== 0) {
      borders[side] = cellEdgeSpec(edge);
    }
  }
  return borders;
};

const plainCell = (id: string): TableCell => ({
  id,
  blocks: [
    { kind: "paragraph", id: `${id}-line`, runs: [{ kind: "text", text: id }] },
  ],
});

const placementSubject = (scenario: CellPlacementScenario): TableCell => {
  const own = cellEdges({
    top: scenario.top,
    left: scenario.left,
    right: scenario.right,
    bottom: scenario.bottom,
  });
  return {
    id: "subject",
    ...(scenario.direction === "horizontal"
      ? {}
      : { textDirection: scenario.direction }),
    blocks: [
      {
        kind: "paragraph",
        id: "subject-line",
        runs: [{ kind: "text", text: "Turned" }],
      },
    ],
    ...(scenario.span === "merged"
      ? {
          rowSpan: 2,
          borders: own,
          rowBorders: [
            cellEdges({
              top: scenario.top,
              left: scenario.left,
              right: scenario.right,
            }),
            cellEdges({
              left: scenario.lowerLeft,
              right: scenario.lowerRight,
              bottom: scenario.bottom,
            }),
          ],
        }
      : { borders: own }),
  };
};

const placementTable = (
  scenario: CellPlacementScenario,
  subject: TableCell,
): TableBlock => ({
  kind: "table",
  id: "placement",
  columnWidths: [120, 80],
  ...(scenario.sideAlignment === "gridCenter"
    ? { sideBorderAlignment: "gridCenter" }
    : {}),
  rows: [
    { id: "upper", cells: [subject, plainCell("beside")] },
    {
      id: "lower",
      cells:
        scenario.span === "merged"
          ? [plainCell("below")]
          : [plainCell("under"), plainCell("below")],
    },
  ],
});

/** Where the display list starts a cell's first glyph run, from the cell's corner. */
const displayContentLeft = ({
  rect,
  primitives,
}: DisplayCell): number | undefined => {
  for (const primitive of primitives) {
    switch (primitive.kind) {
      case "glyphRun":
        return primitive.xPx - rect.xPx;
      case "clipGroup":
      case "opacityGroup":
      case "rotateGroup": {
        const found = displayContentLeft({
          rect,
          primitives: primitive.children,
        });
        if (found !== undefined) return found;
        break;
      }
      case "rect":
      case "line":
      case "polygon":
      case "polyline":
      case "image":
        break;
      default:
        primitive satisfies never;
        return expect.unreachable("unhandled display primitive");
    }
  }
  return undefined;
};

/**
 * The first-row, first-column cell shows all four of its edges; a merged
 * cell's first row stands for its sides. Content starts after the left band
 * and padding, and turned content turns about the centre between the bands,
 * however each painter draws an edge.
 */
const checkCellPlacement = (scenario: CellPlacementScenario): void => {
  const subject = placementSubject(scenario);
  const { displayCell, cellEl } = paintedCellAt(
    paintBlock(placementTable(scenario, subject), "print"),
    cellKey(0, 0),
  );
  const left = cellEdgeBand(scenario.left);
  if (scenario.direction === "horizontal") {
    const expected = left + resolveTableCellPadding(subject).left;
    expect({
      displayList: displayContentLeft(displayCell),
      pagePainter: painterContentAnchor(cellEl).x,
    }).toEqual({ displayList: expected, pagePainter: expected });
    return;
  }
  const { widthPx, heightPx } = displayCell.rect;
  const expected = {
    x: (widthPx + left - cellEdgeBand(scenario.right)) / 2,
    y:
      (heightPx + cellEdgeBand(scenario.top) - cellEdgeBand(scenario.bottom)) /
      2,
  };
  const displayList = displayTurnCenter(displayCell);
  const pagePainter = painterContentAnchor(cellEl);
  expect(displayList?.x).toBeCloseTo(expected.x, 6);
  expect(displayList?.y).toBeCloseTo(expected.y, 6);
  expect(pagePainter.x).toBeCloseTo(expected.x, 6);
  expect(pagePainter.y).toBeCloseTo(expected.y, 6);
};

describe("cell content placement on both painters", () => {
  test(
    "content starts after, and turns between, the edge bands each painter paints",
    async () => {
      await assertProperty(
        fc.property(cellPlacementArbitrary, checkCellPlacement),
        {
          numRuns: 150,
          id: "table cell content placement agrees across painters",
          // A turned cell whose side rules the page painter draws as separate
          // elements centred on the grid lines.
          examples: [
            [
              {
                top: 0,
                bottom: 0,
                left: 2,
                right: 6,
                lowerLeft: 2,
                lowerRight: 6,
                sideAlignment: "gridCenter",
                span: "single",
                direction: "btLr",
              },
            ],
          ],
        },
      );
    },
    propertyTestTimeout(60_000),
  );
});
