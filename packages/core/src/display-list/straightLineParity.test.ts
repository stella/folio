/**
 * Both painters draw a straight line without text the same: the display list a
 * PDF is written from, and the editor's page painter. Each case lays a document
 * out once and reads where each painter puts the line's two ends, and with
 * which stroke.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { ZipArchive } from "@stll/docx-core/zip";

import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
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
import { buildDisplayList } from "./build/buildDisplayList";
import { STROKE_DASH_FACTORS } from "./primitives";
import type { DisplayPrimitive } from "./types";

const EMU_PER_PIXEL = 9525;
const RELATIONSHIPS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATIONSHIPS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT_TYPES =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";
const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  `xmlns:r="${RELATIONSHIPS}"`,
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"',
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
  'xmlns:v="urn:schemas-microsoft-com:vml"',
].join(" ");

/** The second theme line is dashed; the first and the last are plain. */
const THEME = `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test"><a:themeElements><a:clrScheme name="Test"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="1F6FB5"/></a:accent1></a:clrScheme><a:fmtScheme name="Test"><a:lnStyleLst><a:ln w="6350"/><a:ln w="19050"><a:prstDash val="dash"/></a:ln><a:ln w="38100"/></a:lnStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

const WRAPS = {
  behind: "<wp:wrapNone/>",
  inFront: "<wp:wrapNone/>",
  square: '<wp:wrapSquare wrapText="bothSides"/>',
  topAndBottom: "<wp:wrapTopAndBottom/>",
} as const;

type LineOptions = {
  widthPx: number;
  heightPx: number;
  /** An anchored line's wrap, or a line in the text. */
  wrap?: keyof typeof WRAPS | "inline";
  leftPx?: number;
  topPx?: number;
  preset?: "line" | "straightConnector1";
  flipH?: boolean;
  flipV?: boolean;
  degrees?: number;
  /** `a:ln`, or nothing for a line that leaves it to its style. */
  outline?: string;
  style?: string;
};

const styleReference = (index: number): string =>
  `<wps:style><a:lnRef idx="${String(index)}"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></wps:style>`;

const RED = '<a:solidFill><a:srgbClr val="C00000"/></a:solidFill>';
const RED_LINE = `<a:ln w="19050">${RED}</a:ln>`;

const lineDrawing = ({
  widthPx,
  heightPx,
  wrap = "inFront",
  leftPx = 40,
  topPx = 30,
  preset = "line",
  flipH = false,
  flipV = false,
  degrees = 0,
  outline = RED_LINE,
  style = "",
}: LineOptions): string => {
  const extent = `cx="${String(widthPx * EMU_PER_PIXEL)}" cy="${String(heightPx * EMU_PER_PIXEL)}"`;
  const graphic =
    '<wp:docPr id="7" name="Line"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvCnPr/>' +
    `<wps:spPr><a:xfrm rot="${String(degrees * 60_000)}" flipH="${flipH ? "1" : "0"}" flipV="${flipV ? "1" : "0"}"><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm>` +
    `<a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>${outline}</wps:spPr>${style}<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>`;
  if (wrap === "inline") {
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent ${extent}/>${graphic}</wp:inline></w:drawing></w:r>`;
  }
  return (
    `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="${wrap === "behind" ? "1" : "0"}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>` +
    `<wp:positionH relativeFrom="column"><wp:posOffset>${String(leftPx * EMU_PER_PIXEL)}</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${String(topPx * EMU_PER_PIXEL)}</wp:posOffset></wp:positionV>` +
    `<wp:extent ${extent}/>${WRAPS[wrap]}${graphic}</wp:anchor></w:drawing></w:r>`
  );
};

/** A line without a style in an `mc:Choice` is a shape node, not a picture. */
const asEditableShape = (line: string): string =>
  line
    .replace(
      "<w:drawing>",
      '<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>',
    )
    .replace("</w:drawing>", "</w:drawing></mc:Choice></mc:AlternateContent>");

const STORIES = ["body", "header", "footer", "cell"] as const;
type Story = (typeof STORIES)[number];

const packageOf = async (
  content: string,
  story: Story,
): Promise<ArrayBuffer> => {
  const text = "<w:r><w:t>Text beside the line</w:t></w:r>";
  const paragraph = `<w:p>${content}${text}</w:p>`;
  const body = {
    body: paragraph,
    header: `<w:p>${text}</w:p>`,
    footer: `<w:p>${text}</w:p>`,
    cell: `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>${paragraph}</w:tc></w:tr></w:tbl><w:p/>`,
  }[story];
  const furniture = story === "header" || story === "footer";
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${CONTENT_TYPES}.document.main+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>${furniture ? `<Override PartName="/word/${story}1.xml" ContentType="${CONTENT_TYPES}.${story}+xml"/>` : ""}</Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<Relationships xmlns="${PACKAGE_RELATIONSHIPS}"><Relationship Id="rId1" Type="${RELATIONSHIPS}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `<Relationships xmlns="${PACKAGE_RELATIONSHIPS}"><Relationship Id="rId1" Type="${RELATIONSHIPS}/theme" Target="theme/theme1.xml"/>${furniture ? `<Relationship Id="rId2" Type="${RELATIONSHIPS}/${story}" Target="${story}1.xml"/>` : ""}</Relationships>`,
  );
  zip.set("word/theme/theme1.xml", THEME);
  if (furniture) {
    const root = story === "header" ? "w:hdr" : "w:ftr";
    zip.set(
      `word/${story}1.xml`,
      `<${root} ${NAMESPACES}>${paragraph}</${root}>`,
    );
  }
  zip.set(
    "word/document.xml",
    `<w:document ${NAMESPACES}><w:body>${body}<w:sectPr>${furniture ? `<w:${story}Reference w:type="default" r:id="rId2"/>` : ""}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
  );
  return (await zip.generate()).buffer;
};

type Point = { x: number; y: number };
type PaintedLine = {
  from: Point;
  to: Point;
  /** `r,g,b,a`. */
  color: string;
  thickness: number;
  /** The ink and gap of one dash, `[]` for an unbroken line. */
  dash: number[];
};

type Turn = {
  origin: Point;
  degrees: number;
  scaleX: number;
  scaleY: number;
};

/** Mirrors first and turns after, about `origin`: CSS and DrawingML alike. */
const turned = (
  { x, y }: Point,
  { origin, degrees, scaleX, scaleY }: Turn,
): Point => {
  const dx = (x - origin.x) * scaleX;
  const dy = (y - origin.y) * scaleY;
  const angle = (degrees * Math.PI) / 180;
  return {
    x: origin.x + dx * Math.cos(angle) - dy * Math.sin(angle),
    y: origin.y + dx * Math.sin(angle) + dy * Math.cos(angle),
  };
};

/** Every line without a hatch the display list paints, turned as its groups say. */
const displayLines = (primitives: readonly DisplayPrimitive[]): PaintedLine[] =>
  primitives.flatMap((primitive): PaintedLine[] => {
    switch (primitive.kind) {
      case "line": {
        const { x1Px, y1Px, x2Px, y2Px, stroke } = primitive;
        const { r, g, b, a } = stroke.color;
        const factors = STROKE_DASH_FACTORS[stroke.pattern];
        return [
          {
            from: { x: x1Px, y: y1Px },
            to: { x: x2Px, y: y2Px },
            color: [r, g, b, a].join(","),
            thickness: stroke.thicknessPx,
            dash:
              factors === null
                ? []
                : [
                    factors.dash * stroke.thicknessPx,
                    factors.gap * stroke.thicknessPx,
                  ],
          },
        ];
      }
      case "clipGroup": {
        const { xPx, yPx, widthPx, heightPx } = primitive.rect;
        const inside = ({ x, y }: Point): boolean =>
          x >= xPx - 1e-6 &&
          x <= xPx + widthPx + 1e-6 &&
          y >= yPx - 1e-6 &&
          y <= yPx + heightPx + 1e-6;
        // An area of zero clips a flat line away.
        return widthPx > 0 && heightPx > 0
          ? displayLines(primitive.children).filter(
              ({ from, to }) => inside(from) && inside(to),
            )
          : [];
      }
      case "rotateGroup": {
        const turn = {
          origin: { x: primitive.originXPx, y: primitive.originYPx },
          degrees: primitive.degrees,
          scaleX: primitive.scaleX ?? 1,
          scaleY: primitive.scaleY ?? 1,
        };
        return displayLines(primitive.children).map(
          ({ from, to, color, thickness, dash }) => ({
            from: turned(from, turn),
            to: turned(to, turn),
            color,
            thickness,
            dash,
          }),
        );
      }
      case "opacityGroup":
        return displayLines(primitive.children);
      default:
        return [];
    }
  });

const pxOf = (value: string | undefined): number => {
  const px = Number.parseFloat(value ?? "");
  return Number.isNaN(px) ? 0 : px;
};

const numberIn = (text: string, name: string): number =>
  Number(new RegExp(` ${name}="([^"]+)"`, "u").exec(text)?.at(1));

/**
 * Every line the page painter paints as a picture, at the offsets of the boxes
 * it is in. The fake document flows no text: only a floating line's place says
 * where it is on the page.
 */
const painterLines = (
  element: FakeElement,
  offset: Point = { x: 0, y: 0 },
): PaintedLine[] => {
  const { style } = element;
  const at = {
    x: offset.x + pxOf(style["left"]),
    y: offset.y + pxOf(style["top"]),
  };
  const src: unknown = Reflect.get(element, "src");
  if (typeof src !== "string" || !src.startsWith("data:image/svg+xml")) {
    return element.children.flatMap((child) => painterLines(child, at));
  }
  const svg = decodeURIComponent(src.slice(src.indexOf(",") + 1));
  const line = /<line [^>]*>/u.exec(svg)?.at(0);
  if (line === undefined) return [];
  const [boxX = 0, boxY = 0, boxWidth = 0, boxHeight = 0] =
    / viewBox="([^"]+)"/u.exec(svg)?.at(1)?.split(" ").map(Number) ?? [];
  // The picture is the canvas's size, so a unit of the canvas is a pixel.
  expect([pxOf(style["width"]), pxOf(style["height"])]).toEqual([
    boxWidth,
    boxHeight,
  ]);
  const corner = {
    x: at.x + pxOf(style["marginLeft"]),
    y: at.y + pxOf(style["marginTop"]),
  };
  const transform = style["transform"] ?? "";
  const turn = {
    origin: { x: corner.x + boxWidth / 2, y: corner.y + boxHeight / 2 },
    degrees: Number(/rotate\(([-\d.]+)deg\)/u.exec(transform)?.at(1) ?? 0),
    scaleX: transform.includes("scaleX(-1)") ? -1 : 1,
    scaleY: transform.includes("scaleY(-1)") ? -1 : 1,
  };
  const end = (index: 1 | 2): Point => {
    const x = numberIn(line, `x${String(index)}`) - boxX;
    const y = numberIn(line, `y${String(index)}`) - boxY;
    const reach = numberIn(line, "stroke-width") / 2;
    // What the canvas does not hold is cut off: half the stroke around an end.
    expect(x).toBeGreaterThanOrEqual(reach);
    expect(y).toBeGreaterThanOrEqual(reach);
    expect(x).toBeLessThanOrEqual(boxWidth - reach);
    expect(y).toBeLessThanOrEqual(boxHeight - reach);
    return turned({ x: corner.x + x, y: corner.y + y }, turn);
  };
  return [
    {
      from: end(1),
      to: end(2),
      color: / stroke="rgba\(([^)]+)\)"/u.exec(line)?.at(1) ?? "",
      thickness: numberIn(line, "stroke-width"),
      dash:
        / stroke-dasharray="([^"]+)"/u
          .exec(line)
          ?.at(1)
          ?.split(" ")
          .map(Number) ?? [],
    },
  ];
};

type Painted = { displayList: PaintedLine[]; pagePainter: PaintedLine[] };

const paintHeadless = async (docx: ArrayBuffer): Promise<Painted> => {
  const laidOut = await layoutDocxHeadless(docx, { pageGap: 0 });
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
  const page = itemAt(layout.pages, 0);
  const headerRId = page.headerFooterRefs?.headerDefault;
  const footerRId = page.headerFooterRefs?.footerDefault;
  const headerContent = furniture.headerContentByRId?.get(headerRId ?? "");
  const footerContent = furniture.footerContentByRId?.get(footerRId ?? "");
  // SAFETY: the painter built the element with the fake document.
  const element = renderPage(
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
    {
      blockLookup,
      document: fakeDocument,
      ...(headerContent === undefined ? {} : { headerContent }),
      ...(footerContent === undefined ? {} : { footerContent }),
    },
  ) as unknown as FakeElement;
  return {
    displayList: displayLines(list.pages.at(0)?.primitives ?? []),
    pagePainter: painterLines(element),
  };
};

/** Paints with the headless measurer, then puts the installed one back. */
const paint = async (content: string, story: Story = "body") => {
  const installed = getMeasureProvider();
  clearAllCaches();
  installHeadlessMeasureProvider({ load: () => [] });
  try {
    return await paintHeadless(await packageOf(content, story));
  } finally {
    setMeasureProvider(installed);
    clearAllCaches();
  }
};

const only = (lines: readonly PaintedLine[]): PaintedLine => {
  expect(lines).toHaveLength(1);
  return itemAt(lines, 0);
};

const strokeOf = ({ color, thickness, dash }: PaintedLine) => ({
  color,
  thickness,
  dash,
});

const expectPoint = (actual: Point, expected: Point): void => {
  expect(actual.x).toBeCloseTo(expected.x, 4);
  expect(actual.y).toBeCloseTo(expected.y, 4);
};

const vectorOf = ({ from, to }: PaintedLine): Point => ({
  x: to.x - from.x,
  y: to.y - from.y,
});

/** The body's text area starts an inch from the page's top left. */
const MARGIN_PX = 96;

/** Where an anchored line of the body runs: its box, mirrored and turned. */
const expectedEnds = ({
  widthPx,
  heightPx,
  leftPx = 40,
  topPx = 30,
  flipH = false,
  flipV = false,
  degrees = 0,
}: LineOptions): { from: Point; to: Point } => {
  const from = { x: MARGIN_PX + leftPx, y: MARGIN_PX + topPx };
  const to = { x: from.x + widthPx, y: from.y + heightPx };
  const turn = {
    origin: { x: from.x + widthPx / 2, y: from.y + heightPx / 2 },
    degrees,
    scaleX: flipH ? -1 : 1,
    scaleY: flipV ? -1 : 1,
  };
  return { from: turned(from, turn), to: turned(to, turn) };
};

type StrokeCase = {
  name: string;
  outline: string;
  stroke: Pick<PaintedLine, "color" | "thickness" | "dash">;
};

const STROKE_CASES: readonly StrokeCase[] = [
  {
    name: "the shape's own line wins over its style",
    outline: `<a:ln w="28575">${RED}<a:prstDash val="sysDot"/></a:ln>`,
    stroke: { color: "192,0,0,1", thickness: 3, dash: [3, 3] },
  },
  {
    name: "a style gives width, dash and color",
    outline: "",
    stroke: { color: "31,111,181,1", thickness: 2, dash: [6, 4] },
  },
  {
    name: "a style gives what the shape's own line leaves open",
    outline: '<a:ln w="9525"/>',
    stroke: { color: "31,111,181,1", thickness: 1, dash: [3, 2] },
  },
];

describe("a straight line on both painters", () => {
  test.each(["behind", "inFront", "square", "topAndBottom"] as const)(
    "a %s line of the body runs across its box",
    async (wrap) => {
      const options = { widthPx: 120, heightPx: 0, wrap };
      const { displayList, pagePainter } = await paint(lineDrawing(options));
      const expected = expectedEnds(options);
      for (const line of [only(displayList), only(pagePainter)]) {
        expectPoint(line.from, expected.from);
        expectPoint(line.to, expected.to);
        expect(strokeOf(line)).toEqual({
          color: "192,0,0,1",
          thickness: 2,
          dash: [],
        });
      }
    },
  );

  test.each(["header", "footer"] as const)(
    "a line anchored in a %s is painted there, mirrored",
    async (story) => {
      const { displayList, pagePainter } = await paint(
        lineDrawing({ widthPx: 90, heightPx: 40, flipV: true, topPx: 5 }),
        story,
      );
      const inList = only(displayList);
      expectPoint(vectorOf(inList), { x: 90, y: -40 });
      expectPoint(vectorOf(only(pagePainter)), { x: 90, y: -40 });
      expect(strokeOf(only(pagePainter))).toEqual(strokeOf(inList));
    },
  );

  test("lines anchored in a table cell keep their places in it", async () => {
    const lines = [
      { widthPx: 90, heightPx: 0, leftPx: 10, topPx: 4 },
      { widthPx: 0, heightPx: 30, leftPx: 60, topPx: 20 },
    ];
    const { displayList, pagePainter } = await paint(
      lines.map(lineDrawing).join(""),
      "cell",
    );
    for (const painted of [displayList, pagePainter]) {
      expect(painted).toHaveLength(2);
      const [flat, upright] = painted;
      if (flat === undefined || upright === undefined) {
        return panic("Both lines are painted.");
      }
      expectPoint(vectorOf(flat), { x: 90, y: 0 });
      expectPoint(vectorOf(upright), { x: 0, y: 30 });
      expectPoint(vectorOf({ ...flat, to: upright.from }), { x: 50, y: 16 });
    }
  });

  test.each(["body", "header", "cell"] as const)(
    "a line in the text of a %s paragraph is painted at its size",
    async (story) => {
      for (const [widthPx, heightPx] of [
        [80, 0],
        [0, 24],
        [80, 24],
      ] as const) {
        const { displayList, pagePainter } = await paint(
          lineDrawing({ widthPx, heightPx, wrap: "inline" }),
          story,
        );
        for (const line of [only(displayList), only(pagePainter)]) {
          expectPoint(vectorOf(line), { x: widthPx, y: heightPx });
        }
      }
    },
  );

  test.each(STROKE_CASES)("$name", async ({ outline, stroke }) => {
    const { displayList, pagePainter } = await paint(
      lineDrawing({
        widthPx: 100,
        heightPx: 0,
        outline,
        style: styleReference(2),
      }),
    );
    expect(strokeOf(only(displayList))).toEqual(stroke);
    expect(strokeOf(only(pagePainter))).toEqual(stroke);
  });

  test.each([
    { name: "no fill", outline: "<a:ln><a:noFill/></a:ln>", index: 2 },
    { name: "no line and the style's index 0", outline: "", index: 0 },
  ])("a line with $name paints nothing", async ({ outline, index }) => {
    for (const wrap of ["inFront", "inline"] as const) {
      expect(
        await paint(
          lineDrawing({
            widthPx: 100,
            heightPx: 0,
            wrap,
            outline,
            style: styleReference(index),
          }),
        ),
      ).toEqual({ displayList: [], pagePainter: [] });
    }
  });

  test("a line's own markup is painted, not its VML fallback", async () => {
    const line = lineDrawing({ widthPx: 100, heightPx: 0 });
    const drawing = line.slice("<w:r>".length, -"</w:r>".length);
    const { displayList, pagePainter } = await paint(
      `<w:r><mc:AlternateContent><mc:Choice Requires="wps">${drawing}</mc:Choice><mc:Fallback><w:pict><v:line style="position:absolute" from="0,0" to="10pt,0" strokecolor="blue"/></w:pict></mc:Fallback></mc:AlternateContent></w:r>`,
    );
    for (const painted of [only(displayList), only(pagePainter)]) {
      expectPoint(vectorOf(painted), { x: 100, y: 0 });
      expect(painted.color).toBe("192,0,0,1");
    }
  });

  test(
    "ends, color, width and dash agree over flips, turns, sizes and dashes",
    async () => {
      const size = fc.oneof(fc.constant(0), fc.integer({ min: 1, max: 200 }));
      await assertProperty(
        fc.asyncProperty(
          fc.record({
            widthPx: size,
            heightPx: size,
            flipH: fc.boolean(),
            flipV: fc.boolean(),
            degrees: fc.constantFrom(0, 45, 90, 180, 270),
            preset: fc.constantFrom("line", "straightConnector1"),
            wrap: fc.constantFrom("behind", "inFront", "square"),
          }),
          fc.integer({ min: 0, max: 120_000 }),
          fc.constantFrom("solid", "dash", "lgDashDot", "sysDot"),
          fc.boolean(),
          async (shape, width, dash, editable) => {
            const markup = lineDrawing({
              ...shape,
              outline: `<a:ln w="${String(width)}">${RED}<a:prstDash val="${dash}"/></a:ln>`,
            });
            const { displayList, pagePainter } = await paint(
              editable ? asEditableShape(markup) : markup,
            );
            const inList = only(displayList);
            const onPage = only(pagePainter);
            const expected = expectedEnds(shape);
            for (const line of [inList, onPage]) {
              expectPoint(line.from, expected.from);
              expectPoint(line.to, expected.to);
              expect(line.thickness).toBeGreaterThan(0);
            }
            expect(strokeOf(onPage)).toEqual(strokeOf(inList));
            if (width >= EMU_PER_PIXEL) {
              expect(inList.thickness).toBeCloseTo(width / EMU_PER_PIXEL, 2);
            }
            expect(inList.dash.length > 0).toBe(dash !== "solid");
          },
        ),
        {
          numRuns: 40,
          id: "straight line placement and stroke agree across painters",
        },
      );
    },
    propertyTestTimeout(60_000),
  );
});
