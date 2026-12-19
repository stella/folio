import { describe, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../../test/harnessDom";
import { LayoutPainter } from "../../layout-painter";
import { parseFontFamilyList } from "../../utils/fontResolver";
import { MEASURED_TEXT_STYLES } from "../../utils/measuredTextStyles";
import { UNDERLINE_STROKES } from "../build/strokes";
import { underlineThicknessPx } from "../build/textDecorations";
import { releaseDisplayPageResources } from "../pageResourceOwnership";
import { DISPLAY_PRIMITIVE_KINDS } from "../primitives";
import type {
  DisplayFontFace,
  DisplayGlyphRun,
  DisplayHitRegion,
  DisplayImageSource,
  DisplayList,
  DisplayPage,
  DisplayPrimitive,
  DisplayStrokePattern,
} from "../types";
import {
  renderDisplayListToDom,
  renderDisplayPageToDom,
} from "./renderDisplayListToDom";

/**
 * Bun's test runtime has no DOM and the repository carries neither happy-dom
 * nor jsdom, so the renderer is driven against the narrow surface it actually
 * uses. `style` and `dataset` are plain objects, which means a stub property
 * is camelCase where a browser would expose `data-advance-sum`.
 */
type StubElement = {
  readonly tagName: string;
  readonly style: Record<string, string>;
  readonly dataset: Record<string, string>;
  readonly children: StubElement[];
  readonly attributes: Record<string, string>;
  className: string;
  id: string;
  textContent: string;
  href: string;
  title: string;
  src: string;
  alt: string;
  readonly append: (...nodes: StubElement[]) => void;
  readonly setAttribute: (name: string, value: string) => void;
};

const createStubElement = (tagName: string): StubElement => {
  const children: StubElement[] = [];
  const attributes: Record<string, string> = {};
  return {
    tagName,
    style: {},
    dataset: {},
    children,
    attributes,
    className: "",
    id: "",
    textContent: "",
    href: "",
    title: "",
    src: "",
    alt: "",
    append: (...nodes) => {
      children.push(...nodes);
    },
    setAttribute: (name, value) => {
      attributes[name] = value;
    },
  };
};

// SAFETY: the renderer touches only createElement plus the element properties
// StubElement declares; nothing here reaches the rest of the DOM API.
const stubDocument = () =>
  ({ createElement: createStubElement }) as unknown as Document;

const asStub = (element: HTMLElement) => element as unknown as StubElement;

const FONT: DisplayFontFace = {
  family: "Times New Roman",
  weight: 400,
  italic: false,
  generic: "serif",
  fallbacks: [],
  fontBoxAscentRatio: 0.75,
  fontBoxDescentRatio: 0.25,
};

const EMBEDDED_FONT: DisplayFontFace = {
  ...FONT,
  family: "Folio Sans",
  generic: "sans-serif",
  fallbacks: [],
  embedded: { id: "embedded-1", bytes: new Uint8Array([0, 1, 0, 0]) },
};

const IMAGE: DisplayImageSource = {
  format: "png",
  bytes: new Uint8Array([137, 80, 78, 71]),
  pixelWidth: 2,
  pixelHeight: 2,
};

const BLUE = { r: 0, g: 0, b: 255, a: 1 };

const emptyPage = (primitives: readonly DisplayPrimitive[]): DisplayPage => ({
  pageNumber: 1,
  widthPx: 816,
  heightPx: 1056,
  orientation: "portrait",
  regions: [],
  primitives,
  links: [],
  comments: [],
});

const renderPrimitives = (
  primitives: readonly DisplayPrimitive[],
  fonts: readonly DisplayFontFace[] = [FONT],
) =>
  asStub(
    renderDisplayPageToDom(emptyPage(primitives), {
      doc: stubDocument(),
      fonts,
      images: [IMAGE],
      pageIndex: 0,
    }),
  );

/** The run's text as a document-order reader (a `Range`, a copy) sees it. */
const runText = (span: StubElement | undefined) => span?.textContent ?? "";

test("decoration-only glyph ranges preserve source metadata without editing positions", () => {
  const run = {
    kind: "glyphRun",
    font: 0,
    fontSizePx: 12,
    color: { r: 0, g: 0, b: 0, a: 1 },
    xPx: 100,
    baselineYPx: 50,
    text: "cached field",
    advancesPx: Array.from("cached field", () => 5),
    direction: "ltr",
    kerning: false,
    smallCaps: false,
    decorationRange: {
      start: 12,
      end: 13,
      story: { kind: "header", rId: "rId7" },
      textOffset: 0,
    },
  } as const satisfies DisplayGlyphRun;
  const page = renderPrimitives([run]);
  const span = page.children.at(0);
  expect(span?.textContent).toBe("cached field");
  expect(span?.dataset).toMatchObject({
    decorationStart: "12",
    decorationEnd: "13",
    decorationTextOffset: "0",
    story: "header",
    hfRid: "rId7",
  });
  expect(span?.dataset["pmStart"]).toBeUndefined();
  expect(span?.dataset["pmEnd"]).toBeUndefined();
});

const findByClass = (
  element: StubElement,
  className: string,
): StubElement | undefined => {
  if (element.className.split(" ").includes(className)) {
    return element;
  }
  for (const child of element.children) {
    const found = findByClass(child, className);
    if (found !== undefined) {
      return found;
    }
  }
  return undefined;
};

/**
 * One primitive per discriminator. `satisfies Record<...>` is what makes a new
 * kind a compile error here rather than a mark that quietly never renders.
 */
const PRIMITIVE_SAMPLES = {
  glyphRun: {
    kind: "glyphRun",
    font: 0,
    fontSizePx: 12,
    color: { r: 0, g: 0, b: 0, a: 1 },
    xPx: 100,
    baselineYPx: 50,
    text: "abc",
    advancesPx: [5, 6, 7],
    direction: "ltr",
    kerning: false,
    smallCaps: false,
  },
  rect: {
    kind: "rect",
    rect: { xPx: 10, yPx: 20, widthPx: 30, heightPx: 40 },
    fill: BLUE,
  },
  line: {
    kind: "line",
    x1Px: 0,
    y1Px: 10,
    x2Px: 100,
    y2Px: 10,
    stroke: { color: BLUE, thicknessPx: 1, pattern: "solid" },
  },
  polygon: {
    kind: "polygon",
    points: [
      { xPx: 10, yPx: 20 },
      { xPx: 40, yPx: 20 },
      { xPx: 25, yPx: 50 },
    ],
    fill: BLUE,
  },
  polyline: {
    kind: "polyline",
    points: [
      { xPx: 10, yPx: 20 },
      { xPx: 25, yPx: 50 },
      { xPx: 40, yPx: 20 },
    ],
    stroke: { color: BLUE, thicknessPx: 1, pattern: "solid" },
  },
  image: {
    kind: "image",
    image: 0,
    rect: { xPx: 0, yPx: 0, widthPx: 100, heightPx: 100 },
    opacity: 1,
  },
  clipGroup: {
    kind: "clipGroup",
    rect: { xPx: 0, yPx: 0, widthPx: 10, heightPx: 10 },
    children: [],
    regions: [],
  },
  rotateGroup: {
    kind: "rotateGroup",
    degrees: 45,
    originXPx: 5,
    originYPx: 5,
    children: [],
    regions: [],
  },
  opacityGroup: {
    kind: "opacityGroup",
    opacity: 0.5,
    children: [],
  },
} satisfies Record<DisplayPrimitive["kind"], DisplayPrimitive>;

const renderRun = (run: Partial<DisplayGlyphRun>) =>
  renderPrimitives([{ ...PRIMITIVE_SAMPLES.glyphRun, ...run }]).children.at(0);

const listOf = (
  pages: readonly DisplayPage[],
  fonts: readonly DisplayFontFace[] = [FONT],
): DisplayList => ({
  pages,
  fonts,
  images: [IMAGE],
  outline: [],
  metadata: {},
  unsupported: [],
});

describe("renderDisplayListToDom", () => {
  test("renders region classes and editing model attributes", () => {
    const rect = { xPx: 10, yPx: 20, widthPx: 30, heightPx: 40 };
    const region = (
      kind: DisplayHitRegion["kind"],
      model?: DisplayHitRegion["model"],
    ): DisplayHitRegion => ({
      kind,
      rect,
      from: 0,
      to: 0,
      children: [],
      ...(model ? { model } : {}),
    });
    const regions: DisplayHitRegion[] = [
      region("headerSlot", { story: { kind: "header", rId: "rId7" } }),
      region("footerSlot", { story: { kind: "footer", rId: null } }),
      region("line", {
        blockId: "paragraph-1",
        pmRange: { start: 12, end: 18, story: { kind: "body" } },
        commentIds: [42],
      }),
      region("tableRow", { rowIndex: 3 }),
      region("tableCell", { rowIndex: 3, columnIndex: 2 }),
      region("note", { story: { kind: "footnote", id: 9 } }),
      region("tab", {
        pmRange: { start: 15, end: 16, story: { kind: "body" } },
      }),
    ];
    const page = asStub(
      renderDisplayPageToDom(
        { ...emptyPage([]), regions },
        { doc: stubDocument(), fonts: [FONT], images: [IMAGE], pageIndex: 0 },
      ),
    );

    expect(findByClass(page, "layout-page-header")?.dataset).toMatchObject({
      story: "header",
      rid: "rId7",
      hfRid: "rId7",
      hfRId: "rId7",
      hfSlotKind: "header",
      hfKind: "header",
    });
    expect(findByClass(page, "layout-page-footer")?.dataset).toEqual({
      story: "footer",
    });
    expect(findByClass(page, "layout-line")?.dataset).toMatchObject({
      blockId: "paragraph-1",
      pmStart: "12",
      pmEnd: "18",
      story: "body",
      commentId: "42",
    });
    expect(findByClass(page, "layout-table-row")?.dataset).toMatchObject({
      rowIndex: "3",
    });
    expect(findByClass(page, "layout-table-cell")?.dataset).toMatchObject({
      rowIndex: "3",
      columnIndex: "2",
    });
    expect(findByClass(page, "layout-note")?.dataset).toMatchObject({
      story: "footnote",
      noteKind: "footnote",
      noteId: "9",
    });
    expect(findByClass(page, "layout-run-tab")?.dataset).toMatchObject({
      pmStart: "15",
      pmEnd: "16",
    });
    // One range, so no membership list: the DOM is what it was before
    // overlapping ranges got a spelling of their own.
    expect(
      findByClass(page, "layout-line")?.dataset["commentIds"],
    ).toBeUndefined();
  });

  test("a region inside overlapping comment ranges advertises every comment", () => {
    const regions: DisplayHitRegion[] = [
      {
        kind: "line",
        rect: { xPx: 0, yPx: 0, widthPx: 10, heightPx: 10 },
        from: 0,
        to: 0,
        children: [],
        model: { commentIds: [7, 9] },
      },
    ];
    const page = asStub(
      renderDisplayPageToDom(
        { ...emptyPage([]), regions },
        { doc: stubDocument(), fonts: [FONT], images: [IMAGE], pageIndex: 0 },
      ),
    );

    expect(findByClass(page, "layout-line")?.dataset).toMatchObject({
      commentId: "7",
      commentIds: "7 9",
    });
  });

  test("renders one page element per display page, in page order", () => {
    const list = listOf([emptyPage([]), { ...emptyPage([]), pageNumber: 7 }]);

    const pages = renderDisplayListToDom(list, { doc: stubDocument() }).map(
      asStub,
    );

    expect(pages).toHaveLength(2);
    expect(pages.map((page) => page.className)).toEqual([
      "layout-page",
      "layout-page",
    ]);
    // Anchors follow the list index, not the engine's physical page number.
    expect(pages.map((page) => page.id)).toEqual(["page-0", "page-1"]);
    expect(pages.at(0)?.style["width"]).toBe("816px");
  });

  test("states the measured text properties on the page, so a host page's stop there", () => {
    const [page] = renderDisplayListToDom(listOf([emptyPage([])]), {
      doc: stubDocument(),
    }).map(asStub);

    expect(page?.style).toMatchObject(MEASURED_TEXT_STYLES);
  });

  test("paints every primitive kind", () => {
    for (const kind of DISPLAY_PRIMITIVE_KINDS) {
      const page = renderPrimitives([PRIMITIVE_SAMPLES[kind]]);
      expect(
        page.children.length,
        `no element painted for ${kind}`,
      ).toBeGreaterThan(0);
    }
  });

  test("a font-family stack reads back as exactly the authored family names", () => {
    const families = [
      'Plain "Quoted" Face',
      'Trailing\\", background-image: url(x), "',
      "Back\\slash",
      "Two\nLines\r\fFace",
    ];
    for (const family of families) {
      const span = renderPrimitives(
        [PRIMITIVE_SAMPLES.glyphRun],
        [{ ...FONT, family, fallbacks: ["Arial"] }],
      ).children.at(0);
      expect(parseFontFamilyList(span?.style["fontFamily"] ?? "")).toEqual([
        family,
        "Arial",
        "serif",
      ]);
    }
  });

  test("places a glyph run on its own baseline, sized by its advances", () => {
    const span = renderPrimitives([PRIMITIVE_SAMPLES.glyphRun]).children.at(0);

    expect(span?.tagName).toBe("span");
    expect(span?.style["left"]).toBe("100px");
    // A 12px face whose font box is 0.75 above the baseline: the box top is
    // 9px above it and the line box is exactly the font box tall.
    expect(span?.style["top"]).toBe("41px");
    expect(span?.style["lineHeight"]).toBe("12px");
    expect(span?.style["width"]).toBe("18px");
    expect(span?.dataset["advanceSum"]).toBe("18");
    expect(runText(span)).toBe("abc");
    expect(span?.style["fontFamily"]).toBe(`"Times New Roman", serif`);
    expect(span?.style["direction"]).toBe("ltr");
    // Nothing may re-derive a position from inline flow, or re-order a run.
    expect(span?.style["textAlign"]).toBeUndefined();
    expect(span?.style["textIndent"]).toBeUndefined();
    expect(span?.style["unicodeBidi"]).toBeUndefined();
  });

  test("states whether the run kerns rather than leaving it to the browser", () => {
    // A browser asked nothing kerns whenever the face has the table, and OOXML
    // kerns only above `w:kern`. A run measured unkerned and painted kerned is
    // narrower than the line it was fitted into.
    expect(renderRun({ kerning: false })?.style["fontKerning"]).toBe("none");
    expect(renderRun({ kerning: true })?.style["fontKerning"]).toBe("normal");
  });

  test("paints a small-caps glyph run's text and size as given, not as CSS font-variant", () => {
    // The producer (paragraphPrimitives.ts's `smallCapsGlyphRunSegments`)
    // already split a mixed-case `w:smallCaps` run into full-size and
    // shrunken, uppercased segments; this backend just draws each one's text
    // at its own `fontSizePx`, exactly as it would any other glyph run.
    // `font-variant: small-caps` is never set: a browser's own synthesis of
    // that scales at its own, uncontrollable ratio.
    expect(
      renderRun({ smallCaps: true })?.style["fontVariant"],
    ).toBeUndefined();
    expect(
      renderRun({ smallCaps: false })?.style["fontVariant"],
    ).toBeUndefined();
  });

  test("reapplies the spacing the advances were measured with", () => {
    const span = renderRun({
      adjustments: {
        letterSpacingPx: 2,
        horizontalScale: 1,
        wordSpacingPx: -1.5,
      },
    });

    expect(span?.style["letterSpacing"]).toBe("2px");
    expect(span?.style["wordSpacing"]).toBe("-1.5px");
    expect(span?.style["transform"]).toBeUndefined();
  });

  test("keeps a no-break space out of a justified line's word spacing", () => {
    // The advances stretch only U+0020, but CSS word-spacing widens a no-break
    // space too: painted under the run's spacing, the rest of the run would
    // overlap the next run on a stretched line and leave a gap on a shrunk one.
    for (const wordSpacingPx of [3, -1.5]) {
      const span = renderRun({
        text: "\u00A7\u00A040 BCA: \u201E",
        advancesPx: [6, 3, 6, 6, 3, 6, 6, 6, 3, 3, 6],
        adjustments: { letterSpacingPx: 0, horizontalScale: 1, wordSpacingPx },
      });

      expect(span?.style["wordSpacing"]).toBe(`${wordSpacingPx}px`);
      expect(span?.textContent).toBe("");
      expect(
        span?.children.map((part) => [
          part.textContent,
          part.style["wordSpacing"],
        ]),
      ).toEqual([
        ["\u00A7", undefined],
        ["\u00A0", "0"],
        ["40 BCA: \u201E", undefined],
      ]);
    }
  });

  test("leaves a run's text whole when nothing stretches its spaces", () => {
    expect(
      renderRun({ text: "a\u00A0b", advancesPx: [6, 3, 6] }),
    ).toMatchObject({ textContent: "a\u00A0b", children: [] });
    expect(
      renderRun({
        text: "a b",
        advancesPx: [6, 6, 6],
        adjustments: {
          letterSpacingPx: 0,
          horizontalScale: 1,
          wordSpacingPx: 2,
        },
      }),
    ).toMatchObject({ textContent: "a b", children: [] });
  });

  test("scales a run's glyphs and states its box before the scale", () => {
    // The transform scales whatever it is given, so a box already at the
    // declared width would be scaled twice, and so would the spacing.
    const span = renderRun({
      advancesPx: [10, 10],
      text: "ab",
      adjustments: { letterSpacingPx: 3, horizontalScale: 2, wordSpacingPx: 4 },
    });

    expect(span?.style["transform"]).toBe("scaleX(2)");
    expect(span?.style["transformOrigin"]).toBe("left center");
    expect(span?.style["width"]).toBe("10px");
    expect(span?.dataset["advanceSum"]).toBe("20");
    expect(span?.style["letterSpacing"]).toBe("1.5px");
    expect(span?.style["wordSpacing"]).toBe("2px");
  });

  test("a run with nothing added to its advances carries no spacing at all", () => {
    const span = renderRun({});

    expect(span?.style["letterSpacing"]).toBeUndefined();
    expect(span?.style["wordSpacing"]).toBeUndefined();
    expect(span?.style["transform"]).toBeUndefined();
  });

  test("names every family the measurer would have fallen through", () => {
    // A face is a stack. Handed only its first entry, a host missing that entry
    // drops straight to the generic and paints a face nothing was measured in.
    const face: DisplayFontFace = {
      ...FONT,
      family: "Calibri",
      fallbacks: ["Carlito", "Arial"],
      generic: "sans-serif",
    };
    const page = renderPrimitives([PRIMITIVE_SAMPLES.glyphRun], [face]);

    expect(page.children.at(0)?.style["fontFamily"]).toBe(
      `"Calibri", "Carlito", "Arial", sans-serif`,
    );
  });

  test("gives an rtl run the same box as an ltr one", () => {
    const ltr = renderPrimitives([PRIMITIVE_SAMPLES.glyphRun]).children.at(0);
    const rtl = renderPrimitives([
      { ...PRIMITIVE_SAMPLES.glyphRun, direction: "rtl" },
    ]).children.at(0);

    expect(rtl?.style["left"]).toBe(ltr?.style["left"]);
    expect(rtl?.style["width"]).toBe(ltr?.style["width"]);
    expect(rtl?.style["direction"]).toBe("rtl");
  });

  test("forces the order of an override and leaves an embedding to resolve", () => {
    // The same mixed-direction text: the wrapper's control is the only
    // difference, and it is what decides whether the browser may reorder the
    // Latin word inside the rtl run.
    const mixed = {
      text: "אabc",
      advancesPx: [4, 5, 6, 7],
      direction: "rtl",
    } as const;

    expect(
      renderRun({ ...mixed, unicodeBidi: "bidi-override" })?.style[
        "unicodeBidi"
      ],
    ).toBe("bidi-override");
    expect(
      renderRun({ ...mixed, unicodeBidi: "embed" })?.style["unicodeBidi"],
    ).toBe("embed");
    expect(renderRun(mixed)?.style["unicodeBidi"]).toBeUndefined();
  });

  test("emits a run's text as one shaped element", () => {
    // The display list places the origin; the browser shapes inside the run,
    // which is the only thing that can form a ligature, kern a pair, or pick a
    // cursive letter's positional form. Splitting the run into a box per code
    // point would override all three.
    const span = renderRun({ text: "abc", advancesPx: [5, 6, 7] });

    expect(runText(span)).toBe("abc");
    expect(span?.children.length ?? 0).toBe(0);
    expect(span?.style["width"]).toBe("18px");
    expect(span?.dataset["advanceSum"]).toBe("18");
  });

  test("keeps a cursively joined word whole", () => {
    // Nothing may split it: isolated forms are what a reader would see.
    const span = renderRun({
      text: "\u0628\u064a\u062a",
      advancesPx: [6, 6, 6],
    });

    expect(runText(span)).toBe("\u0628\u064a\u062a");
    expect(span?.children.length ?? 0).toBe(0);
  });

  test("counts code points, not UTF-16 units, when sizing a run", () => {
    const span = renderRun({ text: "a\u{1f600}b", advancesPx: [5, 12, 5] });

    expect(span?.dataset["advanceSum"]).toBe("22");
    expect(runText(span)).toBe("a\u{1f600}b");
  });

  test("refuses a run whose advances do not match its code points", () => {
    expect(() => renderRun({ text: "abc", advancesPx: [5, 6] })).toThrow();
  });

  test("gives each stroke pattern a distinguishable background", () => {
    const patterns: readonly DisplayStrokePattern[] = [
      "solid",
      "dashed",
      "dotted",
      "double",
      "wavy",
    ];

    const backgrounds = patterns.map((pattern) => {
      const element = renderPrimitives([
        {
          ...PRIMITIVE_SAMPLES.line,
          stroke: { color: BLUE, thicknessPx: 2, pattern },
        },
      ]).children.at(0);
      return element?.style["background"] ?? "";
    });

    expect(new Set(backgrounds).size).toBe(patterns.length);
    expect(backgrounds.every((background) => background.length > 0)).toBe(true);
  });

  test("reaches across the path only as far as the pattern needs", () => {
    const crossExtent = (pattern: DisplayStrokePattern) => {
      const element = renderPrimitives([
        {
          ...PRIMITIVE_SAMPLES.line,
          stroke: { color: BLUE, thicknessPx: 2, pattern },
        },
      ]).children.at(0);
      return [element?.style["height"], element?.style["top"]];
    };

    // Centred on the path: a 2px dash sits 1px above y=10, a 6px double 3px.
    expect(crossExtent("dashed")).toEqual(["2px", "9px"]);
    expect(crossExtent("double")).toEqual(["6px", "7px"]);
    expect(crossExtent("wavy")).toEqual(["6px", "7px"]);
  });

  test("draws dashes on the shared period", () => {
    const element = renderPrimitives([
      {
        ...PRIMITIVE_SAMPLES.line,
        stroke: { color: BLUE, thicknessPx: 2, pattern: "dashed" },
      },
    ]).children.at(0);

    // STROKE_DASH_FACTORS.dashed is 3 on, 2 off, at 2px thick.
    expect(element?.style["background"]).toBe(
      "repeating-linear-gradient(to right, rgb(0, 0, 255) 0px, rgb(0, 0, 255) 6px, transparent 6px, transparent 10px)",
    );
  });

  test("rotates a diagonal line about its first endpoint", () => {
    const element = renderPrimitives([
      { ...PRIMITIVE_SAMPLES.line, x1Px: 0, y1Px: 0, x2Px: 3, y2Px: 4 },
    ]).children.at(0);

    expect(element?.style["width"]).toBe("5px");
    expect(element?.style["transformOrigin"]).toBe("0 50%");
    expect(element?.style["transform"]).toBe("rotate(53.13010235415598deg)");
  });

  test("clips a group and offsets its children to the clip origin", () => {
    const clip = renderPrimitives([
      {
        kind: "clipGroup",
        rect: { xPx: 10, yPx: 20, widthPx: 100, heightPx: 50 },
        regions: [],
        children: [
          {
            kind: "rect",
            rect: { xPx: 30, yPx: 60, widthPx: 5, heightPx: 5 },
            fill: BLUE,
          },
        ],
      },
    ]).children.at(0);

    expect(clip?.style["overflow"]).toBe("hidden");
    expect(clip?.style["left"]).toBe("10px");
    expect(clip?.style["top"]).toBe("20px");
    expect(clip?.style["width"]).toBe("100px");

    const child = clip?.children.at(0);
    expect(child?.style["left"]).toBe("20px");
    expect(child?.style["top"]).toBe("40px");
  });

  test("keeps child coordinates through transformed and opacity groups", () => {
    const rotate = renderPrimitives([
      {
        kind: "rotateGroup",
        degrees: 90,
        originXPx: 40,
        originYPx: 50,
        scaleX: -1,
        scaleY: -1,
        children: [PRIMITIVE_SAMPLES.rect],
        regions: [],
      },
    ]).children.at(0);

    expect(rotate?.style["transform"]).toBe(
      "rotate(90deg) scaleX(-1) scaleY(-1)",
    );
    expect(rotate?.style["transformOrigin"]).toBe("40px 50px");
    expect(rotate?.children.at(0)?.style["left"]).toBe("10px");

    const opacity = renderPrimitives([
      {
        kind: "opacityGroup",
        opacity: 0.25,
        children: [PRIMITIVE_SAMPLES.rect],
      },
    ]).children.at(0);

    expect(opacity?.style["opacity"]).toBe("0.25");
    expect(opacity?.children.at(0)?.style["top"]).toBe("20px");
  });

  test("serializes an opaque colour as rgb and a translucent one as rgba", () => {
    const opaque = renderPrimitives([
      {
        kind: "rect",
        rect: PRIMITIVE_SAMPLES.rect.rect,
        fill: { r: 1, g: 2, b: 3, a: 1 },
      },
    ]).children.at(0);
    const translucent = renderPrimitives([
      {
        kind: "rect",
        rect: PRIMITIVE_SAMPLES.rect.rect,
        fill: { r: 1, g: 2, b: 3, a: 0.5 },
      },
    ]).children.at(0);

    expect(opaque?.style["backgroundColor"]).toBe("rgb(1, 2, 3)");
    expect(translucent?.style["backgroundColor"]).toBe("rgba(1, 2, 3, 0.5)");
  });

  test("centres a solid rect border on the rect path", () => {
    const element = renderPrimitives([
      {
        kind: "rect",
        rect: { xPx: 10, yPx: 20, widthPx: 30, heightPx: 40 },
        stroke: { color: BLUE, thicknessPx: 2, pattern: "solid" },
      },
    ]).children.at(0);

    expect(element?.style["left"]).toBe("9px");
    expect(element?.style["width"]).toBe("32px");
    expect(element?.style["boxSizing"]).toBe("border-box");
    expect(element?.style["border"]).toBe("2px solid rgb(0, 0, 255)");
  });

  test("strokes a patterned rect edge by edge, sharing the line implementation", () => {
    for (const pattern of ["dashed", "dotted", "double", "wavy"] as const) {
      const children = renderPrimitives([
        {
          kind: "rect",
          rect: { xPx: 0, yPx: 0, widthPx: 10, heightPx: 10 },
          stroke: { color: BLUE, thicknessPx: 1, pattern },
        },
      ]).children;

      expect(children, pattern).toHaveLength(5);
      expect(children.at(0)?.style["border"], pattern).toBeUndefined();
      const line = renderPrimitives([
        {
          kind: "line",
          x1Px: 0,
          y1Px: 0,
          x2Px: 10,
          y2Px: 0,
          stroke: { color: BLUE, thicknessPx: 1, pattern },
        },
      ]).children.at(0);
      expect(children.at(1)?.style["background"], pattern).toBe(
        line?.style["background"] ?? "",
      );
    }
  });

  test("draws a heavy underline at the weight the producer stroked it with", () => {
    const FONT_SIZE_PX = 16;
    const PATH_YPX = 20;
    const heavyPx =
      underlineThicknessPx(FONT_SIZE_PX) * UNDERLINE_STROKES.thick.weight;
    const underline = (thicknessPx: number) =>
      renderPrimitives([
        {
          kind: "line",
          x1Px: 0,
          y1Px: PATH_YPX,
          x2Px: 100,
          y2Px: PATH_YPX,
          stroke: { color: BLUE, thicknessPx, pattern: "solid" },
        },
      ]).children.at(0);

    const heavy = underline(heavyPx);
    expect(heavy?.style["height"]).toBe(`${heavyPx}px`);
    // Centred on the path, so the extra weight grows both ways.
    expect(heavy?.style["top"]).toBe(`${PATH_YPX - heavyPx / 2}px`);
    expect(underline(underlineThicknessPx(FONT_SIZE_PX))?.style["height"]).toBe(
      `${heavyPx / UNDERLINE_STROKES.thick.weight}px`,
    );
  });

  test("crops an image by oversizing it inside a clipping div", () => {
    const clip = renderPrimitives([
      {
        kind: "image",
        image: 0,
        rect: { xPx: 0, yPx: 0, widthPx: 50, heightPx: 50 },
        crop: { l: 0.25, t: 0, r: 0.25, b: 0.5 },
        opacity: 0.5,
        brightness: 70.001,
        contrast: -70,
      },
    ]).children.at(0);

    expect(clip?.style["overflow"]).toBe("hidden");

    const image = clip?.children.at(0);
    expect(image?.tagName).toBe("img");
    expect(image?.style["width"]).toBe("100px");
    expect(image?.style["height"]).toBe("100px");
    expect(image?.style["left"]).toBe("-25px");
    expect(image?.style["top"]).toBe("0px");
    expect(image?.style["opacity"]).toBe("0.5");
    expect(image?.style["filter"]).toBe(
      "contrast(0.157067) brightness(1.910013)",
    );
    expect(
      image?.src.startsWith("blob:") || image?.src.startsWith("data:image/png"),
    ).toBe(true);
  });

  test("registers an embedded face once and names it ahead of the family", () => {
    const pages = renderDisplayListToDom(
      listOf(
        [emptyPage([PRIMITIVE_SAMPLES.glyphRun]), emptyPage([])],
        [EMBEDDED_FONT],
      ),
      { doc: stubDocument() },
    ).map(asStub);

    const rules = pages.map((page) => page.children.at(0));
    expect(rules.map((rule) => rule?.tagName)).toEqual(["style", "style"]);
    expect(rules.at(0)?.textContent).toContain(`font-family: "embedded-1"`);
    expect(rules.at(0)?.textContent).toContain("font-weight: 400");
    // One blob for the whole render, so one revoke releases the bytes.
    expect(rules.at(1)?.textContent).toBe(rules.at(0)?.textContent ?? "");

    const span = pages.at(0)?.children.at(1);
    expect(span?.style["fontFamily"]).toBe(
      `"embedded-1", "Folio Sans", sans-serif`,
    );
  });

  test("omits the style element when no face is embedded", () => {
    expect(renderPrimitives([]).children).toHaveLength(0);
  });

  test("paints links above the marks, addressing pages by list index", () => {
    const page = asStub(
      renderDisplayPageToDom(
        {
          ...emptyPage([PRIMITIVE_SAMPLES.rect]),
          links: [
            {
              rect: { xPx: 1, yPx: 2, widthPx: 3, heightPx: 4 },
              target: { kind: "external", href: "https://example.org/" },
              tooltip: "Example",
            },
            {
              rect: { xPx: 5, yPx: 6, widthPx: 7, heightPx: 8 },
              target: { kind: "page", pageIndex: 2, yPx: 100 },
            },
          ],
        },
        { doc: stubDocument(), fonts: [FONT], images: [IMAGE], pageIndex: 0 },
      ),
    );

    const [external, internal] = page.children.slice(1);
    expect(external?.tagName).toBe("a");
    expect(external?.href).toBe("https://example.org/");
    expect(external?.title).toBe("Example");
    expect(external?.style["left"]).toBe("1px");
    expect(internal?.href).toBe("#page-2");
  });

  test("panics on a font ref the display list cannot resolve", () => {
    expect(() =>
      renderDisplayPageToDom(emptyPage([PRIMITIVE_SAMPLES.glyphRun]), {
        doc: stubDocument(),
        fonts: [],
        images: [],
        pageIndex: 0,
      }),
    ).toThrow(/font ref 0 is out of range/);
  });

  test("paints the page background before any primitive", () => {
    const page = asStub(
      renderDisplayPageToDom(emptyPage([]), {
        doc: stubDocument(),
        fonts: [],
        images: [],
        pageIndex: 0,
        pageBackground: { r: 255, g: 255, b: 255, a: 1 },
      }),
    );

    expect(page.style["backgroundColor"]).toBe("rgb(255, 255, 255)");
  });

  test("an SVG is never an object URL, which would run its scripts as the page's own", () => {
    const page = asStub(
      renderDisplayPageToDom(emptyPage([PRIMITIVE_SAMPLES.image]), {
        doc: stubDocument(),
        fonts: [],
        images: [
          {
            format: "svg",
            bytes: new TextEncoder().encode("<svg/>"),
            pixelWidth: 10,
            pixelHeight: 10,
          },
        ],
        pageIndex: 0,
        binaryUrls: "objectUrl",
      }),
    );

    expect(page.children.at(0)?.children.at(0)?.src).toStartWith(
      "data:image/svg+xml;",
    );
  });

  test("releases page image URLs and shared font URLs after their last page", () => {
    const created: string[] = [];
    const revoked: string[] = [];
    const originalCreate = URL.createObjectURL;
    const originalRevoke = URL.revokeObjectURL;
    Object.defineProperty(URL, "createObjectURL", {
      configurable: true,
      value: () => {
        const url = `blob:display-resource-${created.length}`;
        created.push(url);
        return url;
      },
    });
    Object.defineProperty(URL, "revokeObjectURL", {
      configurable: true,
      value: (url: string) => revoked.push(url),
    });

    try {
      const pages = renderDisplayListToDom(
        listOf(
          [
            emptyPage([PRIMITIVE_SAMPLES.image]),
            emptyPage([PRIMITIVE_SAMPLES.image]),
          ],
          [EMBEDDED_FONT],
        ),
        { doc: stubDocument() },
      );

      expect(created).toHaveLength(3);
      releaseDisplayPageResources(pages[0]!);
      expect(revoked).toEqual([created[1]]);
      releaseDisplayPageResources(pages[1]!);
      expect([...revoked].sort()).toEqual([...created].sort());
      releaseDisplayPageResources(pages[1]!);
      expect([...revoked].sort()).toEqual([...created].sort());
    } finally {
      Object.defineProperty(URL, "createObjectURL", {
        configurable: true,
        value: originalCreate,
      });
      Object.defineProperty(URL, "revokeObjectURL", {
        configurable: true,
        value: originalRevoke,
      });
    }
  });

  test("LayoutPainter unmount releases resources owned by mounted display pages", () => {
    const originalDocument = globalThis.document;
    const releaseDom = acquireHarnessDom();
    const created: string[] = [];
    const revoked: string[] = [];
    const originalCreate = URL.createObjectURL;
    const originalRevoke = URL.revokeObjectURL;
    try {
      Object.defineProperty(URL, "createObjectURL", {
        configurable: true,
        value: () => {
          const url = `blob:display-unmount-${created.length}`;
          created.push(url);
          return url;
        },
      });
      Object.defineProperty(URL, "revokeObjectURL", {
        configurable: true,
        value: (url: string) => revoked.push(url),
      });

      const container = document.createElement("div");
      const painter = new LayoutPainter({ document });
      painter.mount(container);
      const page = renderDisplayListToDom(
        listOf([emptyPage([PRIMITIVE_SAMPLES.image])], [EMBEDDED_FONT]),
        { doc: document },
      )[0];
      if (!page) throw new Error("Expected one display page");
      container.append(page);

      painter.unmount();

      expect(revoked.sort()).toEqual(created.sort());
      expect(container.childElementCount).toBe(0);
    } finally {
      Object.defineProperty(URL, "createObjectURL", {
        configurable: true,
        value: originalCreate,
      });
      Object.defineProperty(URL, "revokeObjectURL", {
        configurable: true,
        value: originalRevoke,
      });
      releaseDom();
    }
    expect(globalThis.document).toBe(originalDocument);
  });
});
