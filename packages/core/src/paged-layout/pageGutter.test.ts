/**
 * `w:pgMar/@w:gutter` (§17.6.11) is space added to one margin for binding:
 * the left one, the right one under `w:rtlGutter` (§17.6.16), or the top one
 * under the document's `w:gutterAtTop` (§17.15.1.50). The text area loses it.
 */

import { describe, expect, test } from "bun:test";

import { buildRawPackage } from "../__tests__/documentShapes";
import { layoutDocxHeadless } from "../headless-layout";
import type { Layout } from "../layout-engine/types";
import { twipsToPixels } from "./sectionGeometry";

const W =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

const MARGIN = twipsToPixels(1440);
const GUTTER = twipsToPixels(720);
const WIDE_MARGIN = twipsToPixels(2160);

const pageBreakParagraph = (text: string): string =>
  `<w:p><w:r><w:t>${text}</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>`;

const sectPr = (extra = "", gutter = 720): string =>
  `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>` +
  `<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="${String(gutter)}"/>` +
  `${extra}</w:sectPr>`;

const settingsPart = (children: string) => ({
  path: "word/settings.xml",
  contentType:
    "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
  relationshipType: "settings",
  relationshipId: "rIdSettings",
  body: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${W}>${children}</w:settings>`,
});

const layOut = async (
  body: string,
  settings: string | undefined,
): Promise<Layout> => {
  const bytes = await buildRawPackage({
    body,
    styles: null,
    parts: settings === undefined ? [] : [settingsPart(settings)],
  });
  const result = await layoutDocxHeadless(bytes.buffer as ArrayBuffer);
  if (result.isErr()) {
    throw result.error;
  }
  return result.value.layout;
};

const sides = (layout: Layout) =>
  layout.pages.map((page) => ({
    top: page.margins.top,
    left: page.margins.left,
    right: page.margins.right,
  }));

/** The x of the first body fragment on each page. */
const textStarts = (layout: Layout) =>
  layout.pages.map((page) => page.fragments.at(0)?.x);

const TWO_PAGES =
  pageBreakParagraph("one") + "<w:p><w:r><w:t>two</w:t></w:r></w:p>";

describe("page gutter", () => {
  test("adds the gutter to the left margin", async () => {
    const layout = await layOut(TWO_PAGES + sectPr(), undefined);

    expect(sides(layout)).toEqual([
      { top: MARGIN, left: MARGIN + GUTTER, right: MARGIN },
      { top: MARGIN, left: MARGIN + GUTTER, right: MARGIN },
    ]);
    expect(textStarts(layout)).toEqual([MARGIN + GUTTER, MARGIN + GUTTER]);
  });

  test("adds the gutter to the right margin under w:rtlGutter", async () => {
    const layout = await layOut(TWO_PAGES + sectPr("<w:rtlGutter/>"), "");

    expect(sides(layout).at(0)).toEqual({
      top: MARGIN,
      left: MARGIN,
      right: MARGIN + GUTTER,
    });
    expect(textStarts(layout).at(0)).toBe(MARGIN);
  });

  test("adds the gutter to the top margin under w:gutterAtTop", async () => {
    const layout = await layOut(TWO_PAGES + sectPr(), "<w:gutterAtTop/>");

    expect(sides(layout).at(0)).toEqual({
      top: MARGIN + GUTTER,
      left: MARGIN,
      right: MARGIN,
    });
    expect(textStarts(layout).at(0)).toBe(MARGIN);
  });

  test("keeps the gutter on the inside edge of mirrored pages", async () => {
    const body =
      TWO_PAGES +
      `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>` +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="2160" w:header="720" w:footer="720" w:gutter="720"/>' +
      "</w:sectPr>";
    const layout = await layOut(body, "<w:mirrorMargins/>");

    expect(sides(layout)).toEqual([
      { top: MARGIN, left: WIDE_MARGIN + GUTTER, right: MARGIN },
      { top: MARGIN, left: MARGIN, right: WIDE_MARGIN + GUTTER },
    ]);
    expect(textStarts(layout)).toEqual([WIDE_MARGIN + GUTTER, MARGIN]);
  });

  test("narrows the text area of a later section by its own gutter", async () => {
    const body =
      `<w:p><w:pPr>${sectPr("", 0)}</w:pPr><w:r><w:t>one</w:t></w:r></w:p>` +
      "<w:p><w:r><w:t>two</w:t></w:r></w:p>" +
      sectPr("", 1440);
    const layout = await layOut(body, undefined);

    expect(sides(layout)).toEqual([
      { top: MARGIN, left: MARGIN, right: MARGIN },
      { top: MARGIN, left: MARGIN + MARGIN, right: MARGIN },
    ]);
    expect(textStarts(layout)).toEqual([MARGIN, MARGIN + MARGIN]);
  });
});
