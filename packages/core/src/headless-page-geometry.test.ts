/**
 * The page a headless layout gives the body: each section's own sheet, margins
 * and columns, the room its header and footer take, and the tables held to a
 * position on the page.
 */

import { panic } from "better-result";
import { afterEach, beforeEach, describe, expect, test } from "bun:test";

import { buildRawPackage, WORD_STYLES } from "./__tests__/documentShapes";
import { layoutDocxHeadless } from "./headless-layout";
import { installFixedWidthProvider } from "./layout-engine/measure/__tests__/fixedWidthProvider";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "./layout-engine/measure/measureProvider";
import type { Fragment, Page } from "./layout-engine/types";

let installedProvider = getMeasureProvider();

beforeEach(() => {
  installedProvider = getMeasureProvider();
  installFixedWidthProvider();
});

afterEach(() => {
  setMeasureProvider(installedProvider);
});

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const WML_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const R_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const WORDS = "The parties agree on the terms set out in this clause. ";
const paragraph = (text: string, pPr = ""): string =>
  `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const paragraphs = (count: number, text = "Clause."): string =>
  Array.from({ length: count }, () => paragraph(text)).join("");

const PORTRAIT = '<w:pgSz w:w="12240" w:h="15840"/>';
const LANDSCAPE = '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>';
const MARGINS =
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const section = (sheet: string, before = "", after = ""): string =>
  `<w:sectPr>${before}${sheet}${MARGINS}${after}</w:sectPr>`;

const table = (text: string, tblPr = "", width = 9360): string =>
  `<w:tbl><w:tblPr>${tblPr}<w:tblW w:w="${String(width)}" w:type="dxa"/></w:tblPr>` +
  `<w:tblGrid><w:gridCol w:w="${String(width)}"/></w:tblGrid>` +
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="${String(width)}" w:type="dxa"/></w:tcPr>${paragraph(text)}</w:tc></w:tr></w:tbl>`;

type Story = { kind: "header" | "footer"; lines: number; content?: string };

const layOut = async (body: string, stories: readonly Story[] = []) => {
  const bytes = await buildRawPackage({
    body,
    styles: WORD_STYLES,
    parts: stories.map(({ kind, lines, content }) => {
      const root = kind === "header" ? "hdr" : "ftr";
      return {
        path: `word/${kind}1.xml`,
        contentType: `${WML_CT}.${kind}+xml`,
        relationshipType: kind,
        relationshipId: `rId_${kind}`,
        body: `<w:${root} xmlns:w="${W_NS}">${content ?? paragraphs(lines, kind)}</w:${root}>`,
      };
    }),
  });
  const result = await layoutDocxHeadless(new Uint8Array(bytes).buffer);
  return result.isOk()
    ? result.value
    : panic(`layout failed: ${result.error.message}`, result.error.cause);
};

const reference = ({ kind }: Story): string =>
  `<w:${kind}Reference xmlns:r="${R_NS}" w:type="default" r:id="rId_${kind}"/>`;

const right = (fragment: Fragment): number => fragment.x + fragment.width;
const bottom = (fragment: Fragment): number => fragment.y + fragment.height;
const isFloating = (fragment: Fragment): boolean =>
  fragment.kind === "table" && fragment.isFloating === true;

type Band = { top: number; bottom: number };

/**
 * The bands of the page a fragment draws in. A paragraph that steps over a
 * held table keeps the step inside its own height, so it answers per line.
 */
const drawnBands = (
  fragment: Fragment,
  blockLookup: Awaited<ReturnType<typeof layOut>>["blockLookup"],
): Band[] => {
  const measure = blockLookup.get(String(fragment.blockId))?.measure;
  if (fragment.kind !== "paragraph" || measure?.kind !== "paragraph") {
    return [{ top: fragment.y, bottom: bottom(fragment) }];
  }
  let y = fragment.y;
  return measure.lines.slice(fragment.fromLine, fragment.toLine).map((line) => {
    const top = y + (line.floatSkipBefore ?? 0);
    y = top + line.lineHeight;
    return { top, bottom: y };
  });
};

describe("headless page geometry", () => {
  test.each([1, 4, 9])(
    "a header and a footer of %i lines keep clear of the body on every page",
    async (lines) => {
      const stories: Story[] = [
        { kind: "header", lines },
        { kind: "footer", lines },
      ];
      const { layout, furniture } = await layOut(
        paragraphs(260) + section(PORTRAIT, stories.map(reference).join("")),
        stories,
      );
      const header = furniture.headerContentByRId?.get("rId_header");
      const footer = furniture.footerContentByRId?.get("rId_footer");
      expect(header?.height).toBeGreaterThan(0);
      expect(footer?.height).toBeGreaterThan(0);
      expect(layout.pages.length).toBeGreaterThan(2);
      for (const page of layout.pages) {
        // Half an inch: the distance both stories state from the sheet's edge.
        const headerBottom = 48 + (header?.height ?? 0);
        const footerTop = page.size.h - 48 - (footer?.height ?? 0);
        for (const fragment of page.fragments) {
          expect(fragment.y).toBeGreaterThanOrEqual(
            Math.max(96, headerBottom) - 0.01,
          );
          expect(bottom(fragment)).toBeLessThanOrEqual(
            Math.min(page.size.h - 96, footerTop) + 0.01,
          );
        }
      }
    },
  );

  test("the body makes room for a header its fields make taller", async () => {
    const heading = paragraph(WORDS, '<w:pStyle w:val="Heading1"/>');
    const runningTitle =
      '<w:fldSimple w:instr=" STYLEREF &quot;heading 1&quot; "><w:r><w:t>Title</w:t></w:r></w:fldSimple>' +
      '<w:r><w:t xml:space="preserve"> </w:t></w:r>';
    const story: Story = {
      kind: "header",
      lines: 1,
      content: `<w:p>${runningTitle.repeat(6)}</w:p>`,
    };
    const { layout, furniture } = await layOut(
      heading + paragraphs(90) + section(PORTRAIT, reference(story)),
      [story],
    );
    const header = furniture.headerContentByRId?.get("rId_header");
    const headerBottom = 48 + (header?.height ?? 0);
    expect(headerBottom).toBeGreaterThan(96);
    for (const page of layout.pages) {
      for (const fragment of page.fragments) {
        expect(fragment.y).toBeGreaterThanOrEqual(headerBottom - 0.01);
      }
    }
  });

  test("lays out each section at its own width", async () => {
    const long = WORDS.repeat(12);
    const { layout } = await layOut(
      `${paragraph(long)}${table("Narrow")}` +
        `<w:p><w:pPr>${section(PORTRAIT)}</w:pPr></w:p>` +
        `${paragraph(long)}${table("Wide", "", 12_960)}${section(LANDSCAPE)}`,
    );
    const widest = (page: Page | undefined) =>
      Math.max(...(page?.fragments ?? []).map(({ width }) => width));
    const [portrait, landscape] = layout.pages;
    expect(layout.pages).toHaveLength(2);
    expect(widest(portrait)).toBeCloseTo(624, 0);
    expect(widest(landscape)).toBeCloseTo(864, 0);
    for (const page of layout.pages) {
      for (const fragment of page.fragments) {
        expect(right(fragment)).toBeLessThanOrEqual(page.size.w - 96 + 0.01);
      }
    }
    // The same text needs fewer lines where the sheet is wider.
    expect(landscape?.fragments[0]?.height).toBeLessThan(
      portrait?.fragments[0]?.height ?? 0,
    );
  });

  test("flows the only section through its columns", async () => {
    const { layout } = await layOut(
      paragraphs(160) +
        section(PORTRAIT, "", '<w:cols w:num="2" w:space="720"/>'),
    );
    const lefts = new Set(
      layout.pages.flatMap(({ fragments }) =>
        fragments.map(({ x }) => Math.round(x)),
      ),
    );
    expect(lefts.size).toBe(2);
  });

  // The anchor at every line of three pages: above, beside and below the held
  // table, on the first page and on pages the text overflowed onto.
  test.each(Array.from({ length: 90 }, (_, index) => index))(
    "nothing after its anchor covers a table held to the page, %i paragraphs in",
    async (before) => {
      const held = table(
        "Held",
        '<w:tblpPr w:leftFromText="141" w:rightFromText="141" w:vertAnchor="page" w:horzAnchor="margin" w:tblpY="3046"/>',
      );
      const { layout, blockLookup } = await layOut(
        paragraphs(before) +
          held +
          paragraph("After.") +
          table("In the flow") +
          paragraphs(4) +
          section(PORTRAIT),
      );
      const page = layout.pages.find(({ fragments }) =>
        fragments.some(isFloating),
      );
      const fragments = page?.fragments ?? [];
      const at = fragments.findIndex(isFloating);
      const box = fragments[at];
      if (box === undefined) panic("the held table was not laid out");
      expect(box.y).toBeCloseTo(3046 / 15, 1);
      const covering = fragments
        .slice(at + 1)
        .flatMap((fragment) => drawnBands(fragment, blockLookup))
        .filter((band) => band.top < bottom(box) && band.bottom > box.y);
      expect(covering).toEqual([]);
      // Clearing the table never costs more than the room down to its bottom.
      const reached = fragments[at - 1];
      const flowFrom = Math.max(
        reached === undefined ? 96 : bottom(reached),
        bottom(box),
      );
      const followers = fragments.length - at - 1;
      const roomFor = Math.floor(
        (page === undefined ? 0 : page.size.h - 96 - flowFrom) / 40,
      );
      expect(followers).toBeGreaterThanOrEqual(Math.min(6, roomFor));
    },
  );
});
