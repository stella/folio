import { describe, expect, test } from "bun:test";

import type {
  HeaderFooterContent,
  PageMargins,
} from "../../layout-engine/types";
import { bodyMarginsClearHeaderFooter } from "./headerFooterBodyClearance";

const PAGE_HEIGHT = 1000;
const ONE_POINT = 96 / 72;
const MARGINS: PageMargins = {
  top: 96,
  right: 96,
  bottom: 96,
  left: 96,
  header: 48,
  footer: 48,
};

const story = (height: number): HeaderFooterContent => ({
  fieldValues: new Map(),
  blocks: [],
  measures: [],
  height,
});

const clear = (
  headerHeight: number | undefined,
  footerHeight: number | undefined,
  margins = MARGINS,
) => {
  const { top, bottom } = bodyMarginsClearHeaderFooter({
    authoredMargins: margins,
    pageHeight: PAGE_HEIGHT,
    preparedHeader:
      headerHeight === undefined ? undefined : story(headerHeight),
    preparedFooter:
      footerHeight === undefined ? undefined : story(footerHeight),
  });
  return { top, bottom };
};

describe("bodyMarginsClearHeaderFooter", () => {
  test("pushes the body by the full header and footer", () => {
    expect(clear(100, 50)).toEqual({ top: 148, bottom: 98 });
  });

  test("keeps the authored margins under short stories", () => {
    expect(clear(20, 20)).toEqual({ top: 96, bottom: 96 });
    expect(clear(undefined, undefined)).toEqual({ top: 96, bottom: 96 });
  });

  test("stops the header one point above the bottom margin", () => {
    expect(clear(900, 50)).toEqual({
      top: PAGE_HEIGHT - 96 - ONE_POINT,
      bottom: 96,
    });
  });

  test("stops the footer one point below the body top", () => {
    const { top, bottom } = clear(500, 500);

    expect(top).toBe(548);
    expect(bottom).toBeCloseTo(PAGE_HEIGHT - 548 - ONE_POINT, 9);
  });

  test("leaves margins taller than the page as authored", () => {
    expect(clear(100, 100, { ...MARGINS, top: 600, bottom: 600 })).toEqual({
      top: 600,
      bottom: 600,
    });
  });

  test("reads a negative margin as an exact inset", () => {
    expect(clear(900, 900, { ...MARGINS, top: -50, bottom: -60 })).toEqual({
      top: 50,
      bottom: 60,
    });
  });
});
