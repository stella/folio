import { describe, expect, test } from "bun:test";

import {
  DEFAULT_BODY_MARGIN_PX,
  DEFAULT_HEADER_FOOTER_DISTANCE_PX,
  DEFAULT_PAGE_WIDTH_PX,
  getMargins,
  getPageNumbering,
  getPageSize,
  twipsToPixels,
  twipsToPxOr,
  withGutter,
} from "./sectionGeometry";

describe("paged editor section geometry", () => {
  test("honors explicit zero body and header/footer margins", () => {
    const margins = getMargins(
      {
        marginTop: 0,
        marginRight: 0,
        marginBottom: 0,
        marginLeft: 0,
        headerDistance: 0,
        footerDistance: 0,
      },
      undefined,
    );

    expect(margins).toEqual({
      top: 0,
      right: 0,
      bottom: 0,
      left: 0,
      header: 0,
      footer: 0,
    });
  });

  test("widens a negative top margin by a top gutter and ignores a negative gutter", () => {
    const margins = { top: -96, left: 96, right: 96 };

    expect(
      withGutter(margins, { gutter: 720 }, { gutterAtTop: true }).top,
    ).toBe(-144);
    expect(withGutter(margins, { gutter: -720 }, undefined)).toBe(margins);
  });

  test("defaults section offsets only when they are absent", () => {
    const margins = getMargins(null, undefined);

    expect(margins.top).toBe(DEFAULT_BODY_MARGIN_PX);
    expect(margins.header).toBe(DEFAULT_HEADER_FOOTER_DISTANCE_PX);
  });

  test("keeps page size defensive: zero size falls back to Letter", () => {
    expect(getPageSize({ pageWidth: 0, pageHeight: 0 }).w).toBe(
      DEFAULT_PAGE_WIDTH_PX,
    );
  });

  test("twipsToPxOr distinguishes explicit zero from absent offsets", () => {
    expect(twipsToPxOr(0, 96)).toBe(0);
    expect(twipsToPxOr(1440, 96)).toBe(96);
    expect(twipsToPxOr(undefined, 96)).toBe(96);
  });

  test("preserves fractional units across page and margin geometry", () => {
    const page = getPageSize({ pageWidth: 1001, pageHeight: 2002 });
    const margins = getMargins(
      { marginLeft: 101, marginRight: 202 },
      undefined,
    );

    expect(page.w).toBe(twipsToPixels(1001));
    expect(margins.left).toBe(twipsToPixels(101));
    expect(page.w - margins.left - margins.right).toBeCloseTo(
      twipsToPixels(698),
      10,
    );
  });

  test("normalizes omitted starts as continuation and authored starts as restarts", () => {
    expect(getPageNumbering(undefined)).toEqual({ type: "continue" });
    expect(
      getPageNumbering({ pageNumbering: { format: "lowerRoman" } }),
    ).toEqual({
      type: "continue",
      format: "lowerRoman",
    });
    expect(getPageNumbering({ pageNumbering: { start: 13 } })).toEqual({
      type: "restart",
      start: 13,
    });
  });
});
