/**
 * The image table's contract is that an unusable source becomes a reported
 * failure, never an exception: a builder that throws paints no page at all.
 */

import { describe, expect, test } from "bun:test";

import { bytesToDataUrl } from "../../utils/base64";
import { encodeUtf8 } from "../../utils/textEncoding";
import { PICTURE_PLACEHOLDER_SVG } from "../../utils/unpaintableImages";
import { ImageTable } from "./imagePrimitives";

const MALFORMED_BASE64_URL = "data:image/png;base64,!!!not-base64!!!";

describe("ImageTable.intern", () => {
  test("a malformed base64 payload is reported, not thrown", () => {
    // Pins that the payload really is the hazardous class: `atob` rejects it,
    // so this exercises the decode failure rather than an empty result.
    expect(() => atob("!!!not-base64!!!")).toThrow();

    const images = new ImageTable();
    expect(images.intern(MALFORMED_BASE64_URL)).toBeUndefined();
    expect(images.failureFor(MALFORMED_BASE64_URL)).toContain("base64");
    expect(images.snapshot()).toHaveLength(0);
  });

  test("the failure is cached, so a repeated source stays a reported failure", () => {
    const images = new ImageTable();
    images.intern(MALFORMED_BASE64_URL);
    expect(images.intern(MALFORMED_BASE64_URL)).toBeUndefined();
  });

  test("a percent-encoded group SVG preview interns with its explicit geometry", () => {
    const svg =
      'data:image/svg+xml;charset=utf-8,%3Csvg xmlns="http://www.w3.org/2000/svg" data-folio-preview="wpGroup" width="96" height="48"%3E%3Crect width="96" height="48"/%3E%3C/svg%3E';
    const images = new ImageTable();

    expect(images.intern(svg)).toBe(0);
    expect(images.snapshot().at(0)).toMatchObject({
      format: "svg",
      pixelWidth: 96,
      pixelHeight: 48,
    });
  });

  test.each([
    `data:image/svg+xml;charset=utf-8,${encodeURIComponent(PICTURE_PLACEHOLDER_SVG)}`,
    bytesToDataUrl(encodeUtf8(PICTURE_PLACEHOLDER_SVG), "image/svg+xml"),
  ])(
    "the placeholder of an undrawable picture is reported, not drawn",
    (src) => {
      const images = new ImageTable();

      expect(images.intern(src)).toBeUndefined();
      expect(images.failureFor(src)).toContain("cannot be drawn");
    },
  );

  test("a converted metafile's SVG takes its size from its view box", () => {
    const svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 96 48"/>';
    const images = new ImageTable();

    expect(
      images.intern(bytesToDataUrl(encodeUtf8(svg), "image/svg+xml")),
    ).toBe(0);
    expect(images.snapshot().at(0)).toMatchObject({
      format: "svg",
      pixelWidth: 96,
      pixelHeight: 48,
    });
  });

  test.each([
    `<svg viewBox='0 0 96 48'/>`,
    '<svg viewBox = "0 0 96 48"/>',
    `<svg width='96px' height = '48'/>`,
    `<svg data-label=' width="999" height="999"' width="96" height="48"/>`,
  ])("the size of %s is read however its attributes are quoted", (svg) => {
    const images = new ImageTable();
    images.intern(bytesToDataUrl(encodeUtf8(svg), "image/svg+xml"));

    expect(images.snapshot().at(0)).toMatchObject({
      pixelWidth: 96,
      pixelHeight: 48,
    });
  });

  test("a BMP with the oldest header keeps its size", () => {
    // `BITMAPCOREHEADER`: 16-bit width and height where later headers keep 32.
    const bytes = new Uint8Array(14 + 12 + 100 * 50 * 3);
    const view = new DataView(bytes.buffer);
    bytes.set([0x42, 0x4d]);
    view.setUint32(2, bytes.length, true);
    view.setUint32(10, 26, true);
    view.setUint32(14, 12, true);
    view.setUint16(18, 100, true);
    view.setUint16(20, 50, true);
    view.setUint16(22, 1, true);
    view.setUint16(24, 24, true);
    const images = new ImageTable();
    images.intern(bytesToDataUrl(bytes, "image/bmp"));

    expect(images.snapshot().at(0)).toMatchObject({
      format: "bmp",
      pixelWidth: 100,
      pixelHeight: 50,
    });
  });

  test("an SVG's size is its own root's, whatever a comment says", () => {
    const svg = `<?xml version="1.0"?><!-- <svg width="999" height="999"> --><svg width="20" height="10"/>`;
    const images = new ImageTable();
    images.intern(bytesToDataUrl(encodeUtf8(svg), "image/svg+xml"));

    expect(images.snapshot().at(0)).toMatchObject({
      pixelWidth: 20,
      pixelHeight: 10,
    });
  });

  test.each(["\uFEFF", " ", "<!---->", "<?a?>", "<!DOCTYPE svg>"])(
    "a long prolog of %j without a root fails without a search",
    (part) => {
      const svg = `${part.repeat(5000)}<not-svg width="5" height="5"/>`;
      const src = bytesToDataUrl(encodeUtf8(svg), "image/svg+xml");
      const images = new ImageTable();

      expect(images.intern(src)).toBeUndefined();
      expect(images.failureFor(src)).toContain("size");
    },
  );

  test("an SVG without a size is a reported failure", () => {
    const src = "data:image/svg+xml;charset=utf-8,%3Csvg/%3E";
    const images = new ImageTable();

    expect(images.intern(src)).toBeUndefined();
    expect(images.failureFor(src)).toContain("size");
  });

  test("a well-formed PNG data: URL interns", () => {
    // 1x1 transparent PNG.
    const png =
      "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
    const images = new ImageTable();
    expect(images.intern(png)).toBe(0);
    expect(images.snapshot().at(0)?.format).toBe("png");
  });
});
