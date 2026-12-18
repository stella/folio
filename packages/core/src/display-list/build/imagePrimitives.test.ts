/**
 * The image table's contract is that an unusable source becomes a reported
 * failure, never an exception: a builder that throws paints no page at all.
 */

import { describe, expect, test } from "bun:test";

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

  test("the placeholder of an undrawable picture is reported, not drawn", () => {
    const src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(PICTURE_PLACEHOLDER_SVG)}`;
    const images = new ImageTable();

    expect(images.intern(src)).toBeUndefined();
    expect(images.failureFor(src)).toContain("cannot be drawn");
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
