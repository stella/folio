import { describe, expect, test } from "bun:test";

import { makeJpegHeader, makePng } from "./__tests__/images";
import { EMU_PER_CM, EMU_PER_TWIP, fitImage, imageMediaOf } from "./fill-image";

/** A4 with 2.5 cm margins, in twentieths of a point. */
const TEXT_WIDTH = 9071;
const TEXT_HEIGHT = 13_946;

const mediaOf = (bytes: Uint8Array) => {
  const media = imageMediaOf(bytes);
  if (typeof media === "string") throw new Error(media);
  return media;
};

describe("imageMediaOf", () => {
  test("reads a PNG's size and its pHYs resolution, else 96 dpi", () => {
    expect(mediaOf(makePng({ width: 30, height: 20, dpi: 144 }))).toMatchObject(
      { format: "png", widthPx: 30, heightPx: 20 },
    );
    const scaled = mediaOf(makePng({ width: 3, height: 2, dpi: 144 }));
    expect(scaled.dpiX).toBeCloseTo(144, 0);
    expect(mediaOf(makePng({ width: 3, height: 2 }))).toMatchObject({
      dpiX: 96,
      dpiY: 96,
    });
  });

  test("reads a JPEG's frame size and JFIF density", () => {
    expect(
      mediaOf(makeJpegHeader({ width: 640, height: 480, dpi: 300 })),
    ).toMatchObject({
      format: "jpeg",
      widthPx: 640,
      heightPx: 480,
      dpiX: 300,
      dpiY: 300,
    });
  });

  test("refuses what is not a PNG or JPEG", () => {
    expect(imageMediaOf(new TextEncoder().encode("GIF89a..."))).toBe(
      "it is not a PNG or JPEG image",
    );
    expect(typeof imageMediaOf(new Uint8Array([0x89, 0x50]))).toBe("string");
  });
});

describe("fitImage", () => {
  test("keeps a small image at its natural size", () => {
    const size = fitImage({
      media: mediaOf(makePng({ width: 96, height: 48 })),
      textWidth: TEXT_WIDTH,
      textHeight: TEXT_HEIGHT,
    });
    // One inch by half an inch.
    expect(size).toEqual({ cx: 914_400, cy: 457_200, shrunk: false });
  });

  test("shrinks a wide image to the text width, keeping its aspect ratio", () => {
    const size = fitImage({
      media: mediaOf(makePng({ width: 2400, height: 600 })),
      textWidth: TEXT_WIDTH,
      textHeight: TEXT_HEIGHT,
    });
    expect(size.cx).toBe(TEXT_WIDTH * EMU_PER_TWIP);
    expect(size.cy / size.cx).toBeCloseTo(0.25, 4);
  });

  test("shrinks a tall screenshot to fit the text height too", () => {
    // 2000 x 3100 px at 2x scale (192 dpi): 26.5 cm by 41 cm.
    const size = fitImage({
      media: mediaOf(makePng({ width: 2000, height: 3100, dpi: 192 })),
      textWidth: TEXT_WIDTH,
      textHeight: TEXT_HEIGHT,
    });
    expect(size.cy).toBeLessThan(TEXT_HEIGHT * EMU_PER_TWIP);
    expect(size.cx).toBeLessThan(TEXT_WIDTH * EMU_PER_TWIP);
    expect(size.cy / size.cx).toBeCloseTo(3100 / 2000, 3);
  });

  test("takes a requested width, shrunk only to fit the page", () => {
    const media = mediaOf(makePng({ width: 100, height: 50 }));
    expect(
      fitImage({
        media,
        widthCm: 8,
        textWidth: TEXT_WIDTH,
        textHeight: TEXT_HEIGHT,
      }),
    ).toEqual({ cx: 8 * EMU_PER_CM, cy: 4 * EMU_PER_CM, shrunk: false });
    const wide = fitImage({
      media,
      widthCm: 30,
      textWidth: TEXT_WIDTH,
      textHeight: TEXT_HEIGHT,
    });
    expect(wide).toMatchObject({ cx: TEXT_WIDTH * EMU_PER_TWIP, shrunk: true });
  });
});
