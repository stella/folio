import { expect, test } from "bun:test";

import { renderPages } from "@stll/folio-core/layout-painter/renderPage";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { printImagesReady, snapshotPrintPages } from "./printPages";

test("the print clone contains every virtual page and distinct portrait and landscape paper sizes", () => {
  const release = acquireHarnessDom();
  try {
    const root = document.createElement("div");
    const pages = Array.from({ length: 16 }, (_, i) => ({
      number: i + 1,
      logicalNumber: i + 1,
      fragments: [],
      size: i === 15 ? { w: 1056, h: 816 } : { w: 816, h: 1056 },
      margins: { top: 0, bottom: 0, left: 0, right: 0 },
    }));
    renderPages(pages, root);
    expect(root.querySelectorAll(".layout-page-content").length).toBeLessThan(
      16,
    );
    const image = document.createElement("img");
    image.loading = "lazy";
    root.querySelector(".layout-page")?.append(image);
    const snapshot = snapshotPrintPages(root, pages);
    expect(
      snapshot?.pages.querySelectorAll(".layout-page-content").length,
    ).toBe(16);
    expect(snapshot?.css).toContain("size: 816px 1056px");
    expect(snapshot?.css).toContain("size: 1056px 816px");
    expect(snapshot?.pages.querySelector("img")?.loading).toBe("eager");
    expect(image.loading).toBe("lazy");
    expect(snapshotPrintPages(root, pages.slice(1))).toBeNull();
  } finally {
    release();
  }
});

test("print waits for image decoding and refuses incomplete or failed images", async () => {
  const release = acquireHarnessDom();
  try {
    const image = document.createElement("img");
    document.body.append(image);
    let decoded = 0;
    Object.defineProperties(image, {
      naturalWidth: { value: 42 },
      complete: { value: true },
      decode: {
        configurable: true,
        value: async () => {
          decoded++;
        },
      },
    });
    expect(await printImagesReady(document)).toBe(true);
    expect(decoded).toBe(1);
    Object.defineProperty(image, "decode", {
      value: async () => {
        throw new TypeError("Unreadable image");
      },
    });
    expect(await printImagesReady(document)).toBe(false);
    image.remove();
  } finally {
    release();
  }
});
