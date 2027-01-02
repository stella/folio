import type { Locator, Page } from "@playwright/test";

/** A dark vertical line: its left edge and its ends, in pixels of the page. */
export type MarginLine = { left: number; top: number; bottom: number };

type PageMargin = {
  /** Lines drawn between the edge of the sheet and its text. */
  lines: MarginLine[];
  /** Changed paragraphs beside them, joined where they overlap in height. */
  changed: { top: number; bottom: number }[];
  /** Where the text area begins. */
  textLeft: number;
};

const DARK = 110;

/**
 * Read the left margin of a painted page from its picture, so a line counts
 * only when it is there to be seen, whatever draws it and whatever cuts it.
 */
export const readPageMargin = async (
  page: Page,
  sheet: Locator,
): Promise<PageMargin> => {
  const onPaper = await sheet.evaluate(
    (element) => element.ownerDocument.defaultView?.frameElement !== null,
  );
  await page.emulateMedia({ media: onPaper ? "print" : "screen" });
  const layout = await sheet.evaluate((element) => {
    const origin = element.getBoundingClientRect();
    const content = element
      .querySelector(".layout-page-content")
      ?.getBoundingClientRect();
    const spans = [
      ...element.querySelectorAll<HTMLElement>('[data-tracked-changes="true"]'),
    ]
      .map((paragraph) => {
        let { top, bottom } = paragraph.getBoundingClientRect();
        // A cell paints the space before a paragraph as its padding.
        const { paddingTop } = getComputedStyle(paragraph);
        const scale = (bottom - top) / paragraph.offsetHeight;
        top += Number.parseFloat(paddingTop) * scale;
        // What a split table or note leaves out is not on this page.
        for (
          let holder = paragraph.parentElement;
          holder && holder !== element;
          holder = holder.parentElement
        ) {
          const cuts =
            holder.classList.contains("layout-table") ||
            getComputedStyle(holder).overflowY !== "visible";
          if (!cuts) continue;
          const box = holder.getBoundingClientRect();
          top = Math.max(top, box.top);
          bottom = Math.min(bottom, box.bottom);
        }
        return { top: top - origin.top, bottom: bottom - origin.top };
      })
      .filter(({ top, bottom }) => bottom > top)
      .toSorted((a, b) => a.top - b.top);
    const changed: { top: number; bottom: number }[] = [];
    for (const span of spans) {
      const last = changed.at(-1);
      if (last && span.top <= last.bottom + 0.5) {
        last.bottom = Math.max(last.bottom, span.bottom);
      } else {
        changed.push(span);
      }
    }
    return { changed, textLeft: (content?.left ?? origin.left) - origin.left };
  });
  // Nothing the host lays over the sheet counts as part of it.
  const only = await sheet.evaluateHandle((element) => {
    const style = element.ownerDocument.createElement("style");
    style.textContent =
      // What the sheet itself hides stays hidden.
      "body :not([data-pictured], [data-pictured] *) { visibility: hidden !important } [data-pictured] { visibility: visible !important }";
    element.ownerDocument.head.append(style);
    if (element instanceof HTMLElement) element.dataset["pictured"] = "true";
    return style;
  });
  const picture = (await sheet.screenshot({ scale: "css" })).toString("base64");
  await only.evaluate((style) => style.remove());
  await sheet.evaluate((element) => element.removeAttribute("data-pictured"));
  await page.emulateMedia({ media: null });
  const lines = await page.evaluate(
    async ({ dark, source, textLeft }) => {
      const bitmap = await createImageBitmap(
        await (await fetch(`data:image/png;base64,${source}`)).blob(),
      );
      const canvas = new OffscreenCanvas(bitmap.width, bitmap.height);
      const context = canvas.getContext("2d");
      if (!context) return [];
      context.drawImage(bitmap, 0, 0);
      const width = Math.max(1, Math.floor(textLeft));
      const { data } = context.getImageData(0, 0, width, bitmap.height);
      const darkAt = (x: number, y: number) =>
        (data[(y * width + x) * 4] ?? 255) < dark;
      const found: { left: number; top: number; bottom: number }[] = [];
      const isKnown = (x: number, start: number) =>
        found.some(
          ({ left, top }) => x - left <= 3 && Math.abs(top - start) <= 2,
        );
      for (let x = 0; x < width; x += 1) {
        let start = -1;
        for (let y = 0; y <= bitmap.height; y += 1) {
          const on = y < bitmap.height && darkAt(x, y);
          if (on && start < 0) start = y;
          if (on || start < 0) continue;
          if (y - start > 6 && !isKnown(x, start))
            found.push({ left: x, top: start, bottom: y });
          start = -1;
        }
      }
      const joined: typeof found = [];
      for (const line of found.toSorted(
        (a, b) => a.top - b.top || a.left - b.left,
      )) {
        const last = joined.at(-1);
        // Lines that meet inside a pixel leave it half dark.
        if (last && last.left === line.left && line.top - last.bottom <= 1)
          last.bottom = line.bottom;
        else joined.push(line);
      }
      return joined;
    },
    { dark: DARK, source: picture, textLeft: layout.textLeft },
  );
  return { lines, ...layout };
};

/** Keep the print frame and show it instead of the browser's own dialog. */
export const holdPrintFrame = async (page: Page): Promise<void> => {
  await page.addInitScript(() => {
    globalThis.print = () => {
      const frame = globalThis.frameElement;
      if (
        !(
          frame instanceof
          (globalThis.parent as Window & typeof globalThis).HTMLIFrameElement
        )
      )
        return;
      frame.style.cssText =
        "position:fixed;inset:0;width:100vw;height:100vh;border:0;background:white;z-index:2147483647";
      frame.dataset["printed"] = "true";
      globalThis.dispatchEvent(new Event("beforeprint"));
    };
  });
};
