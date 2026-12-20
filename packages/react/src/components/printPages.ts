import type { Page } from "@stll/folio-core/layout-engine/types";
import {
  PAGE_CLASS_NAMES,
  renderAllPagesNow,
} from "@stll/folio-core/layout-painter/renderPage";

/** Capture all pages, including off-screen shells, at their committed paper sizes. */
export function snapshotPrintPages(
  pages: HTMLElement,
  layout: readonly Pick<Page, "size">[],
) {
  if (!layout.length) return null;
  renderAllPagesNow(pages);
  const clone = pages.cloneNode(true);
  if (!(clone instanceof HTMLElement)) return null;
  for (const overlay of clone.querySelectorAll(
    ".selection-overlay, .layout-selection-overlay, .image-selection-overlay, .layout-page-margin-guide",
  ))
    overlay.remove();
  for (const image of clone.querySelectorAll("img")) image.loading = "eager";
  const sheets = clone.querySelectorAll<HTMLElement>(
    `:scope > .${PAGE_CLASS_NAMES.page}`,
  );
  if (sheets.length !== layout.length) return null;
  const rules = new Map<string, string>();
  for (const [
    index,
    {
      size: { w, h },
    },
  ] of layout.entries()) {
    const sheet = sheets.item(index);
    if (
      !sheet ||
      !Number.isFinite(w) ||
      !Number.isFinite(h) ||
      w <= 0 ||
      h <= 0
    )
      return null;
    const size = `${w}px ${h}px`;
    const name = rules.get(size) ?? `folio-sheet-${rules.size}`;
    rules.set(size, name);
    sheet.style.setProperty("page", name);
  }
  const css = Array.from(
    rules,
    ([size, name]) => `@page ${name} { margin: 0; size: ${size}; }`,
  ).join("\n");
  return { pages: clone, css };
}

/** Do not open a print dialog with silently missing images. */
export async function printImagesReady(doc: Document) {
  const images = Array.from(doc.querySelectorAll("img"));
  if (images.length === 0) return true;
  let timeout: ReturnType<typeof setTimeout> | undefined;
  try {
    return await Promise.race([
      Promise.all(
        images.map(async (image) => {
          if (typeof image.decode === "function") await image.decode();
          return image.complete && image.naturalWidth > 0;
        }),
      ).then((results) => results.every(Boolean)),
      new Promise<boolean>((resolve) => {
        timeout = setTimeout(() => resolve(false), 15000);
      }),
    ]);
  } catch {
    return false;
  } finally {
    clearTimeout(timeout);
  }
}
