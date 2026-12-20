import type { Page } from "../layout-engine/types";
import { PAGE_CLASS_NAMES, renderAllPagesNow } from "./renderPage";

/** Capture all pages, including off-screen shells, at their committed paper sizes. */
export function snapshotPrintPages(
  pages: HTMLElement,
  layout: readonly Pick<Page, "size">[],
) {
  if (!layout.length) return null;
  renderAllPagesNow(pages);
  const clone = pages.cloneNode(true);
  if (!(clone instanceof HTMLElement)) return null;
  // Zoom belongs to the viewport. The print surface uses authored dimensions.
  clone.style.transform = "none";
  clone.style.transition = "none";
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
    if (!Number.isFinite(w) || !Number.isFinite(h) || w <= 0 || h <= 0)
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

/** The print tree is detached from live edits and never includes the host UI. */
export async function printDocumentPages(
  pages: HTMLElement,
  layout: readonly Pick<Page, "size">[],
): Promise<boolean> {
  const snapshot = snapshotPrintPages(pages, layout);
  if (!snapshot) return false;
  const owner = pages.ownerDocument;
  const frame = owner.createElement("iframe");
  frame.setAttribute("aria-hidden", "true");
  frame.style.cssText =
    "position:fixed;width:0;height:0;border:0;opacity:0;pointer-events:none";
  owner.body.append(frame);
  const target = frame.contentDocument;
  const view = frame.contentWindow;
  if (!target || !view) {
    frame.remove();
    return false;
  }
  let printed = false;
  const cleanup = () => {
    clearTimeout(deadline);
    frame.remove();
  };
  const deadline = setTimeout(cleanup, 5 * 60 * 1000);
  try {
    // CSS-connected faces follow their stylesheets. FontFaceSet.add rejects
    // those faces, but programmatically registered faces need both sets.
    for (const face of owner.fonts) {
      try {
        target.fonts.add(face);
      } catch (error) {
        if (!(
          typeof error === "object" &&
          error !== null &&
          "name" in error &&
          error.name === "InvalidModificationError"
        ))
          throw error;
      }
    }
    const styles = Array.from(
      owner.querySelectorAll<HTMLStyleElement | HTMLLinkElement>(
        'style, link[rel="stylesheet"]',
      ),
      (node) => {
        if (
          node.disabled ||
          node.sheet?.disabled ||
          node.hasAttribute("disabled")
        )
          return Promise.resolve(true);
        const copy = target.importNode(node, true);
        if (node.tagName !== "LINK") {
          target.head.append(copy);
          return Promise.resolve(true);
        }
        return new Promise<boolean>((resolve) => {
          copy.addEventListener("load", () => resolve(true), { once: true });
          copy.addEventListener("error", () => resolve(false), { once: true });
          target.head.append(copy);
        });
      },
    );
    const style = target.createElement("style");
    style.textContent = `
      @page { margin: 0; }
      ${snapshot.css}
      html, body {
        margin: 0;
        background: white;
      }
      * {
        -webkit-print-color-adjust: exact;
        print-color-adjust: exact;
      }
      .paged-editor__pages {
        display: block !important;
        margin: 0 auto !important;
        background: white !important;
      }
      .layout-page {
        break-after: page;
        page-break-after: always;
        border: 0 !important;
        box-shadow: none !important;
        margin: 0 auto !important;
        outline: 0 !important;
      }
      .layout-page:last-child {
        break-after: auto;
        page-break-after: auto;
      }
    `;
    target.head.append(style);
    target.body.append(target.importNode(snapshot.pages, true));
    const ready = async () => {
      if (!(await Promise.all(styles)).every(Boolean)) return false;
      // Resolve styles before asking which fonts this document needs.
      target.body.getBoundingClientRect();
      const [images] = await Promise.all([
        printImagesReady(target),
        target.fonts.ready,
      ]);
      return images;
    };
    let timer: ReturnType<typeof setTimeout> | undefined;
    try {
      if (
        !(await Promise.race([
          ready(),
          new Promise<boolean>((resolve) => {
            timer = setTimeout(() => resolve(false), 15000);
          }),
        ])) ||
        !frame.isConnected
      )
        return false;
    } finally {
      clearTimeout(timer);
    }
    view.addEventListener("afterprint", cleanup, { once: true });
    view.focus();
    view.print();
    printed = true;
    return true;
  } finally {
    if (!printed) cleanup();
  }
}
