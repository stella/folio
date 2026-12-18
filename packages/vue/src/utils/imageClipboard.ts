/**
 * Image clipboard + replace helpers. Pure DOM/PM operations — every
 * function takes the view as a parameter so they're testable and don't
 * close over Vue refs.
 *
 * `copyImageToClipboard` emits both `text/html` (so a subsequent paste
 * re-creates a PM image node via `pasteFromClipboard`) and a `text/plain`
 * fallback. `pasteFromClipboard` walks the clipboard items looking for
 * an image blob first, then an HTML payload carrying our custom data
 * attributes, then plain text.
 *
 * Vue port of the upstream docx-editor util. The body view dispatches to the
 * canonical session, which applies its editing mode to the paste.
 */
import type { EditorView } from "prosemirror-view";

import { replaceImageFromFile } from "@stll/folio-core/prosemirror/commands/image";
import { editableImageAt } from "@stll/folio-core/prosemirror/imageCommit";
import { encodeUtf8, readBlobText } from "@stll/folio-core/utils/textEncoding";

export function copyImageToClipboard(view: EditorView, pmPos: number): void {
  const node = view.state.doc.nodeAt(pmPos);
  if (!node || node.type.name !== "image") return;

  const src = node.attrs["src"];
  if (typeof src !== "string") return;

  const width = String(node.attrs["width"] ?? "");
  const height = String(node.attrs["height"] ?? "");
  const wrapType = String(node.attrs["wrapType"] ?? "");
  const displayMode = String(node.attrs["displayMode"] ?? "");
  const rId = String(node.attrs["rId"] ?? "");
  const imgHtml = `<img src="${src}" data-pm-image="true" data-width="${width}" data-height="${height}" data-wrap-type="${wrapType}" data-display-mode="${displayMode}" data-rid="${rId}" />`;

  const clipboardItem = new ClipboardItem({
    "text/html": new Blob([encodeUtf8(imgHtml)], { type: "text/html" }),
    "text/plain": new Blob([encodeUtf8("[image]")], { type: "text/plain" }),
  });
  navigator.clipboard.write([clipboardItem]).catch(() => {
    // Fallback: at least copy as HTML
    const ta = document.createElement("textarea");
    ta.value = imgHtml;
    document.body.appendChild(ta);
    ta.select();
    document.execCommand("copy");
    document.body.removeChild(ta);
  });
}

export function blobToDataUrl(blob: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === "string") resolve(reader.result);
      else reject(new Error("Failed to read blob as data URL"));
    };
    reader.onerror = () =>
      reject(reader.error ?? new Error("Failed to read blob"));
    reader.readAsDataURL(blob);
  });
}

export function loadImageDimensions(
  src: string,
): Promise<{ width: number; height: number }> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () =>
      resolve({ width: img.naturalWidth, height: img.naturalHeight });
    img.onerror = () => resolve({ width: 200, height: 200 });
    img.src = src;
  });
}

function insertPastedImage(
  view: EditorView,
  src: string,
  width: number,
  height: number,
): void {
  const imageType = view.state.schema.nodes["image"];
  if (!imageType) return;
  const imageNode = imageType.create({
    src,
    width,
    height,
    rId: `rId_img_${Date.now()}`,
    wrapType: "inline",
    displayMode: "inline",
  });
  const tr = view.state.tr.replaceSelectionWith(imageNode);
  view.dispatch(tr);
}

export async function pasteFromClipboard(view: EditorView): Promise<void> {
  try {
    const items = await navigator.clipboard.read();
    for (const item of items) {
      const imageType = item.types.find((t) => t.startsWith("image/"));
      if (imageType) {
        const blob = await item.getType(imageType);
        const dataUrl = await blobToDataUrl(blob);
        const dims = await loadImageDimensions(dataUrl);
        const maxW = 612;
        let w = dims.width;
        let h = dims.height;
        if (w > maxW) {
          h = Math.round(h * (maxW / w));
          w = maxW;
        }
        insertPastedImage(view, dataUrl, w, h);
        return;
      }

      if (item.types.includes("text/html")) {
        const htmlBlob = await item.getType("text/html");
        const html = await readBlobText(htmlBlob);
        const match = /<img[^>]+src="(?<src>[^"]+)"[^>]*>/iu.exec(html);
        const src = match?.groups?.["src"];
        if (src) {
          const widthMatch = /data-width="(?<w>\d+)"/u.exec(html)?.groups?.[
            "w"
          ];
          const heightMatch = /data-height="(?<h>\d+)"/u.exec(html)?.groups?.[
            "h"
          ];
          const w = widthMatch ? Number(widthMatch) : 200;
          const h = heightMatch ? Number(heightMatch) : 200;
          insertPastedImage(view, src, w || 200, h || 200);
          return;
        }
      }

      if (item.types.includes("text/plain")) {
        const textBlob = await item.getType("text/plain");
        const text = await readBlobText(textBlob);
        if (text && text !== "[image]") {
          const { from } = view.state.selection;
          view.dispatch(view.state.tr.insertText(text, from));
        }
        return;
      }
    }
  } catch {
    // Fallback for browsers without the async clipboard read API.
    const text = await navigator.clipboard?.readText();
    if (text) {
      const { from } = view.state.selection;
      view.dispatch(view.state.tr.insertText(text, from));
    }
  }
}

export function triggerReplaceImage(
  view: EditorView,
  pmPos: number,
  onError: (error: Error) => void,
): void {
  // The core replacement refuses this image too; asking first offers no file
  // picker for an edit that cannot apply.
  if (!editableImageAt(view, pmPos)) return;

  const input = document.createElement("input");
  input.type = "file";
  input.accept = "image/*";
  input.onchange = () => {
    const file = input.files?.[0];
    if (!file) return;
    void replaceImageFromFile(view, pmPos, file).then((replaced) =>
      replaced.tapError(onError),
    );
  };
  input.click();
}
