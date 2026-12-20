/**
 * Image clipboard + replace helpers. Pure DOM/PM operations — every
 * function takes the view as a parameter so they're testable and don't
 * close over Vue refs.
 *
 * `copyImageToClipboard` emits both `text/html` (so a subsequent paste
 * re-creates a PM image node via `readClipboardContent`) and a `text/plain`
 * fallback. `readClipboardContent` walks the clipboard items looking for
 * an image blob first, then an HTML payload carrying our custom data
 * attributes, then plain text.
 *
 * Vue port of the upstream docx-editor util. The body view dispatches to the
 * canonical session, which applies its editing mode to the paste.
 */
import { panic } from "better-result";
import type { EditorView } from "prosemirror-view";

import { replaceImageFromFile } from "@stll/folio-core/prosemirror/commands/image";
import {
  dispatchDocumentEdit,
  type DocumentEditOutcome,
  refuseDocumentEdit,
} from "@stll/folio-core/prosemirror/documentEdit";
import {
  editableImageAt,
  refuseLostPicture,
} from "@stll/folio-core/prosemirror/imageCommit";
import { CANONICAL_CONDITION } from "@stll/folio-core/types/canonicalCapabilities";
import { DOCUMENT_EDIT_KIND } from "@stll/folio-core/types/documentEditKind";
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
): DocumentEditOutcome {
  const imageType = view.state.schema.nodes["image"];
  if (!imageType)
    return refuseDocumentEdit(view, DOCUMENT_EDIT_KIND.insertPicture, {
      condition: CANONICAL_CONDITION.invalidRequest,
    });
  const imageNode = imageType.create({
    src,
    width,
    height,
    rId: `rId_img_${Date.now()}`,
    wrapType: "inline",
    displayMode: "inline",
  });
  return dispatchDocumentEdit(
    view,
    view.state.tr.replaceSelectionWith(imageNode),
    DOCUMENT_EDIT_KIND.insertPicture,
  );
}

function insertPastedText(view: EditorView, text: string): DocumentEditOutcome {
  const { from } = view.state.selection;
  return dispatchDocumentEdit(
    view,
    view.state.tr.insertText(text, from),
    DOCUMENT_EDIT_KIND.plainTextPaste,
  );
}

/** What the clipboard holds that a paste can insert. */
export type ClipboardContent =
  | { type: "picture"; src: string; width: number; height: number }
  | { type: "text"; text: string }
  | { type: "empty" };

const EMPTY_CLIPBOARD = { type: "empty" } as const satisfies ClipboardContent;

/**
 * Read the clipboard's picture or text. Rejects when the clipboard cannot be
 * read at all, so the caller can say so.
 */
export async function readClipboardContent(): Promise<ClipboardContent> {
  let items: ClipboardItems;
  try {
    items = await navigator.clipboard.read();
  } catch {
    // Browsers without the async clipboard read API still read text.
    const text = await navigator.clipboard.readText();
    return text ? { type: "text", text } : EMPTY_CLIPBOARD;
  }
  for (const item of items) {
    const imageType = item.types.find((t) => t.startsWith("image/"));
    if (imageType) {
      const blob = await item.getType(imageType);
      const src = await blobToDataUrl(blob);
      const dims = await loadImageDimensions(src);
      const maxW = 612;
      let width = dims.width;
      let height = dims.height;
      if (width > maxW) {
        height = Math.round(height * (maxW / width));
        width = maxW;
      }
      return { type: "picture", src, width, height };
    }

    if (item.types.includes("text/html")) {
      const htmlBlob = await item.getType("text/html");
      const html = await readBlobText(htmlBlob);
      const match = /<img[^>]+src="(?<src>[^"]+)"[^>]*>/iu.exec(html);
      const src = match?.groups?.["src"];
      if (src) {
        const widthMatch = /data-width="(?<w>\d+)"/u.exec(html)?.groups?.["w"];
        const heightMatch = /data-height="(?<h>\d+)"/u.exec(html)?.groups?.[
          "h"
        ];
        const width = widthMatch ? Number(widthMatch) : 200;
        const height = heightMatch ? Number(heightMatch) : 200;
        return {
          type: "picture",
          src,
          width: width || 200,
          height: height || 200,
        };
      }
    }

    if (item.types.includes("text/plain")) {
      const textBlob = await item.getType("text/plain");
      const text = await readBlobText(textBlob);
      return text && text !== "[image]"
        ? { type: "text", text }
        : EMPTY_CLIPBOARD;
    }
  }
  return EMPTY_CLIPBOARD;
}

/** Paste what the clipboard held, and say what became of it. */
export function pasteClipboardContent(
  view: EditorView,
  content: ClipboardContent,
): DocumentEditOutcome {
  switch (content.type) {
    case "picture":
      return insertPastedImage(
        view,
        content.src,
        content.width,
        content.height,
      );
    case "text":
      return insertPastedText(view, content.text);
    case "empty":
      return { type: "unchanged" };
    default:
      content satisfies never;
      return panic("Unknown clipboard content");
  }
}

export function triggerReplaceImage(
  view: EditorView,
  pmPos: number,
  onError: (error: Error) => void,
): void {
  // The core replacement refuses this image too; refusing first offers no
  // file picker for an edit that cannot apply, and still says why.
  if (!editableImageAt(view, pmPos)) {
    refuseLostPicture(view, DOCUMENT_EDIT_KIND.replacePicture);
    return;
  }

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
