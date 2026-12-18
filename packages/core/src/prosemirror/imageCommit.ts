/**
 * Image attr, resize, rotation and drag-move PM commits shared by the React
 * and Vue adapters.
 *
 * The float-vs-inline fork is identical across adapters; only the DOM lookups
 * differ (which `.layout-page-content` the drop landed in; how the inline drop
 * position is hit-tested). Those stay in each adapter, which passes the
 * resolved EMU offsets (float) or drop position (inline) into the pure commits
 * here. Each commit dispatches and returns the PM position the caller should
 * re-select as a NodeSelection (or null on no-op / failure).
 */

import type { Node as PMNode } from "prosemirror-model";
import type { EditorView } from "prosemirror-view";

import { allowsDirectDrawingEdit } from "../docx/imageRawXml";
import { expectImageAttrs, mergeImageAttrs } from "./attrs";
import {
  authoredTransformAttrs,
  readAuthoredTransform,
} from "./authoredTransformAttrs";

/** True when the image is floating (anchored) rather than inline. */
export function isFloatingImage(node: PMNode): boolean {
  const wrapType = node.attrs["wrapType"] as string | undefined;
  return (
    node.attrs["displayMode"] === "float" ||
    (wrapType ? ["square", "tight", "through"].includes(wrapType) : false)
  );
}

/**
 * Resolve the image node at `pmPos`, or null if it isn't an image or is one
 * whose raw XML says more than the model does. Refusing the node leaves the
 * rest of the document editable. A caller may hold `pmPos` across a gesture,
 * a dialog or a file pick, so a position the document has since lost is
 * refused too.
 */
export function editableImageAt(
  view: EditorView,
  pmPos: number,
): PMNode | null {
  if (pmPos < 0 || pmPos >= view.state.doc.content.size) return null;
  const node = view.state.doc.nodeAt(pmPos);
  if (!node || node.type.name !== "image") return null;
  if (!allowsDirectDrawingEdit(expectImageAttrs(node)._docxRawXmlMode))
    return null;
  return node;
}

type ImageAttrPatch = Parameters<typeof mergeImageAttrs>[1];

/**
 * Merge `patch` into the attrs of the image at `pmPos`. Returns `pmPos` to
 * re-select, or null if the position holds no image that takes direct edits.
 */
export function commitImageAttrs(
  view: EditorView,
  pmPos: number,
  patch: ImageAttrPatch,
): number | null {
  const node = editableImageAt(view, pmPos);
  if (!node) return null;
  view.dispatch(
    view.state.tr.setNodeMarkup(pmPos, undefined, mergeImageAttrs(node, patch)),
  );
  return pmPos;
}

/**
 * Resize commit: set the image node's `width`/`height`. Returns `pmPos` to
 * re-select, or null if the position no longer holds an image.
 */
export function commitImageResize(
  view: EditorView,
  pmPos: number,
  newWidth: number,
  newHeight: number,
): number | null {
  try {
    return commitImageAttrs(view, pmPos, {
      width: newWidth,
      height: newHeight,
    });
  } catch {
    // Position may have shifted during resize.
    return null;
  }
}

/**
 * Rotation commit: state the image's rotation as `degrees`, keeping its
 * flips. Returns `pmPos` to re-select, or null if the position holds no image
 * that takes direct edits.
 */
export function commitImageRotation(
  view: EditorView,
  pmPos: number,
  degrees: number,
): number | null {
  const node = editableImageAt(view, pmPos);
  if (!node) return null;
  const transform = readAuthoredTransform(expectImageAttrs(node));
  // A gesture that ends where it began states nothing new.
  if ((transform?.rotation ?? 0) === degrees) return pmPos;
  return commitImageAttrs(
    view,
    pmPos,
    authoredTransformAttrs({ ...transform, rotation: degrees }),
  );
}

/**
 * Floating drag commit: rewrite the anchor's margin-relative `position`
 * offsets (in EMU) so the image lands at the drop point while staying
 * floating. Returns `pmPos` to re-select, or null on no-op / failure.
 */
export function commitImageFloatMove(
  view: EditorView,
  pmPos: number,
  hOffsetEmu: number,
  vOffsetEmu: number,
): number | null {
  try {
    return commitImageAttrs(view, pmPos, {
      position: {
        horizontal: { posOffset: hOffsetEmu, relativeTo: "margin" },
        vertical: { posOffset: vOffsetEmu, relativeTo: "margin" },
      },
    });
  } catch {
    return null;
  }
}

/**
 * Inline drag commit: move the image node to `dropPos` via a delete + insert
 * pair. Returns the PM position to re-select, or null when the drop is a
 * no-op (same slot) or fails.
 */
export function commitImageInlineMove(
  view: EditorView,
  pmPos: number,
  dropPos: number,
): number | null {
  try {
    const node = editableImageAt(view, pmPos);
    if (!node) return null;
    if (dropPos === pmPos || dropPos === pmPos + 1) return null;

    let tr = view.state.tr;
    if (dropPos <= pmPos) {
      tr = tr.delete(pmPos, pmPos + node.nodeSize);
      tr = tr.insert(dropPos, node);
      view.dispatch(tr);
      return dropPos;
    }
    tr = tr.delete(pmPos, pmPos + node.nodeSize);
    const adjusted = Math.min(dropPos - node.nodeSize, tr.doc.content.size);
    tr = tr.insert(adjusted, node);
    view.dispatch(tr);
    return Math.min(adjusted, view.state.doc.content.size - 1);
  } catch {
    // Position may have shifted between the drag's frames.
    return null;
  }
}
