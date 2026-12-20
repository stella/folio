/**
 * Image attr, resize, rotation and drag-move PM commits shared by the React
 * and Vue adapters.
 *
 * The float-vs-inline fork is identical across adapters; only the DOM lookups
 * differ (which `.layout-page-content` the drop landed in; how the inline drop
 * position is hit-tested). Those stay in each adapter, which passes the
 * resolved EMU offsets (float) or drop position (inline) into the pure commits
 * here. Each commit returns what became of it, and when it applied, the PM
 * position the caller re-selects as a NodeSelection.
 */

import type { Node as PMNode } from "prosemirror-model";
import type { Transaction } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import { allowsDirectDrawingEdit } from "../docx/imageRawXml";
import { CANONICAL_CONDITION } from "../types/canonicalCapabilities";
import {
  DOCUMENT_EDIT_KIND,
  type DocumentEditKind,
} from "../types/documentEditKind";
import { expectImageAttrs, mergeImageAttrs } from "./attrs";
import {
  authoredTransformAttrs,
  readAuthoredTransform,
} from "./authoredTransformAttrs";
import {
  dispatchDocumentEdit,
  type DocumentEditOutcome,
  type RefusedDocumentEdit,
  refuseDocumentEdit,
} from "./documentEdit";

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

/**
 * Refuse an edit of the picture a caller named, which the document no longer
 * holds as a picture taking direct edits: the position was lost across a
 * gesture, a dialog or a file pick, or the drawing says more than the model.
 */
export const refuseLostPicture = (
  view: EditorView,
  edit: DocumentEditKind,
): RefusedDocumentEdit =>
  refuseDocumentEdit(view, edit, { condition: CANONICAL_CONDITION.stale });

/** What became of a picture commit, with the position to re-select once applied. */
export type PictureCommitOutcome =
  | { type: "applied"; select: number }
  | Exclude<DocumentEditOutcome, { type: "applied" }>;

type PictureEdit = {
  view: EditorView;
  transaction: Transaction;
  edit: DocumentEditKind;
  select: (view: EditorView) => number;
};

/** Dispatch a picture commit and say where the picture is when it applied. */
const commitPicture = ({
  view,
  transaction,
  edit,
  select,
}: PictureEdit): PictureCommitOutcome => {
  const outcome = dispatchDocumentEdit(view, transaction, edit);
  return outcome.type === "applied"
    ? { type: "applied", select: select(view) }
    : outcome;
};

type ImageAttrPatch = Parameters<typeof mergeImageAttrs>[1];

/** Merge `patch` into the attrs of the image at `pmPos`. */
export function commitImageAttrs(
  view: EditorView,
  pmPos: number,
  patch: ImageAttrPatch,
  edit: DocumentEditKind = DOCUMENT_EDIT_KIND.pictureLayout,
): PictureCommitOutcome {
  const node = editableImageAt(view, pmPos);
  if (!node) return refuseLostPicture(view, edit);
  return commitPicture({
    view,
    transaction: view.state.tr.setNodeMarkup(
      pmPos,
      undefined,
      mergeImageAttrs(node, patch),
    ),
    edit,
    select: () => pmPos,
  });
}

/** Resize commit: set the image node's `width`/`height`. */
export function commitImageResize(
  view: EditorView,
  pmPos: number,
  newWidth: number,
  newHeight: number,
): PictureCommitOutcome {
  return commitImageAttrs(view, pmPos, { width: newWidth, height: newHeight });
}

/** Rotation commit: state the image's rotation as `degrees`, keeping its flips. */
export function commitImageRotation(
  view: EditorView,
  pmPos: number,
  degrees: number,
): PictureCommitOutcome {
  const node = editableImageAt(view, pmPos);
  if (!node) return refuseLostPicture(view, DOCUMENT_EDIT_KIND.pictureLayout);
  const transform = readAuthoredTransform(expectImageAttrs(node));
  // A gesture that ends where it began states nothing new.
  if ((transform?.rotation ?? 0) === degrees) return { type: "unchanged" };
  return commitImageAttrs(
    view,
    pmPos,
    authoredTransformAttrs({ ...transform, rotation: degrees }),
  );
}

/**
 * Floating drag commit: rewrite the anchor's margin-relative `position`
 * offsets (in EMU) so the image lands at the drop point while staying
 * floating.
 */
export function commitImageFloatMove(
  view: EditorView,
  pmPos: number,
  hOffsetEmu: number,
  vOffsetEmu: number,
): PictureCommitOutcome {
  return commitImageAttrs(view, pmPos, {
    position: {
      horizontal: { posOffset: hOffsetEmu, relativeTo: "margin" },
      vertical: { posOffset: vOffsetEmu, relativeTo: "margin" },
    },
  });
}

/**
 * Inline drag commit: move the image node to `dropPos` via a delete + insert
 * pair. A drop into the slot it holds is unchanged.
 */
export function commitImageInlineMove(
  view: EditorView,
  pmPos: number,
  dropPos: number,
): PictureCommitOutcome {
  const edit = DOCUMENT_EDIT_KIND.pictureLayout;
  const node = editableImageAt(view, pmPos);
  if (!node) return refuseLostPicture(view, edit);
  if (dropPos === pmPos || dropPos === pmPos + 1) return { type: "unchanged" };
  const removed = view.state.tr.delete(pmPos, pmPos + node.nodeSize);
  const at =
    dropPos <= pmPos
      ? dropPos
      : Math.min(dropPos - node.nodeSize, removed.doc.content.size);
  if (at < 0 || at > removed.doc.content.size)
    return refuseDocumentEdit(view, edit, {
      condition: CANONICAL_CONDITION.stale,
    });
  return commitPicture({
    view,
    transaction: removed.insert(at, node),
    edit,
    select: (after) => Math.min(at, after.state.doc.content.size - 1),
  });
}
