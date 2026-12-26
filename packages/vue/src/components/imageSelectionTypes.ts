/**
 * Shared `ImageSelectionInfo` type and its builder: imported by
 * `ImageSelectionOverlay.vue` (for `defineProps`) and by the composables that
 * select an image. Pulled out of the `.vue` SFC so a plain `.ts` module can
 * reference it without going through the `*.vue` wildcard shim, which does not
 * carry named type exports.
 */
import type { EditorView } from "prosemirror-view";

import { editableImageAt } from "@stll/folio-core/prosemirror/imageCommit";
import { paintedTextScale } from "@stll/folio-core/utils/paintedScale";

export type ImageSelectionInfo = {
  element: HTMLElement;
  pmPos: number;
  width: number;
  height: number;
  /**
   * False when the commit helpers refuse this drawing (its raw XML says more
   * than the model does), so the overlay shows selection without manipulation.
   */
  allowsDirectEdit: boolean;
};

/** The selection info for the painted image `element` of the node at `pmPos`. */
export const imageSelectionInfo = (
  view: EditorView,
  { element, pmPos }: Pick<ImageSelectionInfo, "element" | "pmPos">,
): ImageSelectionInfo => ({
  element,
  pmPos,
  width: element.offsetWidth / paintedTextScale(element),
  height: element.offsetHeight / paintedTextScale(element),
  allowsDirectEdit: editableImageAt(view, pmPos) !== null,
});

type FieldEquals = (
  left: ImageSelectionInfo,
  right: ImageSelectionInfo,
) => boolean;

// Total over the fields, so a new field cannot be left out of the comparison.
const FIELD_EQUALS = {
  element: (left, right) => left.element === right.element,
  pmPos: (left, right) => left.pmPos === right.pmPos,
  width: (left, right) => left.width === right.width,
  height: (left, right) => left.height === right.height,
  allowsDirectEdit: (left, right) =>
    left.allowsDirectEdit === right.allowsDirectEdit,
} satisfies { [Field in keyof ImageSelectionInfo]: FieldEquals };

export const sameImageSelection = (
  left: ImageSelectionInfo,
  right: ImageSelectionInfo,
): boolean =>
  Object.values(FIELD_EQUALS).every((equals) => equals(left, right));
