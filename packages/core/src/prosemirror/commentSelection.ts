import { type Selection, TextSelection } from "prosemirror-state";

/** Inline images and empty paragraphs can span positions without any text. */
export function commentTextSelection(
  selection: Selection,
): TextSelection | null {
  if (!(selection instanceof TextSelection) || selection.empty) return null;
  return containsText(selection) ? selection : null;
}

function containsText(selection: TextSelection): boolean {
  let found = false;
  selection.$from.doc.nodesBetween(selection.from, selection.to, (node) => {
    if (node.isText) found = true;
    return !found;
  });
  return found;
}

export type CommentMarkRange = { from: number; to: number };

/** A floating action belongs only to the selection that placed it. */
export function resolveCommentCreationRange(
  selection: Selection,
  button: CommentMarkRange,
): CommentMarkRange | null {
  const { from, to } = selection;
  if (
    from !== button.from ||
    to !== button.to ||
    !commentTextSelection(selection)
  )
    return null;
  return { from, to };
}
