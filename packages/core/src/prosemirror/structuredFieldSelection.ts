/**
 * A field with its result in runs is one thing to an edit: its result is
 * rebuilt from the field, and cannot hold a revision. Edits start from the
 * selection or from a range the browser names, so neither ends inside one.
 */

import type { Node as PMNode, ResolvedPos } from "prosemirror-model";
import {
  type EditorState,
  NodeSelection,
  type Selection,
  TextSelection,
} from "prosemirror-state";

export const STRUCTURED_FIELD_NODE_NAME = "structuredField";

type FieldEdges = { before: number; after: number };

/** The edges of the outermost structured field holding `$pos`. */
const fieldAround = ($pos: ResolvedPos): FieldEdges | undefined => {
  for (let depth = 1; depth <= $pos.depth; depth += 1) {
    if ($pos.node(depth).type.name === STRUCTURED_FIELD_NODE_NAME)
      return { before: $pos.before(depth), after: $pos.after(depth) };
  }
  return undefined;
};

export const isInsideField = (doc: PMNode, position: number): boolean =>
  fieldAround(doc.resolve(position)) !== undefined;

/** The edge on the side nearer to `position`. */
const nearerEdge = ({ before, after }: FieldEdges, position: number): number =>
  position - before < after - position ? before : after;

/** A range with the whole of each field an end of it stands in; a caret beside the field. */
export const rangeOutsideFields = (
  doc: PMNode,
  { from, to }: { from: number; to: number },
): { from: number; to: number } => {
  const start = fieldAround(doc.resolve(from));
  if (from === to) {
    const at = start === undefined ? from : nearerEdge(start, from);
    return { from: at, to: at };
  }
  const end = fieldAround(doc.resolve(to));
  return { from: start?.before ?? from, to: end?.after ?? to };
};

/**
 * The far edge, when the head moved one step into the field from an edge:
 * a field is passed in one step, like any other single thing.
 */
const edgePassedTo = (
  { before, after }: FieldEdges,
  { from, to }: { from: number; to: number },
): number | undefined => {
  if (from === before && to === before + 1) return after;
  if (from === after && to === after - 1) return before;
  return undefined;
};

/**
 * The selection of `state` with no end inside a structured field, or
 * `undefined` when it already stands outside every one: a caret goes to the
 * nearer edge, a range takes in the whole field, and a selected node inside
 * gives way to the field.
 */
export const selectionOutsideFields = (
  { doc, selection }: EditorState,
  previous: EditorState,
): Selection | undefined => {
  if (selection instanceof NodeSelection) {
    const field = fieldAround(selection.$from);
    return field === undefined
      ? undefined
      : NodeSelection.create(doc, field.before);
  }
  if (!(selection instanceof TextSelection)) return undefined;
  const { $anchor, $head, anchor, head, empty } = selection;
  const anchorField = fieldAround($anchor);
  const headField = fieldAround($head);
  if (anchorField === undefined && headField === undefined) return undefined;
  // A range with both ends in one field is that field, not a step past it.
  const withinOne = !empty && anchorField?.before === headField?.before;
  const passedTo =
    headField === undefined || withinOne || previous.doc !== doc
      ? undefined
      : edgePassedTo(headField, { from: previous.selection.head, to: head });
  if (empty && headField !== undefined)
    return TextSelection.create(doc, passedTo ?? nearerEdge(headField, head));
  const forward = anchor <= head;
  return TextSelection.create(
    doc,
    (forward ? anchorField?.before : anchorField?.after) ?? anchor,
    passedTo ?? (forward ? headField?.after : headField?.before) ?? head,
  );
};
