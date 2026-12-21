/**
 * A drawing's image in a canonical session: its size, wrap, position, names
 * or alt text change in one journal entry, addressed by the drawing's unit in
 * its paragraph, so one undo takes the change back. The operation holds its
 * paragraph: a concurrent edit of that paragraph refuses it.
 */

import { Result } from "better-result";
import type { EditorState } from "prosemirror-state";

import {
  DOCUMENT_OP_TYPES,
  drawingAtUnit,
  locateParagraphThroughTextBoxes,
  type SetDrawingOp,
} from "@stll/docx-core/ops";

import {
  type CanonicalCommit,
  type CanonicalSession,
  CanonicalSessionError,
} from "../canonical/canonicalSession";
import {
  CANONICAL_CONDITION,
  type CanonicalRefusalGround,
} from "../types/canonicalCapabilities";
import type { Image } from "../types/document";
import { readModel } from "../types/documentModel";

const refuse = (message: string, ground: CanonicalRefusalGround) =>
  Result.err(new CanonicalSessionError({ ground, message, reason: "refused" }));

export const prepareDrawing = (
  session: CanonicalSession,
  state: EditorState,
  command: { at: number; image: Image },
): Result<CanonicalCommit, CanonicalSessionError> => {
  if (session.projection.doc.nodeAt(command.at)?.type.name !== "image")
    return refuse("The drawing is no longer there.", {
      condition: CANONICAL_CONDITION.stale,
    });
  const address = session.projection.addressAt(command.at);
  if (address.isErr()) return address;
  const { story, blockId, offset } = address.value;
  const paragraph = locateParagraphThroughTextBoxes(
    readModel(session.document),
    story,
    blockId,
  )?.paragraph;
  const found =
    paragraph === undefined
      ? undefined
      : drawingAtUnit(paragraph.content, offset);
  if (found?.type !== "editable")
    return refuse("The drawing has no editable image.", {
      condition: CANONICAL_CONDITION.invalidRequest,
    });
  const op: SetDrawingOp = {
    type: DOCUMENT_OP_TYPES.SET_DRAWING,
    at: { story, blockId, offset },
    expected: structuredClone(found.image),
    image: command.image,
  };
  const selection = session.projection.selectionAt(state);
  if (selection.isErr()) return selection;
  return session.prepareOps(state, [op], selection.value);
};
