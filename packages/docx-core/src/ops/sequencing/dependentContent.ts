import type { Document } from "../../model/document";
import { editableDrawings } from "../drawings";
import { findStoryBody } from "../stories";
import { locateThroughTextBoxes } from "../textBoxRouting";
import { DOCUMENT_OP_TYPES, type DocumentOp, type OpStory } from "../types";
import {
  BATCH_REJECTION_REASONS,
  BatchRejection,
  type DocumentBatch,
  type SequencedBatch,
} from "./envelope";
import { operationStory, operationTargets } from "./rebase";

const losesParagraph = (
  before: Document,
  after: Document,
  story: OpStory,
  id: string,
) => {
  const part = locateThroughTextBoxes(before, story, id);
  if (
    !part ||
    !(
      (part.story !== "main" && part.story.kind === "textBox") ||
      part.location.list.some((step) => step.kind === "tableCell")
    )
  )
    return false;
  return !locateThroughTextBoxes(after, story, id);
};

const losesDrawing = (
  before: Document,
  after: Document,
  op: Extract<DocumentOp, { type: "setDrawing" }>,
) => {
  const { story, blockId } = op.at;
  const count = (doc: Document) => {
    const host = locateThroughTextBoxes(doc, story, blockId);
    return host
      ? editableDrawings(host.location.paragraph.content).filter(
          ({ image }) => image.rId === op.image.rId,
        ).length
      : 0;
  };
  return count(before) > count(after);
};

// Look up only the parts addressed by the intervening edit. A comment
// operation's effect names the new reply as well as an edited root.
const losesEdit = (before: Document, after: Document, batch: SequencedBatch) =>
  batch.ops.some((op, index) => {
    const effect = batch.effects?.at(index);
    const touched = effect?.type === "touchedBlocks" ? effect : undefined;
    if (
      touched?.comments?.ids.some(
        (id) =>
          before.package.document.comments?.some((c) => c.id === id) &&
          !after.package.document.comments?.some((c) => c.id === id),
      )
    )
      return true;
    const story = operationStory(op);
    if (story === undefined) return false;
    if (
      story !== "main" &&
      findStoryBody(before, story) &&
      !findStoryBody(after, story)
    )
      return true;
    if (
      op.type === DOCUMENT_OP_TYPES.SET_DRAWING &&
      losesDrawing(before, after, op)
    )
      return true;
    return (touched?.blockIds ?? operationTargets(op))?.some((id) =>
      losesParagraph(before, after, story, id),
    );
  });

/** Compare the whole batch so a reference moved within it can survive. */
export const removalConflict = (
  before: Document,
  after: Document,
  request: DocumentBatch,
  over: readonly SequencedBatch[],
): BatchRejection | undefined => {
  if (
    request.ops.every(
      (op) =>
        op.type === DOCUMENT_OP_TYPES.INSERT_TEXT ||
        op.type === DOCUMENT_OP_TYPES.INSERT_CONTENT ||
        op.type === DOCUMENT_OP_TYPES.JOIN_INLINE,
    )
  )
    return undefined;
  if (
    over.some(
      (batch) =>
        batch.actor !== request.actor && losesEdit(before, after, batch),
    )
  )
    return new BatchRejection({
      reason: BATCH_REJECTION_REASONS.CONFLICT,
      message: "Another editor changed content this edit would remove.",
    });
  return undefined;
};
