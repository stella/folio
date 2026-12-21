/**
 * The content-control edits an editor's ref makes, and what became of each.
 * Setting a typed control's value is a document operation, so a session
 * takes it as one; filling or removing a control has no operation yet, so a
 * session refuses it under its named gap.
 */
import type { Transaction } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import type { ContentControlFilter } from "../../content-controls/findContentControls";
import type {
  SetContentControlContentInput,
  SetContentControlValueInput,
} from "../../content-controls/mutateContentControls";
import { CANONICAL_CONDITION } from "../../types/canonicalCapabilities";
import {
  DOCUMENT_EDIT_KIND,
  type DocumentEditKind,
} from "../../types/documentEditKind";
import {
  dispatchDocumentEdit,
  type DocumentEditOutcome,
  executeDocumentEdit,
  refuseDocumentEdit,
} from "../documentEdit";
import {
  findBlockSdtMatch,
  removeContentControlTr,
  setContentControlContentTr,
  setContentControlValueCommand,
  setContentControlValueTr,
} from "./contentControls";
import { setContentControlContentBlocksTr } from "./contentControlsBlockFill";

type ForceOption = { force?: boolean };

/** A transaction an edit built, or its refusal when no control matched. */
const dispatchControlTransaction = (
  view: EditorView,
  edit: DocumentEditKind,
  transaction: Transaction | null,
): DocumentEditOutcome =>
  transaction === null
    ? refuseDocumentEdit(view, edit, {
        condition: CANONICAL_CONDITION.invalidRequest,
      })
    : dispatchDocumentEdit(view, transaction, edit);

/**
 * Set a typed control's value. Forcing past a lock or a binding is no
 * operation a session takes, so a forced value is a transaction it refuses.
 */
export const setContentControlValueEdit = (
  view: EditorView,
  filter: ContentControlFilter,
  input: SetContentControlValueInput,
  options: ForceOption = {},
): DocumentEditOutcome => {
  const edit = DOCUMENT_EDIT_KIND.contentControlValue;
  if (options.force === true)
    return dispatchControlTransaction(
      view,
      edit,
      setContentControlValueTr(view.state, filter, input, options),
    );
  const match = findBlockSdtMatch(view.state.doc, filter);
  if (match === null)
    return refuseDocumentEdit(view, edit, {
      condition: CANONICAL_CONDITION.invalidRequest,
    });
  return executeDocumentEdit(
    view,
    edit,
    setContentControlValueCommand(match.pos, input),
  );
};

/** Fill a control with text or blocks. */
export const setContentControlContentEdit = (
  view: EditorView,
  filter: ContentControlFilter,
  input: SetContentControlContentInput,
  options: ForceOption = {},
): DocumentEditOutcome =>
  dispatchControlTransaction(
    view,
    DOCUMENT_EDIT_KIND.contentControlContent,
    typeof input === "string"
      ? setContentControlContentTr(view.state, filter, input, options)
      : setContentControlContentBlocksTr(view.state, filter, input, options),
  );

/** Remove a control, keeping its content when asked. */
export const removeContentControlEdit = (
  view: EditorView,
  filter: ContentControlFilter,
  options: ForceOption & { keepContent?: boolean } = {},
): DocumentEditOutcome =>
  dispatchControlTransaction(
    view,
    DOCUMENT_EDIT_KIND.contentControlRemoval,
    removeContentControlTr(view.state, filter, options),
  );
