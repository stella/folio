/**
 * The one way an edit made outside the session's operations reaches an editor
 * view, and how the code that made it learns what became of it.
 *
 * An editor's gate decides every document-changing transaction it is handed.
 * {@link dispatchDocumentEdit} hands the gate a handle with the edit's kind;
 * the gate writes its decision into it before `dispatch` returns, and reports
 * a refusal itself, once. The caller reads the decision, never infers one:
 * a refused transaction and one that changes nothing look alike from outside.
 * Comparing the document before and after only tells an applied edit from an
 * unchanged one.
 */
import type { Transaction } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";

import {
  CANONICAL_CONDITION,
  type CanonicalRefusalGround,
} from "../types/canonicalCapabilities";
import type { DocumentEditKind } from "../types/documentEditKind";

/** How the session's message for a refused edit names it, for logs and `onError`. */
const DOCUMENT_EDIT_DESCRIPTION = {
  insertSymbol: "Inserting a symbol",
  insertPicture: "Inserting a picture",
  replacePicture: "Replacing a picture",
  pictureLayout: "Changing a picture's size, rotation, wrapping or position",
  pictureProperties: "Changing a picture's alternative text or border",
  contentControl: "Changing a content control",
  suggestions: "Applying suggestions",
  plainTextPaste: "Pasting plain text",
  hyperlink: "Changing a link",
  hostTransaction: "A transaction dispatched through the editor",
} as const satisfies Record<DocumentEditKind, string>;

/** The session's message for a refused edit, for logs and `onError`. */
export const documentEditRefusalMessage = (edit: DocumentEditKind): string =>
  `${DOCUMENT_EDIT_DESCRIPTION[edit]} changed the document outside the session's operations; express the edit as document operations.`;

/** What became of an edit: shown, refused with the gate's reason, or a no-op. */
export type DocumentEditOutcome =
  | { type: "applied" }
  | { type: "unchanged" }
  | { type: "refused"; edit: DocumentEditKind; reason: CanonicalRefusalGround };

export type RefusedDocumentEdit = Extract<
  DocumentEditOutcome,
  { type: "refused" }
>;

/** A gate's decision on an edit it was handed. */
export type DocumentEditDecision =
  { type: "accepted" } | { type: "refused"; reason: CanonicalRefusalGround };

type DocumentEditHandle = {
  readonly edit: DocumentEditKind;
  /**
   * An owner that finds an edit cannot be made before it builds one (the
   * picture it names is gone) still has the gate refuse and report it.
   */
  readonly refusal: CanonicalRefusalGround | null;
  decision: DocumentEditDecision | null;
};

/** The part of an editor view an edit is dispatched through. */
export type DocumentEditView = Pick<EditorView, "state" | "dispatch">;

// Keyed by the transaction itself: `view.dispatch` hands the gate the very
// object the owner dispatched.
const handles = new WeakMap<Transaction, DocumentEditHandle>();

/** What a gate is asked to decide: an edit, and a refusal its owner asks for. */
export type DocumentEditRequest = {
  edit: DocumentEditKind;
  refusal: CanonicalRefusalGround | null;
};

/** The edit a transaction carries, for a gate deciding it. */
export const documentEditOf = (
  transaction: Transaction,
): DocumentEditRequest | undefined => handles.get(transaction);

/** A gate records its decision on a transaction an owner dispatched. */
export const decideDocumentEdit = (
  transaction: Transaction,
  decision: DocumentEditDecision,
): void => {
  const handle = handles.get(transaction);
  if (handle !== undefined) handle.decision = decision;
};

/**
 * Dispatch an edit made outside the session's operations and return what
 * became of it. A transaction that changes no document still dispatches, for
 * its selection, and is unchanged.
 */
export const dispatchDocumentEdit = (
  view: DocumentEditView,
  transaction: Transaction,
  edit: DocumentEditKind,
): DocumentEditOutcome => {
  const handle: DocumentEditHandle = { edit, refusal: null, decision: null };
  handles.set(transaction, handle);
  const before = view.state.doc;
  view.dispatch(transaction);
  const { decision } = handle;
  if (decision?.type === "refused")
    return { type: "refused", edit, reason: decision.reason };
  const changed = view.state.doc !== before;
  // A view with no gate (a host's own) can still drop a change, through a
  // plugin's filter. Nothing decided it, so nothing told the user either.
  if (decision === null && transaction.docChanged && !changed)
    return {
      type: "refused",
      edit,
      reason: { condition: CANONICAL_CONDITION.internal },
    };
  return changed ? { type: "applied" } : { type: "unchanged" };
};

/**
 * Have the gate refuse an edit its owner cannot build, so it is reported as
 * any refusal is. A view with no gate has no one to report to, and the edit
 * is refused with the owner's reason.
 */
export const refuseDocumentEdit = (
  view: DocumentEditView,
  edit: DocumentEditKind,
  reason: CanonicalRefusalGround,
): RefusedDocumentEdit => {
  const transaction = view.state.tr;
  const handle: DocumentEditHandle = { edit, refusal: reason, decision: null };
  handles.set(transaction, handle);
  view.dispatch(transaction);
  return {
    type: "refused",
    edit,
    reason:
      handle.decision?.type === "refused" ? handle.decision.reason : reason,
  };
};

/**
 * An edit with no editor to decide it: nothing shows the document yet, or
 * any more. The returned outcome is the only report: with no editor there
 * is no page to tell the user on.
 */
export const refuseWithoutEditor = (
  edit: DocumentEditKind,
): RefusedDocumentEdit => ({
  type: "refused",
  edit,
  reason: { condition: CANONICAL_CONDITION.notReady },
});
