import { TaggedError, type TaggedErrorClass } from "better-result";
import type { Transaction } from "prosemirror-state";

import {
  decideDocumentEdit,
  documentEditRefusalMessage,
} from "../prosemirror/documentEdit";
import type { CanonicalRefusalGround } from "../types/canonicalCapabilities";
import { type DocumentEditKind } from "../types/documentEditKind";

const CanonicalSessionRefusalErrorBase: TaggedErrorClass<"CanonicalSessionRefusalError"> =
  TaggedError("CanonicalSessionRefusalError");

/** A refused input, with whether the session lacks the capability or the document forbids it. */
export class CanonicalSessionRefusalError extends CanonicalSessionRefusalErrorBase<{
  ground: CanonicalRefusalGround;
  message: string;
  /** The edit refused, when one made outside the session's operations was. */
  edit?: DocumentEditKind;
}> {}

/** Reports a refusal to the host; without one, the refusal is thrown. */
export type SessionRefusalReport = (
  message: string,
  ground: CanonicalRefusalGround,
  error: CanonicalSessionRefusalError,
) => void;

type RefuseGatedEditOptions = {
  transaction: Transaction;
  edit: DocumentEditKind;
  ground: CanonicalRefusalGround;
  report: SessionRefusalReport | undefined;
};

/** A gate refuses an edit made outside the session's operations, and says so once. */
export const refuseGatedEdit = ({
  transaction,
  edit,
  ground,
  report,
}: RefuseGatedEditOptions): void => {
  decideDocumentEdit(transaction, { type: "refused", reason: ground });
  const message = documentEditRefusalMessage(edit);
  const error = new CanonicalSessionRefusalError({ ground, message, edit });
  if (report === undefined) throw error;
  report(message, ground, error);
};
