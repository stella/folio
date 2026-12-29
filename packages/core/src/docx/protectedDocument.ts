import type { Document } from "../types/document";
import type { ReadonlyDocument } from "../types/documentModel";

const protectedDocuments = new WeakSet<ReadonlyDocument>();

/** Never expose the plaintext package as an editor's round-trip buffer. */
export const protectDocument = (document: Document): void => {
  delete document.originalBuffer;
  protectedDocuments.add(document);
};

export const isProtectedDocument = (document: ReadonlyDocument): boolean =>
  protectedDocuments.has(document);

export const PROTECTED_READ_ONLY =
  "Password-protected documents open for reading only.";
