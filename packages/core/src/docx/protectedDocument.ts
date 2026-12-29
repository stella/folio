import type { Document } from "../types/document";

export {
  isProtectedDocument,
  PROTECTED_READ_ONLY,
} from "@stll/docx-core/model";

/** Never expose the plaintext package as an editor's round-trip buffer. */
export const protectDocument = (document: Document): void => {
  delete document.originalBuffer;
  document.editorProtection = "password";
};
