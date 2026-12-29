import { TaggedError, type TaggedErrorClass } from "better-result";

/** Machine-readable codes for password-protected OOXML failures. */
export const DOCX_ENCRYPTION_ERROR_CODES = {
  TIME_LIMIT: "DOCX_ENCRYPTION_TIME_LIMIT",
  RESOURCE_LIMIT: "DOCX_ENCRYPTION_RESOURCE_LIMIT",
  PASSWORD_REQUIRED: "DOCX_PASSWORD_REQUIRED",
  PASSWORD_INVALID: "DOCX_PASSWORD_INVALID",
  ENCRYPTION_UNSUPPORTED: "DOCX_ENCRYPTION_UNSUPPORTED",
  DECRYPTION_FAILED: "DOCX_DECRYPTION_FAILED",
  /** A compound file that holds no encrypted OOXML package, such as a legacy `.doc`. */
  LEGACY_FORMAT: "DOCX_LEGACY_FORMAT",
} as const;

/** Why a compound file that holds no encrypted OOXML package does not open. */
export const LEGACY_CONTAINER_MESSAGE =
  "This file is a compound file without an encrypted OOXML package, such as a legacy binary .doc; only .docx documents open.";

export type DocxEncryptionErrorCode =
  (typeof DOCX_ENCRYPTION_ERROR_CODES)[keyof typeof DOCX_ENCRYPTION_ERROR_CODES];

const DocxEncryptionErrorBase: TaggedErrorClass<"DocxEncryptionError"> =
  TaggedError("DocxEncryptionError");

export class DocxEncryptionError extends DocxEncryptionErrorBase<{
  message: string;
  code: DocxEncryptionErrorCode;
  cause?: unknown;
}> {}

export const isDocxEncryptionError = (
  error: unknown,
): error is DocxEncryptionError => error instanceof DocxEncryptionError;

const codes = DOCX_ENCRYPTION_ERROR_CODES;
const messages = {
  [codes.PASSWORD_REQUIRED]: "A password is required to open this document.",
  [codes.PASSWORD_INVALID]: "The password is incorrect.",
  [codes.ENCRYPTION_UNSUPPORTED]: "This encryption format is unsupported.",
  [codes.LEGACY_FORMAT]: LEGACY_CONTAINER_MESSAGE,
  [codes.TIME_LIMIT]: "Opening timed out. Please try again.",
  [codes.RESOURCE_LIMIT]: "The document exceeds the editor's opening limits.",
  [codes.DECRYPTION_FAILED]: "Cannot read this protected document.",
} satisfies Record<DocxEncryptionErrorCode, string>;

export const openingError = (code: DocxEncryptionErrorCode) =>
  new DocxEncryptionError({ code, message: messages[code] });
