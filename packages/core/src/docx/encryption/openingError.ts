import * as errors from "./errors";

export const codes = errors.DOCX_ENCRYPTION_ERROR_CODES;
export const openingError = (code: errors.DocxEncryptionErrorCode) => {
  const messages = {
    [codes.PASSWORD_REQUIRED]: "A password is required to open this document.",
    [codes.PASSWORD_INVALID]: "The password is incorrect.",
    [codes.ENCRYPTION_UNSUPPORTED]: "This encryption format is unsupported.",
    [codes.LEGACY_FORMAT]: errors.LEGACY_CONTAINER_MESSAGE,
    [codes.TIME_LIMIT]: "Opening timed out. Please try again.",
    [codes.RESOURCE_LIMIT]: "The document exceeds the editor's opening limits.",
    [codes.DECRYPTION_FAILED]: "Cannot read this protected document.",
  } satisfies Record<errors.DocxEncryptionErrorCode, string>;
  return new errors.DocxEncryptionError({ code, message: messages[code] });
};
