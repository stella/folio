import { Result } from "better-result";

import { DOCX_MAX_INPUT_BYTES } from "@stll/docx-core/zip";

import { type DocxInput, toArrayBuffer } from "../utils/docxInput";
import {
  type CanonicalDocx,
  type CanonicalDocxInputFailure,
  openOwnedCanonicalDocx,
} from "./canonicalSessionInput";
import {
  detectDocxContainerType,
  DOCX_CONTAINER_TYPES,
} from "./encryption/containerFormat";
import {
  DOCX_ENCRYPTION_ERROR_CODES as codes,
  DocxEncryptionError,
  type DocxEncryptionErrorCode,
  LEGACY_CONTAINER_MESSAGE,
} from "./encryption/errors";
import type { ParseOptions } from "./parser";
import { protectDocument } from "./protectedDocument";

const OPEN_BUDGET_MS = 30_000;

const messages = {
  [codes.PASSWORD_REQUIRED]: "A password is required to open this document.",
  [codes.PASSWORD_INVALID]: "The password is incorrect.",
  [codes.ENCRYPTION_UNSUPPORTED]: "This encryption format is unsupported.",
  [codes.LEGACY_FORMAT]: LEGACY_CONTAINER_MESSAGE,
  [codes.RESOURCE_LIMIT]: "The document exceeds the editor's opening limits.",
  [codes.DECRYPTION_FAILED]: "Cannot read this protected document.",
} satisfies Record<DocxEncryptionErrorCode, string>;

const failed = (code: DocxEncryptionErrorCode) =>
  new DocxEncryptionError({ code, message: messages[code] });

/** Only interactive editors may opt in. Never forward the password to the ZIP reader. */
export const openEditorDocx = async (
  input: DocxInput,
  { password, ...options }: ParseOptions = {},
): Promise<
  Result<CanonicalDocx, CanonicalDocxInputFailure | DocxEncryptionError>
> => {
  const size = input instanceof Blob ? input.size : input.byteLength;
  if (size > DOCX_MAX_INPUT_BYTES)
    return Result.err(failed(codes.RESOURCE_LIMIT));
  const bytes = await Result.tryPromise({
    try: () => toArrayBuffer(input),
    catch: () => failed(codes.DECRYPTION_FAILED),
  });
  if (bytes.isErr()) return bytes;
  if (detectDocxContainerType(bytes.value) !== DOCX_CONTAINER_TYPES.CFB)
    return openOwnedCanonicalDocx(bytes.value, options);
  return Result.tryPromise({
    try: async () => {
      const { decryptPackage } = await import("./encryption/openEncryptedDocx");
      const { data } = await decryptPackage(bytes.value, {
        password,
        deadline: performance.now() + OPEN_BUDGET_MS,
      });
      const opened = await openOwnedCanonicalDocx(data, options);
      if (opened.isErr()) throw failed(codes.DECRYPTION_FAILED);
      protectDocument(opened.value.document);
      return opened.value;
    },
    // Nothing supplied by the file or a crypto provider crosses the host boundary.
    catch: (error) =>
      failed(
        error instanceof DocxEncryptionError
          ? error.code
          : codes.DECRYPTION_FAILED,
      ),
  });
};
