import { Result } from "better-result";

import { DOCX_MAX_INPUT_BYTES } from "@stll/docx-core/zip";

import { type DocxInput } from "../utils/docxInput";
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
  [codes.TIME_LIMIT]: "Opening timed out. Please try again.",
  [codes.RESOURCE_LIMIT]: "The document exceeds the editor's opening limits.",
  [codes.DECRYPTION_FAILED]: "Cannot read this protected document.",
} satisfies Record<DocxEncryptionErrorCode, string>;

const failed = (code: DocxEncryptionErrorCode) =>
  new DocxEncryptionError({ code, message: messages[code] });

// Don't charge background tabs or suspension gaps against active work.
// Fixed byte and iteration limits apply even while the clock is paused.
export const openingBudget = (now = () => performance.now()) => {
  let last = now(),
    remaining = OPEN_BUDGET_MS;
  return () => {
    const current = now();
    const elapsed = current - last;
    last = current;
    const hidden = typeof document !== "undefined" && document.hidden;
    if (!hidden && elapsed < 1000) remaining -= elapsed;
    if (remaining <= 0) throw failed(codes.TIME_LIMIT);
  };
};

const copyBytes = (input: ArrayBuffer | Uint8Array) =>
  input instanceof ArrayBuffer ? input.slice(0) : new Uint8Array(input);

/** Only interactive editors may opt in. Never forward the password to the ZIP reader. */
export const openEditorDocx = async (
  input: DocxInput,
  { password, ...options }: ParseOptions = {},
  scheduler?: Parameters<typeof openOwnedCanonicalDocx>[2],
): Promise<
  Result<CanonicalDocx, CanonicalDocxInputFailure | DocxEncryptionError>
> => {
  const header =
    input instanceof Blob
      ? await input
          .slice(0, 8)
          .arrayBuffer()
          .catch(() => undefined)
      : input;
  if (!header || detectDocxContainerType(header) !== DOCX_CONTAINER_TYPES.CFB)
    return openOwnedCanonicalDocx(input, options, scheduler);
  const size = input instanceof Blob ? input.size : input.byteLength;
  if (size > DOCX_MAX_INPUT_BYTES)
    return Result.err(failed(codes.RESOURCE_LIMIT));
  return Result.tryPromise({
    try: async () => {
      const bytes =
        input instanceof Blob ? await input.arrayBuffer() : copyBytes(input);
      if (bytes.byteLength > DOCX_MAX_INPUT_BYTES)
        throw failed(codes.RESOURCE_LIMIT);
      const { decryptPackage } = await import("./encryption/openEncryptedDocx");
      const { data, wasEncrypted } = await decryptPackage(bytes, {
        password,
        checkBudget: openingBudget(),
      });
      if (!wasEncrypted) throw failed(codes.DECRYPTION_FAILED);
      const opened = await openOwnedCanonicalDocx(data, options, scheduler);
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
