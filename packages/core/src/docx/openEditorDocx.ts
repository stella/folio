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
import { DocxEncryptionError } from "./encryption/errors";
import { codes, openingError as failed } from "./encryption/openingError";
import type { ParseOptions } from "./parser";
import { protectDocument } from "./protectedDocument";

const OPEN_BUDGET_MS = 30_000;

// Exclude hidden intervals between checks. Visible time counts in full,
// including sleep if the clock advances, so waking may require a retry.
export const openingBudget = (
  now = () => performance.now(),
  page:
    | (EventTarget & { readonly hidden: boolean })
    | undefined = typeof document === "undefined" ? undefined : document,
) => {
  let last = now(),
    hidden = page?.hidden,
    remaining = OPEN_BUDGET_MS;
  const tick = () => {
    const current = now();
    if (!hidden) remaining -= current - last;
    last = current;
    hidden = page?.hidden;
  };
  page?.addEventListener("visibilitychange", tick);
  return {
    checkBudget: () => {
      tick();
      if (remaining <= 0) throw failed(codes.TIME_LIMIT);
    },
    dispose: () => page?.removeEventListener("visibilitychange", tick),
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
  const { checkBudget, dispose } = openingBudget();
  return Result.tryPromise({
    try: async () => {
      const bytes =
        input instanceof Blob ? await input.arrayBuffer() : copyBytes(input);
      if (bytes.byteLength > DOCX_MAX_INPUT_BYTES)
        throw failed(codes.RESOURCE_LIMIT);
      const { decryptPackage } = await import("./encryption/openEncryptedDocx");
      const { data, wasEncrypted } = await decryptPackage(bytes, {
        password,
        checkBudget,
      });
      if (!wasEncrypted) throw failed(codes.DECRYPTION_FAILED);
      const opened = await openOwnedCanonicalDocx(
        data,
        options,
        scheduler,
        checkBudget,
      );
      checkBudget();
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
  }).finally(dispose);
};
