/**
 * Decrypt password-protected OOXML before ZIP extraction.
 *
 * Implementation is derived from [MS-OFFCRYPTO] and [MS-CFB] only.
 *
 * @see https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/
 */

import { decryptAgileEncryptedPackage } from "./agileDecryption";
import {
  COMPOUND_FILE_CONTENTS,
  compoundFileContents,
  readEncryptedPackageStreams,
} from "./compoundFile";
import {
  detectDocxContainerType,
  DOCX_CONTAINER_TYPES,
} from "./containerFormat";
import { toArrayBuffer } from "./cryptoBytes";
import { parseAgileEncryptionInfo } from "./encryptionInfo";
import {
  DOCX_ENCRYPTION_ERROR_CODES,
  DocxEncryptionError,
  LEGACY_CONTAINER_MESSAGE,
} from "./errors";

export type DecryptDocxOptions = {
  /** Password for Agile-encrypted .docx files (Office 2010+). */
  password?: string | undefined;
};

export type DecryptDocxResult = {
  /** Plaintext OOXML ZIP bytes, or the original buffer when unencrypted. */
  data: ArrayBuffer;
  /** True when the input was an encrypted CFB container and decryption ran. */
  wasEncrypted: boolean;
};

const assertZipPayload = (bytes: Uint8Array): void => {
  if (detectDocxContainerType(bytes) !== DOCX_CONTAINER_TYPES.ZIP) {
    throw new DocxEncryptionError({
      code: DOCX_ENCRYPTION_ERROR_CODES.DECRYPTION_FAILED,
      message:
        "Decrypted output is not a valid ZIP archive — the file may be corrupt",
    });
  }
};

/**
 * Decrypt a password-protected `.docx` when needed, or return the input unchanged.
 *
 * Supports Agile Encryption (Office 2010+). Standard Encryption and legacy RC4
 * are rejected with `DOCX_ENCRYPTION_UNSUPPORTED`.
 *
 * Save produces a standard unencrypted OOXML ZIP; folio does not re-encrypt on export.
 */
export const decryptDocxIfNeeded = (
  data: ArrayBuffer | Uint8Array,
  options: DecryptDocxOptions = {},
): Promise<DecryptDocxResult> => decryptPackage(data, options);

const MAX_DESCRIPTOR_BYTES = 1024 * 1024;
const MAX_PASSWORD_UNITS = 32768;
const LENGTH_BYTES = 8;

/** The editor can bound work without changing the general reader's API. */
export const decryptPackage = async (
  data: ArrayBuffer | Uint8Array,
  options: DecryptDocxOptions & { checkBudget?: () => void },
): Promise<DecryptDocxResult> => {
  const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
  const container = detectDocxContainerType(bytes);

  if (container === DOCX_CONTAINER_TYPES.ZIP) {
    return { data: toArrayBuffer(bytes), wasEncrypted: false };
  }

  if (container !== DOCX_CONTAINER_TYPES.CFB) {
    throw new DocxEncryptionError({
      code: DOCX_ENCRYPTION_ERROR_CODES.DECRYPTION_FAILED,
      message:
        "Unrecognized file format — expected a .docx (ZIP) or encrypted .docx (OLE/CFB)",
    });
  }

  const contents = compoundFileContents(bytes);
  if (
    contents === COMPOUND_FILE_CONTENTS.unreadable &&
    options.checkBudget !== undefined
  )
    throw new DocxEncryptionError({
      code: DOCX_ENCRYPTION_ERROR_CODES.DECRYPTION_FAILED,
      message: "Unreadable compound file.",
    });
  if (contents === COMPOUND_FILE_CONTENTS.otherFormat) {
    throw new DocxEncryptionError({
      code: DOCX_ENCRYPTION_ERROR_CODES.LEGACY_FORMAT,
      message: LEGACY_CONTAINER_MESSAGE,
    });
  }

  if (options.password == null) {
    throw new DocxEncryptionError({
      code: DOCX_ENCRYPTION_ERROR_CODES.PASSWORD_REQUIRED,
      message:
        "This document is password-protected. A password is required to open it.",
    });
  }

  let streams;
  try {
    streams = readEncryptedPackageStreams(
      bytes,
      options.checkBudget ? MAX_DESCRIPTOR_BYTES : undefined,
    );
  } catch (cause) {
    if (cause instanceof DocxEncryptionError) throw cause;
    throw new DocxEncryptionError({
      code: DOCX_ENCRYPTION_ERROR_CODES.DECRYPTION_FAILED,
      message: "Failed to read encrypted OOXML streams",
      cause,
    });
  }

  if (options.checkBudget !== undefined) {
    const { encryptedPackage } = streams;
    if (options.password.length > MAX_PASSWORD_UNITS)
      throw new DocxEncryptionError({
        code: DOCX_ENCRYPTION_ERROR_CODES.RESOURCE_LIMIT,
        message: "Protected document exceeds opening limits.",
      });
    if (
      encryptedPackage.length < LENGTH_BYTES ||
      new DataView(
        encryptedPackage.buffer,
        encryptedPackage.byteOffset,
        LENGTH_BYTES,
      ).getBigUint64(0, true) > BigInt(encryptedPackage.length - LENGTH_BYTES)
    )
      throw new DocxEncryptionError({
        code: DOCX_ENCRYPTION_ERROR_CODES.DECRYPTION_FAILED,
        message: "Invalid encrypted package size.",
      });
  }
  const descriptor = parseAgileEncryptionInfo(
    streams.encryptionInfo,
    options.checkBudget ? "editor" : "headless",
  );
  const decryptedZip = await decryptAgileEncryptedPackage(
    options.password,
    descriptor.material,
    streams.encryptedPackage,
    options.checkBudget,
  );
  assertZipPayload(decryptedZip);

  return { data: toArrayBuffer(decryptedZip), wasEncrypted: true };
};

/** Open a `.docx` buffer for parsing: decrypt when encrypted, then return the ZIP bytes. */
export const openDocxBuffer = async (
  data: ArrayBuffer | Uint8Array,
  options: DecryptDocxOptions = {},
): Promise<ArrayBuffer> => (await decryptDocxIfNeeded(data, options)).data;
