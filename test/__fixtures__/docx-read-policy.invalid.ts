/** Deliberate violations: package reads outside the DOCX archive policy. */

import { ZipArchive } from "@stll/docx-core/zip";

export const packagePaths = async (bytes: ArrayBuffer): Promise<string[]> =>
  (await ZipArchive.read(bytes)).paths();

export const boundedPaths = async (bytes: ArrayBuffer): Promise<string[]> =>
  (await ZipArchive.read(bytes, { limits: { maxEntries: 10 } })).paths();

export const directoryPaths = (bytes: ArrayBuffer): string[] => {
  const read = ZipArchive.readDirectory(bytes);
  return read.isOk() ? read.value.paths() : [];
};
