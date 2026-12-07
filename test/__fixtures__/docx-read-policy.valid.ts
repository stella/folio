/** Package reads under the DOCX archive policy. */

import {
  readDocxPackage,
  readDocxPackageDirectory,
  readDocxZip,
} from "@stll/docx-core/zip";

export const packagePaths = async (bytes: ArrayBuffer): Promise<string[]> =>
  (await readDocxZip(bytes)).paths();

export const boundedPaths = async (bytes: ArrayBuffer): Promise<string[]> =>
  (await readDocxPackage(bytes, { limits: { maxEntries: 10 } })).zip.paths();

export const directoryPaths = (bytes: ArrayBuffer): string[] => {
  const read = readDocxPackageDirectory(bytes);
  return read.isOk() ? read.value.zip.paths() : [];
};
