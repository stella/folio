/** Package reads under the DOCX archive policy. */

import { ZipArchive } from "@stll/docx-core/zip";

import {
  DOCX_ZIP_READ_OPTIONS,
  readDocxZip,
} from "../../packages/core/src/docx/archiveInflation";

export const packagePaths = async (bytes: ArrayBuffer): Promise<string[]> =>
  (await readDocxZip(bytes)).paths();

export const packageEntries = async (bytes: ArrayBuffer): Promise<number> =>
  (await ZipArchive.read(bytes, DOCX_ZIP_READ_OPTIONS)).entries().length;
