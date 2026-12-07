/** Deliberate violation: a package read under the archive reader's generic limits. */

import { ZipArchive } from "@stll/docx-core/zip";

export const packagePaths = async (bytes: ArrayBuffer): Promise<string[]> =>
  (await ZipArchive.read(bytes)).paths();
