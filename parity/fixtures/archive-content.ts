import { ZipArchive } from "@stll/docx-core/zip";

type ArchiveEntryContent = {
  readonly path: string;
  readonly modified: number;
  readonly bytes: Uint8Array;
};

/**
 * A DOCX fixture's entries in archive order, inflated. Committed fixtures are
 * compared by content rather than by archive bytes: deflate output may differ
 * between runtime versions for the same input.
 */
export const archiveContent = async (
  bytes: Uint8Array,
): Promise<readonly ArchiveEntryContent[]> => {
  const archive = await ZipArchive.read(bytes);
  return Promise.all(
    archive.entries().map(async (entry) => ({
      path: entry.path,
      modified: entry.modified.getTime(),
      bytes: await entry.bytes(),
    })),
  );
};

/** Whether two DOCX fixtures hold the same entries, in order, with the same timestamps and bytes. */
export const sameArchiveContent = async (
  left: Uint8Array,
  right: Uint8Array,
): Promise<boolean> =>
  Bun.deepEquals(await archiveContent(left), await archiveContent(right));
