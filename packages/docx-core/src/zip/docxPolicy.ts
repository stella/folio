/**
 * The archive policy for DOCX packages: one owner for every reader of a
 * package, in this package and in those built on it, so no reader admits a
 * package another refuses.
 *
 * The archive reader checks every size an archive declares before anything
 * inflates, and stops each inflation at its entry's declared size; the values
 * here are the bounds it is given.
 */
import type { ZipReadLimits } from "./read";

const MEBIBYTE = 1024 * 1024;

/** Ceiling on the bytes of the package as it arrives. */
export const DOCX_MAX_INPUT_BYTES: number = 50 * MEBIBYTE;

/** Ceiling on the entries a package holds, directory records not counted. */
export const DOCX_MAX_ENTRIES = 4096;

/** Ceiling on the inflated bytes of one entry a reader reads. */
export const DOCX_MAX_ENTRY_BYTES: number = 128 * MEBIBYTE;

/** Ceiling on the inflated bytes of every entry together. */
export const DOCX_MAX_TOTAL_BYTES: number = 250 * MEBIBYTE;

/**
 * Ceiling on inflated bytes per compressed byte.
 *
 * Document parts stay under 75:1, and parts over a mebibyte under 15:1. A
 * DEFLATE stream tops out near 1032:1, which is the shape of an entry made of
 * one repeated byte.
 */
export const DOCX_MAX_COMPRESSION_RATIO = 200;

/**
 * Inflated size below which the ratio cap does not apply: a small part can
 * compress extremely well without costing anything to hold. The byte caps
 * still apply below it.
 */
export const DOCX_COMPRESSION_RATIO_GRACE_BYTES: number = 4 * MEBIBYTE;

const RATIO_BOUNDED_EXTENSIONS: ReadonlySet<string> = new Set([
  "xml",
  "rels",
  "vml",
  "txt",
  "htm",
  "html",
  "mht",
  "mhtml",
  "rtf",
]);

/**
 * Whether the per-entry ratio cap applies to a part. Markup and text parts
 * never compress anywhere near the cap. Binary parts can: an uncompressed
 * bitmap of one colour compresses like a run of one byte. Those stay bounded
 * by the byte caps and the package-wide ratio instead.
 */
export const isRatioBoundedPart = (path: string): boolean =>
  RATIO_BOUNDED_EXTENSIONS.has(
    path.slice(path.lastIndexOf(".") + 1).toLowerCase(),
  );

/** Bounds a DOCX read applies; each omitted field takes the policy default. */
export type DocxArchiveLimits = {
  readonly maxEntries: number;
  /**
   * Inflated bytes one entry may declare. The policy default bounds an entry
   * nothing reads by the package total; {@link DOCX_MAX_ENTRY_BYTES} bounds
   * what a reader reads.
   */
  readonly maxEntryBytes: number;
  readonly maxTotalBytes: number;
  readonly maxCompressionRatio: number;
};

/** The bounds a DOCX read applies when it is given none. */
export const DOCX_ARCHIVE_LIMITS: DocxArchiveLimits = {
  maxEntries: DOCX_MAX_ENTRIES,
  maxEntryBytes: DOCX_MAX_TOTAL_BYTES,
  maxTotalBytes: DOCX_MAX_TOTAL_BYTES,
  maxCompressionRatio: DOCX_MAX_COMPRESSION_RATIO,
};

/** The archive reader's limits for a DOCX read under `limits`. */
export const docxZipReadLimits = (
  limits: DocxArchiveLimits,
): ZipReadLimits => ({
  // Directory records count as records but not as entries; this leaves room
  // for one per entry, and the entries are counted after the read.
  maxEntries: limits.maxEntries * 2,
  maxEntryBytes: limits.maxEntryBytes,
  maxTotalBytes: limits.maxTotalBytes,
  maxCompressionRatio: limits.maxCompressionRatio,
  compressionRatioGraceBytes: DOCX_COMPRESSION_RATIO_GRACE_BYTES,
});

const END_OF_CENTRAL_DIRECTORY_SIGNATURE = 0x06_05_4b_50;
const CENTRAL_DIRECTORY_HEADER_SIGNATURE = 0x02_01_4b_50;
const END_OF_CENTRAL_DIRECTORY_SIZE = 22;
/** The end record up to and including its entry counts. */
const END_OF_CENTRAL_DIRECTORY_WITH_COUNTS_SIZE = 12;
const CENTRAL_DIRECTORY_HEADER_SIZE = 46;

type CentralDirectoryRange = { offset: number; size: number };

const centralDirectoryAt = ({
  view,
  start,
  end,
  entryCount,
}: {
  view: DataView;
  start: number;
  end: number;
  entryCount: number;
}): CentralDirectoryRange | undefined => {
  let offset = start;
  for (let index = 0; index < entryCount; index += 1) {
    if (
      offset + CENTRAL_DIRECTORY_HEADER_SIZE > end ||
      view.getUint32(offset, true) !== CENTRAL_DIRECTORY_HEADER_SIGNATURE
    ) {
      return undefined;
    }
    offset +=
      CENTRAL_DIRECTORY_HEADER_SIZE +
      view.getUint16(offset + 28, true) +
      view.getUint16(offset + 30, true) +
      view.getUint16(offset + 32, true);
  }
  return offset === end ? { offset: start, size: end - start } : undefined;
};

const findCentralDirectory = (
  view: DataView,
  end: number,
  entryCount: number,
): CentralDirectoryRange | undefined => {
  for (
    let offset = 0;
    offset <= end - CENTRAL_DIRECTORY_HEADER_SIZE;
    offset += 1
  ) {
    if (view.getUint32(offset, true) !== CENTRAL_DIRECTORY_HEADER_SIGNATURE) {
      continue;
    }
    const range = centralDirectoryAt({ view, start: offset, end, entryCount });
    if (range !== undefined) return range;
  }
  return undefined;
};

const lastEndRecordOffset = (view: DataView): number => {
  for (
    let offset = view.byteLength - END_OF_CENTRAL_DIRECTORY_WITH_COUNTS_SIZE;
    offset >= 0;
    offset -= 1
  ) {
    if (view.getUint32(offset, true) === END_OF_CENTRAL_DIRECTORY_SIGNATURE) {
      return offset;
    }
  }
  return -1;
};

/**
 * An archive whose end record was cut off after its entry counts, rebuilt
 * with the end record whole, or `undefined` when the bytes are not that
 * shape: the counts must agree, fit `maxEntries`, and match a central
 * directory that ends where the end record starts.
 */
export const repairTruncatedEndOfCentralDirectory = (
  bytes: Uint8Array,
  maxEntries: number,
): Uint8Array<ArrayBuffer> | undefined => {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const end = lastEndRecordOffset(view);
  if (end === -1) return undefined;
  const endBytes = bytes.byteLength - end;
  if (
    endBytes >= END_OF_CENTRAL_DIRECTORY_SIZE ||
    endBytes < END_OF_CENTRAL_DIRECTORY_WITH_COUNTS_SIZE
  ) {
    return undefined;
  }
  const diskNumber = view.getUint16(end + 4, true);
  const directoryDisk = view.getUint16(end + 6, true);
  const diskEntryCount = view.getUint16(end + 8, true);
  const entryCount = view.getUint16(end + 10, true);
  if (
    diskNumber !== 0 ||
    directoryDisk !== 0 ||
    diskEntryCount !== entryCount ||
    entryCount > maxEntries
  ) {
    return undefined;
  }
  const directory = findCentralDirectory(view, end, entryCount);
  if (directory === undefined) return undefined;

  const repaired = new Uint8Array(end + END_OF_CENTRAL_DIRECTORY_SIZE);
  repaired.set(bytes.subarray(0, end));
  const out = new DataView(repaired.buffer);
  out.setUint32(end, END_OF_CENTRAL_DIRECTORY_SIGNATURE, true);
  out.setUint16(end + 8, entryCount, true);
  out.setUint16(end + 10, entryCount, true);
  out.setUint32(end + 12, directory.size, true);
  out.setUint32(end + 16, directory.offset, true);
  return repaired;
};
