import { Result } from "better-result";

import {
  assertXmlResourceLimits,
  createXmlPackageBudget,
  FOLIO_XML_RESOURCE_LIMITS,
  type XmlPackageBudget,
  type XmlResourceLimits,
} from "@stll/docx-core/xml/limits";
/**
 * DOCX Unzipper
 *
 * Extracts all files from a DOCX ZIP archive and organizes them
 * into a structured format for further processing.
 *
 * A DOCX file is a ZIP archive containing:
 * - [Content_Types].xml - Content type declarations
 * - word/document.xml - Main document content
 * - word/styles.xml - Style definitions
 * - word/theme/theme1.xml - Theme colors and fonts
 * - word/numbering.xml - List/numbering definitions
 * - word/fontTable.xml - Font declarations
 * - word/settings.xml - Document settings
 * - word/webSettings.xml - Web settings
 * - word/header*.xml - Header content
 * - word/footer*.xml - Footer content
 * - word/footnotes.xml - Footnotes
 * - word/endnotes.xml - Endnotes
 * - word/media/* - Embedded images and media
 * - word/_rels/document.xml.rels - Relationships
 * - _rels/.rels - Package relationships
 * - docProps/core.xml - Core properties
 * - docProps/app.xml - Application properties
 */
import {
  ZipArchive,
  type ZipEntry,
  ZipError,
  type ZipReadOptions,
} from "@stll/docx-core/zip";

import { bytesToDataUrl } from "../utils/base64";
import {
  DOCX_COMPRESSION_RATIO_GRACE_BYTES,
  DOCX_MAX_COMPRESSION_RATIO,
  DOCX_MAX_ENTRIES,
  DOCX_MAX_INPUT_BYTES,
  DOCX_MAX_TOTAL_BYTES,
  isRatioBoundedPart,
} from "./archiveInflation";
import {
  detectDocxContainerType,
  DOCX_CONTAINER_TYPES,
} from "./encryption/containerFormat";
import { openDocxBuffer } from "./encryption/openEncryptedDocx";
import { moveMainDocumentToStandardPath } from "./mainDocumentPart";
import { detectRasterMimeType, RASTER_MIME_TYPES } from "./rasterMime";
import { decodeXmlBytes } from "./xmlEncoding";

/**
 * Why the unzip refused a package: it passed a resource bound (size, entry
 * count, compression ratio, a size it lied about), or it names an entry
 * outside the package.
 */
export type DocxSecurityReason = "resource-limit" | "unsafe-entry-path";

export class DocxSecurityError extends Error {
  readonly reason: DocxSecurityReason;

  constructor(message: string, reason: DocxSecurityReason) {
    super(message);
    this.name = "DocxSecurityError";
    this.reason = reason;
  }
}

export type DocxUnzipLimits = {
  maxInputBytes: number;
  maxFiles: number;
  /**
   * Inflated bytes allowed in one XML part.
   *
   * A byte ceiling bounds the markup, not what parsing it allocates: a parsed
   * tree costs 3x to 15x the part's bytes, and the cheapest element to write
   * is the most expensive per byte. Use `maxXmlElementsPerPart` and the
   * package bounds to cap memory; this one caps text-dominated parts, where
   * bytes and cost do track each other.
   */
  maxXmlBytes: number;
  maxMediaBytes: number;
  maxFontBytes: number;
  /**
   * Inflated bytes allowed across every entry in the package.
   *
   * Same caveat as `maxXmlBytes`: this is a ceiling on what passes through
   * memory as bytes, not on what the parsed structure retains.
   */
  maxTotalUncompressedBytes: number;
  /**
   * Inflated bytes allowed per compressed byte, for each markup or text entry
   * and for the package as a whole. Binary entries are bounded by the byte
   * limits and the package ratio only, and entries and packages under 4 MiB
   * inflated are exempt.
   */
  maxCompressionRatio: number;
  /** Elements allowed in one XML part, counted before any tree is built. */
  maxXmlElementsPerPart: number;
  /** Attributes allowed in one XML part, counted before any tree is built. */
  maxXmlAttributesPerPart: number;
  /** Elements allowed across every XML part in the package. */
  maxXmlElementsPerPackage: number;
  /** Attributes allowed across every XML part in the package. */
  maxXmlAttributesPerPackage: number;
  allowedMediaMimeTypes: ReadonlySet<string>;
};

const DEFAULT_ALLOWED_MEDIA_MIME_TYPES = new Set([
  ...RASTER_MIME_TYPES,
  // EMF/WMF: browsers cannot render metafiles natively, but Word stores
  // header logos and OLE previews this way. Load when the byte signature
  // validates so the parser can extract an embedded PNG/JPEG raster.
  "image/x-emf",
  "image/x-wmf",
]);

const PRESERVABLE_MEDIA_MIME_TYPES = new Set([
  ...DEFAULT_ALLOWED_MEDIA_MIME_TYPES,
  "image/svg+xml",
  "image/x-wmf",
  "image/x-emf",
]);

const MEBIBYTE = 1024 * 1024;

const DEFAULT_UNZIP_LIMITS: DocxUnzipLimits = {
  maxInputBytes: DOCX_MAX_INPUT_BYTES,
  maxFiles: DOCX_MAX_ENTRIES,
  maxXmlBytes: FOLIO_XML_RESOURCE_LIMITS.maxBytes,
  maxMediaBytes: 25 * MEBIBYTE,
  maxFontBytes: 10 * MEBIBYTE,
  maxTotalUncompressedBytes: DOCX_MAX_TOTAL_BYTES,
  maxCompressionRatio: DOCX_MAX_COMPRESSION_RATIO,
  maxXmlElementsPerPart: FOLIO_XML_RESOURCE_LIMITS.maxElementsPerPart,
  maxXmlAttributesPerPart: FOLIO_XML_RESOURCE_LIMITS.maxAttributesPerPart,
  maxXmlElementsPerPackage: FOLIO_XML_RESOURCE_LIMITS.maxElementsPerPackage,
  maxXmlAttributesPerPackage: FOLIO_XML_RESOURCE_LIMITS.maxAttributesPerPackage,
  allowedMediaMimeTypes: DEFAULT_ALLOWED_MEDIA_MIME_TYPES,
};

/** The XML bounds an unzip enforces, in the shape the preflight takes. */
const xmlResourceLimitsFor = (limits: DocxUnzipLimits): XmlResourceLimits => ({
  maxBytes: limits.maxXmlBytes,
  maxDepth: FOLIO_XML_RESOURCE_LIMITS.maxDepth,
  maxElementsPerPart: limits.maxXmlElementsPerPart,
  maxAttributesPerPart: limits.maxXmlAttributesPerPart,
  maxElementsPerPackage: limits.maxXmlElementsPerPackage,
  maxAttributesPerPackage: limits.maxXmlAttributesPerPackage,
});

const PARSED_XML_PARTS = new Set([
  "[content_types].xml",
  "_rels/.rels",
  "docprops/app.xml",
  "docprops/core.xml",
  "docprops/custom.xml",
  "word/_rels/document.xml.rels",
  "word/_rels/fonttable.xml.rels",
  "word/comments.xml",
  "word/commentsextended.xml",
  "word/commentsextensible.xml",
  "word/document.xml",
  "word/endnotes.xml",
  "word/fonttable.xml",
  "word/footnotes.xml",
  "word/numbering.xml",
  "word/settings.xml",
  "word/styles.xml",
  "word/theme/theme1.xml",
]);

const shouldExtractXmlPart = (path: string): boolean =>
  PARSED_XML_PARTS.has(path) || path.startsWith("word/");

export type DocxUnzipOptions = Partial<
  Omit<DocxUnzipLimits, "allowedMediaMimeTypes">
> & {
  allowedMediaMimeTypes?: Iterable<string>;
  /** Extract every XML part into allXml instead of only parts used by the parser. */
  extractAllXml?: boolean;
  /** Password for Agile-encrypted .docx files (Office 2010+). */
  password?: string | undefined;
};

type PartialDocxUnzipLimits = DocxUnzipOptions;

type LoadedZip = {
  zip: ZipArchive;
  buffer: ArrayBuffer;
};

type CentralDirectoryInfo = {
  offset: number;
  size: number;
};

type ExtractedEntry =
  | {
      type: "xml";
      path: string;
      lowerPath: string;
      content: string;
    }
  | {
      type: "media";
      path: string;
      mimeType: string;
      content: ArrayBuffer;
    }
  | {
      type: "font";
      path: string;
      content: ArrayBuffer;
    };

const ZIP_END_OF_CENTRAL_DIRECTORY_SIGNATURE = 0x06_05_4b_50;
const ZIP_CENTRAL_DIRECTORY_FILE_HEADER_SIGNATURE = 0x02_01_4b_50;
const ZIP_END_OF_CENTRAL_DIRECTORY_SIZE = 22;
const ZIP_END_OF_CENTRAL_DIRECTORY_WITH_COUNTS_SIZE = 12;
const ZIP_CENTRAL_DIRECTORY_FILE_HEADER_SIZE = 46;

/**
 * Raw extracted content from a DOCX file
 */
export type RawDocxContent = {
  // Main document
  documentXml: string | null;

  // Styles and formatting
  stylesXml: string | null;
  themeXml: string | null;
  numberingXml: string | null;
  fontTableXml: string | null;
  settingsXml: string | null;
  webSettingsXml: string | null;

  // Headers and footers (keyed by filename, e.g., "header1.xml")
  headers: Map<string, string>;
  footers: Map<string, string>;

  // Footnotes and endnotes
  footnotesXml: string | null;
  endnotesXml: string | null;

  // Comments
  commentsXml: string | null;
  // commentsExtensible.xml (w16cex, Word 2016+) carries UTC timestamps via
  // `w16cex:dateUtc`. Different file with a different schema from
  // commentsExtended.xml, even though the names look similar.
  commentsExtensibleXml: string | null;
  // commentsExtended.xml (w15, Word 2013+) carries reply-thread parent
  // links via `w15:paraIdParent` and the resolved/done state via
  // `w15:done`. Needed to reconstruct comment reply threads on import.
  commentsExtendedXml: string | null;

  // Relationships
  documentRels: string | null;
  packageRels: string | null;

  // Content types
  contentTypesXml: string | null;

  // Document properties
  corePropsXml: string | null;
  appPropsXml: string | null;
  customPropsXml: string | null;

  // Media files (images, etc.) - keyed by path, e.g., "word/media/image1.png"
  media: Map<string, ArrayBuffer>;

  // Embedded fonts - keyed by path
  fonts: Map<string, ArrayBuffer>;

  // All XML files (for any we might have missed)
  allXml: Map<string, string>;

  // Original ZIP for round-trip preservation
  originalZip: ZipArchive;

  // Original buffer for round-trip
  originalBuffer: ArrayBuffer;

  // Non-fatal extraction warnings. The original ZIP remains available for
  // round-trip preservation when optional payloads are skipped.
  warnings: string[];

  /** True when the input was a password-protected CFB container. */
  wasEncrypted: boolean;
};

/** How {@link unzipDocx} treats the parts it does not extract. */
export type UnzipDocxBehavior = {
  /**
   * Inflate every part the unzip does not extract, within its declared size,
   * so a later read of the returned package can trust that size. Callers
   * that discard the package after reading the extracted parts can skip it.
   * Defaults to `true`.
   */
  verifyUnreadEntries?: boolean;
};

/** Entries inflated at once; the rest wait for a slot. */
const EXTRACTION_CONCURRENCY = 6;

/**
 * Extract all content from a DOCX file
 *
 * @param buffer - DOCX file as ArrayBuffer
 * @returns Promise resolving to extracted content
 */
export async function unzipDocx(
  buffer: ArrayBuffer,
  options: DocxUnzipOptions = {},
  { verifyUnreadEntries = true }: UnzipDocxBehavior = {},
): Promise<RawDocxContent> {
  const limits = createUnzipLimits(options);
  if (buffer.byteLength > limits.maxInputBytes) {
    throw new DocxSecurityError(
      "DOCX file exceeds the maximum allowed size",
      "resource-limit",
    );
  }

  const containerType = detectDocxContainerType(buffer);
  const zipBuffer =
    containerType === DOCX_CONTAINER_TYPES.ZIP
      ? buffer
      : await openDocxBuffer(buffer, { password: options.password });
  if (zipBuffer.byteLength > limits.maxInputBytes) {
    throw new DocxSecurityError(
      "DOCX file exceeds the maximum allowed size",
      "resource-limit",
    );
  }

  const wasEncrypted = containerType === DOCX_CONTAINER_TYPES.CFB;
  const loaded = await loadDocxZip(zipBuffer, limits);
  if (await moveMainDocumentToStandardPath(loaded.zip)) {
    // Whatever later reads the original package reads it from here too.
    loaded.buffer = (await loaded.zip.generate()).slice().buffer;
  }
  if (loaded.buffer.byteLength > limits.maxInputBytes) {
    throw new DocxSecurityError(
      "DOCX file exceeds the maximum allowed size",
      "resource-limit",
    );
  }

  const { zip } = loaded;
  const entries = zip.entries();

  if (entries.length > limits.maxFiles) {
    throw new DocxSecurityError(
      "DOCX file contains too many entries",
      "resource-limit",
    );
  }

  const content: RawDocxContent = {
    documentXml: null,
    stylesXml: null,
    themeXml: null,
    numberingXml: null,
    fontTableXml: null,
    settingsXml: null,
    webSettingsXml: null,
    headers: new Map(),
    footers: new Map(),
    footnotesXml: null,
    endnotesXml: null,
    commentsXml: null,
    commentsExtensibleXml: null,
    commentsExtendedXml: null,
    documentRels: null,
    packageRels: null,
    contentTypesXml: null,
    corePropsXml: null,
    appPropsXml: null,
    customPropsXml: null,
    media: new Map(),
    fonts: new Map(),
    allXml: new Map(),
    originalZip: zip,
    originalBuffer: loaded.buffer,
    warnings: [],
    wasEncrypted,
  };

  const extractionTasks: (() => Promise<ExtractedEntry | null>)[] = [];

  // The archive's declared sizes passed the package limits when it was read,
  // and every inflation stops at its entry's declared size. A part this
  // parser never reads is still inflated once here, so a part whose data does
  // not match its declared size is refused now rather than at a later save
  // or lazy read.
  const verifyEntry = (file: ZipEntry) => {
    if (!verifyUnreadEntries) {
      return;
    }
    extractionTasks.push(async () => {
      await verifyEntryData(file);
      return null;
    });
  };

  // Validate the complete package before decompressing accepted entries. The
  // extraction tasks are started only after validation completes so an early
  // security rejection cannot leave unobserved decompression promises running.
  for (const file of entries) {
    const { path, size: declaredSize } = file;
    if (!isParsedDocxEntry(path)) {
      verifyEntry(file);
      continue;
    }

    const lowerPath = path.toLowerCase();

    // Determine file type and extract
    if (lowerPath.endsWith(".xml") || lowerPath.endsWith(".rels")) {
      assertEntrySize(path, declaredSize, limits.maxXmlBytes);
      if (options.extractAllXml === false && !shouldExtractXmlPart(lowerPath)) {
        verifyEntry(file);
        continue;
      }
      extractionTasks.push(async () => ({
        type: "xml",
        path,
        lowerPath,
        content: decodeXmlBytes(await readEntry(file)),
      }));
    } else if (lowerPath.startsWith("word/media/")) {
      // Media files (images, etc.)
      const mimeType = getMediaMimeType(path);
      if (!limits.allowedMediaMimeTypes.has(mimeType)) {
        verifyEntry(file);
        continue;
      }
      if (isEntryTooLarge(declaredSize, limits.maxMediaBytes)) {
        content.warnings.push(
          `Skipped oversized media file: ${path}; original entry preserved for round-trip.`,
        );
        verifyEntry(file);
        continue;
      }
      extractionTasks.push(async () => {
        const binaryContent = (await readEntry(file)).buffer;
        const effectiveMimeType = RASTER_MIME_TYPES.has(mimeType)
          ? detectRasterMimeType(binaryContent)
          : mimeType;
        if (
          !effectiveMimeType ||
          !limits.allowedMediaMimeTypes.has(effectiveMimeType) ||
          !isMediaContentAllowed(binaryContent, effectiveMimeType)
        ) {
          return null;
        }
        return {
          type: "media",
          path,
          mimeType: effectiveMimeType,
          content: binaryContent,
        };
      });
    } else if (lowerPath.startsWith("word/fonts/")) {
      // Embedded fonts are optional for editing and original ZIP preservation.
      // Skip oversized fonts instead of rejecting otherwise readable documents.
      if (isEntryTooLarge(declaredSize, limits.maxFontBytes)) {
        verifyEntry(file);
        continue;
      }
      extractionTasks.push(async () => ({
        type: "font",
        path,
        content: (await readEntry(file)).buffer,
      }));
    } else {
      verifyEntry(file);
    }
  }

  const xmlBudget = createXmlPackageBudget();
  for (const extracted of await runExtractionTasks(extractionTasks)) {
    if (!extracted) {
      continue;
    }
    if (extracted.type === "xml") {
      assignXmlContent(content, extracted, limits, xmlBudget);
      continue;
    }
    if (extracted.type === "media") {
      content.media.set(extracted.path, extracted.content);
      continue;
    }
    content.fonts.set(extracted.path, extracted.content);
  }

  return content;
}

/** Keep extracted projections and the source ZIP aligned after parser normalization. */
export const replaceRawDocxXmlParts = async (
  content: RawDocxContent,
  parts: ReadonlyMap<string, string>,
): Promise<void> => {
  let identitiesChanged = false;
  for (const [path, xmlContent] of parts) {
    if (content.allXml.get(path) === xmlContent) continue;
    indexXmlContent(content, {
      type: "xml",
      path,
      lowerPath: path.toLowerCase(),
      content: xmlContent,
    });
    content.originalZip.set(path, xmlContent);
    identitiesChanged = true;
  }
  if (identitiesChanged) {
    // Import needs a consistent baseline immediately; use fast compression
    // for repaired entries while untouched entries pass through.
    content.originalBuffer = (
      await content.originalZip.generate({ level: 1 })
    ).buffer;
  }
};

/**
 * Preflight every XML part the unzip retains, not a named few.
 *
 * Naming the parts to bound is the bug: `word/document.xml`, `word/styles.xml`
 * and `word/numbering.xml` were counted, and headers, footers, footnotes,
 * endnotes, comments and every other `word/*.xml` part were parsed into trees
 * unbounded. Bounding the reader instead of the part list means a part added
 * later is bounded by construction, and the package budget makes the ceiling
 * the package's rather than each part's.
 */
function assignXmlContent(
  content: RawDocxContent,
  {
    path,
    lowerPath,
    content: xmlContent,
  }: Extract<ExtractedEntry, { type: "xml" }>,
  limits: DocxUnzipLimits,
  budget: XmlPackageBudget,
): void {
  assertXmlResourceLimits({
    xml: xmlContent,
    limits: xmlResourceLimitsFor(limits),
    partPath: path,
    budget,
  });

  indexXmlContent(content, {
    type: "xml",
    path,
    lowerPath,
    content: xmlContent,
  });
}

const indexXmlContent = (
  content: RawDocxContent,
  {
    path,
    lowerPath,
    content: xmlContent,
  }: Extract<ExtractedEntry, { type: "xml" }>,
): void => {
  content.allXml.set(path, xmlContent);

  if (lowerPath === "word/document.xml") {
    content.documentXml = xmlContent;
  } else if (lowerPath === "word/styles.xml") {
    content.stylesXml = xmlContent;
  } else if (lowerPath === "word/theme/theme1.xml") {
    content.themeXml = xmlContent;
  } else if (lowerPath === "word/numbering.xml") {
    content.numberingXml = xmlContent;
  } else if (lowerPath === "word/fonttable.xml") {
    content.fontTableXml = xmlContent;
  } else if (lowerPath === "word/settings.xml") {
    content.settingsXml = xmlContent;
  } else if (lowerPath === "word/websettings.xml") {
    content.webSettingsXml = xmlContent;
  } else if (lowerPath === "word/footnotes.xml") {
    content.footnotesXml = xmlContent;
  } else if (lowerPath === "word/endnotes.xml") {
    content.endnotesXml = xmlContent;
  } else if (lowerPath === "word/comments.xml") {
    content.commentsXml = xmlContent;
  } else if (lowerPath === "word/commentsextensible.xml") {
    content.commentsExtensibleXml = xmlContent;
  } else if (lowerPath === "word/commentsextended.xml") {
    content.commentsExtendedXml = xmlContent;
  } else if (lowerPath === "word/_rels/document.xml.rels") {
    content.documentRels = xmlContent;
  } else if (lowerPath === "_rels/.rels") {
    content.packageRels = xmlContent;
  } else if (lowerPath === "[content_types].xml") {
    content.contentTypesXml = xmlContent;
  } else if (lowerPath === "docprops/core.xml") {
    content.corePropsXml = xmlContent;
  } else if (lowerPath === "docprops/app.xml") {
    content.appPropsXml = xmlContent;
  } else if (lowerPath === "docprops/custom.xml") {
    content.customPropsXml = xmlContent;
  } else if (/^word\/header[^/]*\.xml$/u.test(lowerPath)) {
    const filename = path.split("/").pop() || path;
    content.headers.set(filename, xmlContent);
  } else if (/^word\/footer[^/]*\.xml$/u.test(lowerPath)) {
    const filename = path.split("/").pop() || path;
    content.footers.set(filename, xmlContent);
  }
};

/** The error the unzip reports for an archive or entry the reader refused. */
function docxErrorFor(error: ZipError): Error {
  const path = error.path ?? "";
  switch (error.reason) {
    case "declared-size-exceeded":
      return new DocxSecurityError(
        `DOCX entry inflates past its declared size: ${path}`,
        "resource-limit",
      );
    case "compression-ratio":
      return new DocxSecurityError(
        error.path === undefined
          ? "DOCX file exceeds the maximum compression ratio"
          : `DOCX entry exceeds the maximum compression ratio: ${path}`,
        "resource-limit",
      );
    case "too-many-entries":
      return new DocxSecurityError(
        "DOCX file contains too many entries",
        "resource-limit",
      );
    case "entry-too-large":
    case "total-too-large":
      return new DocxSecurityError(
        "DOCX file expands beyond the maximum allowed size",
        "resource-limit",
      );
    case "invalid-entry-name":
      return new DocxSecurityError(
        "DOCX file contains an unsafe entry path",
        "unsafe-entry-path",
      );
    case "malformed":
    case "unsupported":
    case "duplicate-entry":
    case "corrupt-entry":
      return error;
  }
}

const rethrowRead = (error: unknown): never => {
  throw error instanceof ZipError ? docxErrorFor(error) : error;
};

/** An extracted entry's bytes; inflation stops at its declared size. */
async function readEntry(file: ZipEntry): Promise<Uint8Array<ArrayBuffer>> {
  const read = await Result.tryPromise({
    try: async () => await file.bytes(),
    catch: (cause) => cause,
  });
  return Result.isOk(read) ? read.value : rethrowRead(read.error);
}

/**
 * Inflate an entry without keeping it, to bound what a later read of it can
 * produce. Data past the declared size refuses the package. A corrupt entry
 * does not: it was never going to be read here, a later read fails the same
 * way, and refusing the whole document over a part folio does not model
 * would be a regression.
 */
async function verifyEntryData(file: ZipEntry): Promise<void> {
  const read = await Result.tryPromise({
    try: async () => await file.bytes(),
    catch: (cause) => cause,
  });
  if (Result.isOk(read)) {
    return;
  }
  const error = read.error;
  if (
    !(error instanceof ZipError) ||
    error.reason === "declared-size-exceeded"
  ) {
    rethrowRead(error);
  }
}

/**
 * Run extraction tasks a few at a time, in order, keeping their results in
 * task order. The first failure leaves the queued tasks unstarted.
 */
async function runExtractionTasks(
  tasks: readonly (() => Promise<ExtractedEntry | null>)[],
): Promise<(ExtractedEntry | null)[]> {
  const results: (ExtractedEntry | null)[] = Array.from(
    { length: tasks.length },
    () => null,
  );
  let next = 0;
  let aborted = false;
  const worker = async (): Promise<void> => {
    while (next < tasks.length && !aborted) {
      const index = next;
      next += 1;
      const task = tasks[index];
      if (!task) {
        return;
      }
      // oxlint-disable-next-line no-await-in-loop -- each worker runs its share of the queue one task at a time
      const result = await Result.tryPromise({
        try: async () => await task(),
        catch: (cause) => cause,
      });
      if (Result.isError(result)) {
        aborted = true;
        throw result.error;
      }
      results[index] = result.value;
    }
  };
  await Promise.all(
    Array.from(
      { length: Math.min(EXTRACTION_CONCURRENCY, tasks.length) },
      async () => await worker(),
    ),
  );
  return results;
}

/** Package limits as the archive reader enforces them. */
const zipReadOptionsFor = (limits: DocxUnzipLimits): ZipReadOptions => ({
  limits: {
    // Directory records count as records but not as files; this bound leaves
    // room for one per file, and `maxFiles` is checked on the files below.
    maxEntries: limits.maxFiles * 2,
    maxEntryBytes: limits.maxTotalUncompressedBytes,
    maxTotalBytes: limits.maxTotalUncompressedBytes,
    maxCompressionRatio: limits.maxCompressionRatio,
    compressionRatioGraceBytes: DOCX_COMPRESSION_RATIO_GRACE_BYTES,
  },
  // Binary parts can compress like a run of one byte; the byte limits and the
  // package-wide ratio bound them.
  isCompressionRatioExempt: (path) => !isRatioBoundedPart(path),
});

async function loadDocxZip(
  buffer: ArrayBuffer,
  limits: DocxUnzipLimits,
): Promise<LoadedZip> {
  const options = zipReadOptionsFor(limits);
  const read = await Result.tryPromise({
    try: async () => await ZipArchive.read(buffer, options),
    catch: (cause) => cause,
  });
  if (Result.isOk(read)) {
    return { zip: read.value, buffer };
  }
  const error = read.error;
  if (!(error instanceof ZipError) || error.reason !== "malformed") {
    return rethrowRead(error);
  }
  const repairedBuffer = repairTruncatedEndOfCentralDirectory(
    buffer,
    limits.maxFiles,
  );
  if (!repairedBuffer) {
    throw error;
  }
  const repaired = await Result.tryPromise({
    try: async () => await ZipArchive.read(repairedBuffer, options),
    catch: (cause) => cause,
  });
  if (Result.isOk(repaired)) {
    return { zip: repaired.value, buffer: repairedBuffer };
  }
  throw error;
}

function repairTruncatedEndOfCentralDirectory(
  buffer: ArrayBuffer,
  maxFiles: number,
): ArrayBuffer | null {
  const bytes = new Uint8Array(buffer);
  const view = new DataView(buffer);
  const eocdOffset = findLastSignature(
    view,
    bytes.byteLength,
    ZIP_END_OF_CENTRAL_DIRECTORY_SIGNATURE,
  );
  if (eocdOffset === -1) {
    return null;
  }

  const eocdBytes = bytes.byteLength - eocdOffset;
  if (
    eocdBytes >= ZIP_END_OF_CENTRAL_DIRECTORY_SIZE ||
    eocdBytes < ZIP_END_OF_CENTRAL_DIRECTORY_WITH_COUNTS_SIZE
  ) {
    return null;
  }

  const diskNumber = view.getUint16(eocdOffset + 4, true);
  const centralDirectoryDisk = view.getUint16(eocdOffset + 6, true);
  const diskEntryCount = view.getUint16(eocdOffset + 8, true);
  const totalEntryCount = view.getUint16(eocdOffset + 10, true);

  if (
    diskNumber !== 0 ||
    centralDirectoryDisk !== 0 ||
    diskEntryCount !== totalEntryCount ||
    totalEntryCount > maxFiles
  ) {
    return null;
  }

  const centralDirectory = findCentralDirectory(
    view,
    eocdOffset,
    totalEntryCount,
  );
  if (!centralDirectory) {
    return null;
  }

  const repaired = new Uint8Array(
    eocdOffset + ZIP_END_OF_CENTRAL_DIRECTORY_SIZE,
  );
  repaired.set(bytes.subarray(0, eocdOffset));
  const repairedView = new DataView(repaired.buffer);

  repairedView.setUint32(
    eocdOffset,
    ZIP_END_OF_CENTRAL_DIRECTORY_SIGNATURE,
    true,
  );
  repairedView.setUint16(eocdOffset + 4, 0, true);
  repairedView.setUint16(eocdOffset + 6, 0, true);
  repairedView.setUint16(eocdOffset + 8, totalEntryCount, true);
  repairedView.setUint16(eocdOffset + 10, totalEntryCount, true);
  repairedView.setUint32(eocdOffset + 12, centralDirectory.size, true);
  repairedView.setUint32(eocdOffset + 16, centralDirectory.offset, true);
  repairedView.setUint16(eocdOffset + 20, 0, true);

  return repaired.buffer;
}

function findCentralDirectory(
  view: DataView,
  eocdOffset: number,
  entryCount: number,
): CentralDirectoryInfo | null {
  for (
    let offset = 0;
    offset <= eocdOffset - ZIP_CENTRAL_DIRECTORY_FILE_HEADER_SIZE;
    offset += 1
  ) {
    if (
      view.getUint32(offset, true) !==
      ZIP_CENTRAL_DIRECTORY_FILE_HEADER_SIGNATURE
    ) {
      continue;
    }

    const parsed = parseCentralDirectoryAt(
      view,
      offset,
      eocdOffset,
      entryCount,
    );
    if (parsed) {
      return parsed;
    }
  }

  return null;
}

function parseCentralDirectoryAt(
  view: DataView,
  startOffset: number,
  eocdOffset: number,
  entryCount: number,
): CentralDirectoryInfo | null {
  let offset = startOffset;

  for (let index = 0; index < entryCount; index += 1) {
    if (
      offset + ZIP_CENTRAL_DIRECTORY_FILE_HEADER_SIZE > eocdOffset ||
      view.getUint32(offset, true) !==
        ZIP_CENTRAL_DIRECTORY_FILE_HEADER_SIGNATURE
    ) {
      return null;
    }

    const filenameLength = view.getUint16(offset + 28, true);
    const extraLength = view.getUint16(offset + 30, true);
    const commentLength = view.getUint16(offset + 32, true);
    offset +=
      ZIP_CENTRAL_DIRECTORY_FILE_HEADER_SIZE +
      filenameLength +
      extraLength +
      commentLength;
  }

  if (offset !== eocdOffset) {
    return null;
  }

  return {
    offset: startOffset,
    size: eocdOffset - startOffset,
  };
}

function findLastSignature(
  view: DataView,
  byteLength: number,
  signature: number,
): number {
  for (
    let offset = byteLength - ZIP_END_OF_CENTRAL_DIRECTORY_WITH_COUNTS_SIZE;
    offset >= 0;
    offset -= 1
  ) {
    if (view.getUint32(offset, true) === signature) {
      return offset;
    }
  }

  return -1;
}

function createUnzipLimits(options: PartialDocxUnzipLimits): DocxUnzipLimits {
  const { maxCompressionRatio } = options;
  if (
    maxCompressionRatio !== undefined &&
    (!Number.isSafeInteger(maxCompressionRatio) || maxCompressionRatio < 0)
  ) {
    throw new RangeError(
      "DOCX compression ratio limit must be a non-negative safe integer",
    );
  }
  return {
    ...DEFAULT_UNZIP_LIMITS,
    ...options,
    maxCompressionRatio:
      maxCompressionRatio ?? DEFAULT_UNZIP_LIMITS.maxCompressionRatio,
    allowedMediaMimeTypes: options.allowedMediaMimeTypes
      ? new Set(options.allowedMediaMimeTypes)
      : DEFAULT_UNZIP_LIMITS.allowedMediaMimeTypes,
  };
}

function isSafeDocxPath(path: string): boolean {
  if (!path || path.startsWith("/") || path.includes("\\")) {
    return false;
  }
  return !path.split("/").some((part) => part === "..");
}

/**
 * Parts folio never looks inside. A macro project and an ActiveX control carry
 * code; folio models neither, so it reads neither — not into the document
 * model, not even into the raw XML map. The save path carries them anyway,
 * straight from the source archive, which is what keeps a `.docm` a `.docm`.
 */
const UNINTERPRETED_PART_NAMES = new Set([
  "word/vbaproject.bin",
  "word/vbadata.xml",
]);

const isUninterpretedPart = (lowerPath: string): boolean =>
  UNINTERPRETED_PART_NAMES.has(lowerPath) ||
  lowerPath.startsWith("word/activex/");

/**
 * Whether this entry is one the PARSER reads into the document model. It says
 * nothing about what a save keeps: a repack hands back every part of the
 * package (see `packageParts.ts`), including the ones this returns false for.
 *
 * That asymmetry is the point. A macro project, an ActiveX control and an OLE
 * embedding are opaque bytes to folio — never decoded, never interpreted,
 * never executed — and they travel from the source archive to the saved one
 * without any code here looking inside them.
 */
function isParsedDocxEntry(path: string): boolean {
  if (!isSafeDocxPath(path)) {
    return false;
  }

  const lowerPath = path.toLowerCase();
  if (isUninterpretedPart(lowerPath)) {
    return false;
  }
  if (lowerPath.startsWith("word/media/")) {
    return PRESERVABLE_MEDIA_MIME_TYPES.has(getMediaMimeType(path));
  }

  // Word writes an optional package preview image (`docProps/thumbnail.jpeg`,
  // `.wmf`, or `.emf`) into nearly every authored file. It is plain media the
  // renderer can use, so the parser reads it like `word/media/`.
  if (lowerPath.startsWith("docprops/thumbnail.")) {
    return PRESERVABLE_MEDIA_MIME_TYPES.has(getMediaMimeType(path));
  }

  if (lowerPath.startsWith("word/fonts/")) {
    return true;
  }

  if (!(lowerPath.endsWith(".xml") || lowerPath.endsWith(".rels"))) {
    return false;
  }

  return (
    lowerPath === "[content_types].xml" ||
    lowerPath.startsWith("_rels/") ||
    lowerPath.startsWith("docprops/") ||
    lowerPath.startsWith("word/") ||
    lowerPath.startsWith("customxml/")
  );
}

function assertEntrySize(
  path: string,
  declaredSize: number,
  maxBytes: number,
): void {
  if (isEntryTooLarge(declaredSize, maxBytes)) {
    throw new DocxSecurityError(
      `DOCX entry exceeds maximum size: ${path}`,
      "resource-limit",
    );
  }
}

function isEntryTooLarge(declaredSize: number, maxBytes: number): boolean {
  return declaredSize > maxBytes;
}

function isMediaContentAllowed(data: ArrayBuffer, mimeType: string): boolean {
  if (RASTER_MIME_TYPES.has(mimeType)) {
    return detectRasterMimeType(data) === mimeType;
  }
  const bytes = new Uint8Array(data);
  switch (mimeType) {
    case "image/x-emf":
    case "image/emf":
      return (
        bytes.length >= 44 &&
        bytes[0] === 1 &&
        bytes[40] === 0x20 &&
        bytes[41] === 0x45 &&
        bytes[42] === 0x4d &&
        bytes[43] === 0x46
      );
    case "image/x-wmf":
    case "image/wmf":
      return (
        bytes.length >= 4 &&
        ((bytes[0] === 0xd7 &&
          bytes[1] === 0xcd &&
          bytes[2] === 0xc6 &&
          bytes[3] === 0x9a) ||
          ((bytes[0] === 0x01 || bytes[0] === 0x02) &&
            bytes[1] === 0x00 &&
            bytes[2] === 0x09 &&
            bytes[3] === 0x00))
      );
    default:
      return false;
  }
}

/**
 * Get a list of all files in the DOCX
 *
 * @param content - Extracted DOCX content
 * @returns Array of file paths
 */
export function getFileList(content: RawDocxContent): string[] {
  const files: string[] = [];

  for (const path of content.originalZip.paths()) {
    if (isParsedDocxEntry(path)) {
      files.push(path);
    }
  }

  return files.toSorted();
}

/**
 * Get the MIME type for a media file based on extension
 *
 * @param path - File path
 * @returns MIME type string
 */
export function getMediaMimeType(path: string): string {
  const ext = path.toLowerCase().split(".").pop();

  switch (ext) {
    case "png":
      return "image/png";
    case "jpg":
    case "jpeg":
      return "image/jpeg";
    case "gif":
      return "image/gif";
    case "bmp":
      return "image/bmp";
    case "tif":
    case "tiff":
      return "image/tiff";
    case "wmf":
      return "image/x-wmf";
    case "emf":
      return "image/x-emf";
    case "svg":
      return "image/svg+xml";
    case "webp":
      return "image/webp";
    default:
      return "application/octet-stream";
  }
}

/**
 * Convert media file to data URL
 *
 * @param data - Binary data
 * @param mimeType - MIME type
 * @returns Data URL string
 */
export function mediaToDataUrl(data: ArrayBuffer, mimeType: string): string {
  return bytesToDataUrl(new Uint8Array(data), mimeType);
}

/**
 * Extract a specific file from the original ZIP
 *
 * @param content - Extracted DOCX content
 * @param path - File path within the ZIP
 * @returns File content as string or ArrayBuffer, or null if not found
 */
export function extractFile(
  content: RawDocxContent,
  path: string,
): Promise<string | ArrayBuffer | null> {
  const file = content.originalZip.entry(path);
  if (!file || !isParsedDocxEntry(path)) {
    return Promise.resolve(null);
  }

  const lowerPath = path.toLowerCase();
  if (lowerPath.endsWith(".xml") || lowerPath.endsWith(".rels")) {
    return file.bytes().then(decodeXmlBytes);
  }
  return file.arrayBuffer();
}

/**
 * Check if a file exists in the DOCX
 *
 * @param content - Extracted DOCX content
 * @param path - File path to check
 * @returns true if file exists
 */
export function hasFile(content: RawDocxContent, path: string): boolean {
  return content.originalZip.has(path);
}

/**
 * Get summary of DOCX content
 *
 * @param content - Extracted DOCX content
 * @returns Object with file counts and presence flags
 */
export function getContentSummary(content: RawDocxContent): {
  hasDocument: boolean;
  hasStyles: boolean;
  hasTheme: boolean;
  hasNumbering: boolean;
  hasFontTable: boolean;
  hasFootnotes: boolean;
  hasEndnotes: boolean;
  hasComments: boolean;
  headerCount: number;
  footerCount: number;
  mediaCount: number;
  fontCount: number;
  totalFiles: number;
} {
  return {
    hasDocument: content.documentXml !== null,
    hasStyles: content.stylesXml !== null,
    hasTheme: content.themeXml !== null,
    hasNumbering: content.numberingXml !== null,
    hasFontTable: content.fontTableXml !== null,
    hasFootnotes: content.footnotesXml !== null,
    hasEndnotes: content.endnotesXml !== null,
    hasComments: content.commentsXml !== null,
    headerCount: content.headers.size,
    footerCount: content.footers.size,
    mediaCount: content.media.size,
    fontCount: content.fonts.size,
    totalFiles: content.originalZip.paths().length,
  };
}
