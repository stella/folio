import {
  panic,
  Result,
  TaggedError,
  type TaggedErrorClass,
} from "better-result";

import {
  assertValidOoxmlNumericIds,
  escapeXmlText,
  validateDocxPackage,
} from "@stll/docx-core";
import {
  mintRelationshipId,
  numberingInstanceResolves,
  sectionBreaks,
  updateSectionBreaks,
} from "@stll/docx-core/model";
import {
  getXmlSourceRange,
  parseStreamingXml,
  parseStreamingXmlWithSourceRanges,
  wellFormedXmlIssues,
} from "@stll/docx-core/xml";
import {
  assertXmlResourceLimits,
  FOLIO_XML_RESOURCE_LIMITS,
  XmlResourceLimitError,
} from "@stll/docx-core/xml/limits";
import {
  decodePartText,
  ZIP_ENTRY_ORIGINS,
  ZipArchive,
  type ZipEntry,
  ZipError,
} from "@stll/docx-core/zip";

import {
  consumeTrackedSectionEndpointRemoval,
  type RemovedSectionReference,
  type TrackedSectionEndpointRemoval,
} from "../internal/sectionEndpointResolution";
import { consumeSectionReferenceResolution } from "../internal/sectionReferenceResolution";
/**
 * DOCX Repacker - Repack modified document into valid DOCX
 *
 * Takes a Document with modified content and creates a new DOCX file
 * by updating document.xml while preserving all other files from
 * the original ZIP archive.
 *
 * This ensures round-trip fidelity:
 * - Unchanged style definitions, theme1.xml and fontTable.xml pass through
 * - Media files preserved
 * - Relationships preserved
 * - Only document.xml is updated with new content
 *
 * OOXML Package Structure:
 * - [Content_Types].xml - Content type declarations
 * - _rels/.rels - Package relationships
 * - word/document.xml - Main document (modified)
 * - word/styles.xml - Styles (changed definitions patched in place)
 * - word/theme/theme1.xml - Theme (preserved)
 * - word/numbering.xml - Numbering (preserved)
 * - word/fontTable.xml - Font table (preserved)
 * - word/settings.xml - Settings (preserved)
 * - word/header*.xml - Headers (preserved)
 * - word/footer*.xml - Footers (preserved)
 * - word/footnotes.xml - Footnotes (preserved)
 * - word/endnotes.xml - Endnotes (preserved)
 * - word/media/* - Media files (preserved)
 * - word/_rels/document.xml.rels - Document relationships (preserved)
 * - docProps/* - Document properties (preserved)
 */
import type {
  BlockContent,
  Comment,
  DrawingContent,
  Endnote,
  Footnote,
  HeaderFooter,
  Hyperlink,
  Image,
  Paragraph,
  Run,
  SectionProperties,
} from "../types/content";
import type {
  Document,
  Relationship,
  Style,
  StyleDefinitions,
  Watermark,
} from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import { paragraphIndentGroups } from "../utils/paragraphFormattingMerge";
import { base64ToBytes, encodeUtf8 } from "../utils/textEncoding";
import { isAllowedExternalWatermarkImageUrl } from "../watermark";
import {
  appVersionInSchemaForm,
  normalizeAppVersionInExtendedProperties,
} from "./appVersionNormalization";
import {
  withoutExhaustedComments,
  withoutOrphanCommentRanges,
} from "./commentRangeIntegrity";
import { applyReplyThreadMarkers } from "./commentReplyMarkers";
import {
  ensureContentTypePart,
  registerContentTypeParts,
  replaceContentTypePart,
} from "./contentTypeRegistry";
import {
  headerFooterRelationshipsKey,
  publishCopiedPackageParts,
  relativeTarget,
} from "./copiedPackageParts";
import {
  type DocumentSectionFacts,
  type HeaderFooterReference,
  readDocumentSectionFacts,
} from "./documentSectionFacts";
import { normalizeDrawingIds } from "./drawingIdNormalization";
import { rebindDrawingImageRelationship } from "./drawingRelationships";
import {
  EnsureParaIdsError,
  isDigitallySignedPackage,
  planParaIdsReading,
} from "./ensureParaIds";
import { parseEndnotes, parseFootnotes } from "./footnoteParser";
import {
  getDocumentSourceBaseline,
  getDocumentSourceStyles,
} from "./headerFooterVerbatim";
import { imageExtensionOf } from "./imageExtensions";
import { readPackageForSave } from "./mainDocumentPart";
import { assertValidFolioDocumentModel } from "./modelValidation";
import { isNewDataUrlDrawing } from "./newImage";
import {
  missingNoteReferenceStyles,
  noteReferenceNeeds,
} from "./noteReferenceStyles";
import { parseNumbering } from "./numberingParser";
import { paragraphNumberingReferenceId } from "./numberingReference";
import { normalizeStyleNumberingReferences } from "./numberingReferenceNormalization";
import {
  isUnsafePackagePath,
  reconcilePackageReferences,
  removeUnsafeEntries,
} from "./packageParts";
import {
  cloneDocumentWithParagraphPropertySources,
  cloneParagraphWithPropertySource,
  copyDocumentParagraphPropertySourceContract,
} from "./paragraphPropertySource";
import {
  BLOCK_TREE_DESCENT,
  visitBlockTreeRecords,
  visitInlineContentSlots,
  visitParagraphRuns,
} from "./paragraphTraversal";
import { normalizeParaIdRangeInXmlParts } from "./paraIdRangeNormalization";
import {
  EMPTY_RELS_XML,
  relationshipAppender,
  withoutPartRelationship,
  withPartRelationship,
} from "./partRelationships";
import { isProtectedDocument, PROTECTED_READ_ONLY } from "./protectedDocument";
import { sourceWithDocumentPrefixes } from "./readForeignNamespaces";
import {
  parseRelationships,
  RELATIONSHIP_TYPES,
  relationshipsFromRoot,
  resolveRelativePath,
} from "./relsParser";
import { removeResolvedHeaderFooterParts } from "./removeHeaderFooterParts";
import { normalizeRevisionIdsInXmlParts } from "./revisionIdNormalization";
import type { SaveDiagnosticOptions } from "./saveDiagnostics";
import {
  buildPatchedNotePartXml,
  collectChangedNoteParaIds,
  collectParaIds,
  hasNumberingRoot,
  type NotePartPatch,
  patchNumberingDefinitions,
  spliceXml,
} from "./selectiveXmlPatch";
import {
  type CommentPartPlan,
  keepsSourceCommentsPart,
  planCommentParts,
  serializeComments,
  serializeCommentsExtended,
} from "./serializer/commentSerializer";
import {
  type DocumentBodyAuthorityOptions,
  serializeDocument,
} from "./serializer/documentSerializer";
import { serializeFontTableXml } from "./serializer/fontTableSerializer";
import { serializeHeaderFooter } from "./serializer/headerFooterSerializer";
import {
  serializeEndnotes,
  serializeFootnotes,
  serializeNewEndnotesPart,
  serializeNewFootnotesPart,
} from "./serializer/noteSerializer";
import { serializeNumberingXml } from "./serializer/numberingSerializer";
import {
  readRootNamespaceBindings,
  writtenPrefixBindings,
} from "./serializer/partNamespaces";
import { serializeSettingsXml } from "./serializer/settingsSerializer";
import {
  serializeDocumentDefaults,
  serializeLatentStylesAround,
  serializeStyle,
  serializeStylesXml,
} from "./serializer/stylesSerializer";
import { serializeThemeXml } from "./serializer/themeSerializer";
import { updateEvenAndOddHeaders } from "./settingsHeaderFooterUpdate";
import { parseSettings } from "./settingsParser";
import { holdsRefilled, type SourceReplayOptions } from "./sourceBlockMatching";
import { spelledForKeptRoot, withKeptRootBindings } from "./storyBlockReplay";
import { editedStyle } from "./styleEdits";
import {
  baseUnderNumberingRemoval,
  bindsStyleNumbering,
  inheritStyle,
  parseStylesPackage,
} from "./styleParser";
import { applyThemeFontLang, parseTheme } from "./themeParser";
import type { RawDocxContent } from "./unzip";
import {
  captureInPlaceXml,
  captureVerbatimXml,
  inSourceScope,
} from "./verbatimCapture";
import { scanWrittenDocument, type WrittenDocument } from "./writtenDocument";
import {
  findAttributeByNamespaceUri,
  findChildByNamespaceUri,
  findChildrenByNamespaceUri,
  getAttribute,
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getNamespaceUri,
  OFFICE_RELATIONSHIP_NAMESPACE_URIS,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";

const DocxPackageFidelityErrorBase: TaggedErrorClass<"DocxPackageFidelityError"> =
  TaggedError("DocxPackageFidelityError");

export class DocxPackageFidelityError extends DocxPackageFidelityErrorBase<{
  message: string;
}> {
  constructor(message: string) {
    super({ message });
  }
}

/**
 * Raised when a save would write a section the editor never authored.
 *
 * Two paragraphs holding the *same* `SectionProperties` object are one
 * section's two halves, not two sections: ProseMirror copies a node's attrs
 * when a command splits it, and the object is passed through by reference and
 * never cloned, so identity is what tells a copy from a second authored break.
 * The paragraph is named because the count alone does not say which of them the
 * save invented.
 */
export class DocxDuplicateSectionCarrierError extends DocxPackageFidelityError {
  /** The `w:paraId` of the duplicate carrier, when the package gave it one. */
  readonly paraId: string | null;
  /** Its position among the paragraph-level carriers, in document order. */
  readonly carrierIndex: number;
  /** The position of the carrier it duplicates. */
  readonly duplicatesCarrierIndex: number;

  constructor(options: {
    paraId: string | null;
    carrierIndex: number;
    duplicatesCarrierIndex: number;
  }) {
    super(
      `Full DOCX repack would add a section: paragraph-level w:sectPr carrier ${options.carrierIndex}` +
        `${options.paraId === null ? "" : ` (w:paraId ${options.paraId})`}` +
        ` holds the same section record as carrier ${options.duplicatesCarrierIndex}.`,
    );
    this.name = "DocxDuplicateSectionCarrierError";
    this.paraId = options.paraId;
    this.carrierIndex = options.carrierIndex;
    this.duplicatesCarrierIndex = options.duplicatesCarrierIndex;
  }
}

const relationshipsForSave = (
  xml: string,
  partPath: string,
  reservedIds?: Iterable<string>,
) => {
  const writer = relationshipAppender(xml, reservedIds);
  if (!writer)
    throw new DocxPackageFidelityError(
      `Cannot append relationships in ${partPath}`,
    );
  return writer;
};

const hasParsedHeaderFooterPart = (
  doc: Document,
  ref: HeaderFooterReference,
): boolean => {
  const map =
    ref.element === "headerReference"
      ? doc.package.headers
      : doc.package.footers;
  return map?.has(ref.rId) ?? false;
};

const headerFooterReferenceKey = ({
  element,
  type,
  rId,
}: HeaderFooterReference): string => `${element}:${type}:${rId}`;

const incrementReferenceCount = (
  counts: Map<string, number>,
  key: string,
): void => {
  counts.set(key, (counts.get(key) ?? 0) + 1);
};

const consumeReferenceCount = (
  counts: Map<string, number>,
  key: string,
): boolean => {
  const count = counts.get(key) ?? 0;
  if (count === 0) {
    return false;
  }
  counts.set(key, count - 1);
  return true;
};

/** Every paragraph the model says a section ends at, in document order. */
export const sectionCarrierParagraphs = (doc: Document): Paragraph[] => {
  const carriers: Paragraph[] = [];
  visitBlockTreeRecords(doc.package.document.content, (record) => {
    if (record.type === "paragraph" && record.sectionProperties !== undefined) {
      carriers.push(record);
    }
    return BLOCK_TREE_DESCENT.descend;
  });
  return carriers;
};

/**
 * Every serialized section has exactly one model record, and vice versa.
 *
 * A split paragraph's duplicated `w:sectPr` is a section nobody added,
 * repeating the real one's `w:rsidSect` and claiming its revision history too.
 * Two carriers over one record are therefore invalid regardless of whether a
 * separate deletion makes the total section count rise, fall, or stay equal.
 *
 * The count is a separate invariant: `serializeSectionProperties` fails closed
 * to `""` for a record holding settings it cannot write, so carrier uniqueness
 * alone does not prove the package states the sections the model holds.
 */
export const assertSectionCarriersMatchModel = ({
  doc,
  serializedSectionCount,
}: {
  doc: Document;
  serializedSectionCount: number;
}): void => {
  const carriers = sectionCarrierParagraphs(doc);
  const firstHolder = new Map<SectionProperties, number>();
  for (const [index, paragraph] of carriers.entries()) {
    // SAFETY: `sectionCarrierParagraphs` selects on this field being defined.
    const record = paragraph.sectionProperties!;
    const duplicates = firstHolder.get(record);
    if (duplicates !== undefined) {
      throw new DocxDuplicateSectionCarrierError({
        paraId: paragraph.paraId ?? null,
        carrierIndex: index,
        duplicatesCarrierIndex: duplicates,
      });
    }
    firstHolder.set(record, index);
  }

  const finalSectionProperties = doc.package.document.finalSectionProperties;
  if (
    finalSectionProperties !== undefined &&
    firstHolder.has(finalSectionProperties)
  ) {
    throw new DocxPackageFidelityError(
      "Full DOCX repack would write the final section record from a paragraph carrier twice.",
    );
  }

  const modelSectionCount =
    carriers.length + (finalSectionProperties === undefined ? 0 : 1);
  if (serializedSectionCount !== modelSectionCount) {
    throw new DocxPackageFidelityError(
      `Full DOCX repack would write ${serializedSectionCount} sections where the editor holds ${modelSectionCount}.`,
    );
  }
};

type AssertDocumentPackageFidelityOptions = {
  originalDocumentFacts: DocumentSectionFacts;
  serializedDocumentXml: string;
  doc: Document;
  sectionEndpointRemoval?: TrackedSectionEndpointRemoval;
  sectionReferenceRemovals?: readonly RemovedSectionReference[];
};

function assertDocumentPackageFidelity({
  originalDocumentFacts,
  serializedDocumentXml,
  doc,
  sectionEndpointRemoval,
  sectionReferenceRemovals = [],
}: AssertDocumentPackageFidelityOptions): WrittenDocument {
  const written = scanWrittenDocument(
    serializedDocumentXml,
    FOLIO_XML_RESOURCE_LIMITS,
  );
  const serializedDocumentFacts = written.sectionFacts();
  const originalSectionCount = originalDocumentFacts.sectionCount;
  const serializedSectionCount = serializedDocumentFacts.sectionCount;
  const trackedRemovedSectionCount = sectionEndpointRemoval
    ? sectionEndpointRemoval.sourceParagraphEndpointCount -
      sectionEndpointRemoval.expectedParagraphEndpointCount
    : 0;
  const exactTrackedSectionRemoval =
    trackedRemovedSectionCount > 0 &&
    originalSectionCount - trackedRemovedSectionCount ===
      serializedSectionCount &&
    serializedSectionCount < originalSectionCount;
  if (
    serializedSectionCount < originalSectionCount &&
    !exactTrackedSectionRemoval
  ) {
    throw new DocxPackageFidelityError(
      "Full DOCX repack would drop section properties. Use selective patching instead.",
    );
  }
  assertSectionCarriersMatchModel({ doc, serializedSectionCount });

  const serializedReferenceCounts = new Map<string, number>();
  for (const reference of serializedDocumentFacts.headerFooterReferences) {
    incrementReferenceCount(
      serializedReferenceCounts,
      headerFooterReferenceKey(reference),
    );
  }
  const removedReferenceCounts = new Map<string, number>();
  if (exactTrackedSectionRemoval && sectionEndpointRemoval) {
    for (const {
      part,
      type,
      relationshipId,
    } of sectionEndpointRemoval.removedReferences) {
      incrementReferenceCount(
        removedReferenceCounts,
        `${part}Reference:${type}:${relationshipId}`,
      );
    }
  }
  const resolvedReferenceCounts = new Map<string, number>();
  for (const { part, type, relationshipId } of sectionReferenceRemovals) {
    incrementReferenceCount(
      resolvedReferenceCounts,
      `${part}Reference:${type}:${relationshipId}`,
    );
  }
  for (const [key, count] of resolvedReferenceCounts) {
    removedReferenceCounts.set(
      key,
      Math.max(count, removedReferenceCounts.get(key) ?? 0),
    );
  }
  const missingRefs: HeaderFooterReference[] = [];
  for (const reference of originalDocumentFacts.headerFooterReferences) {
    if (!hasParsedHeaderFooterPart(doc, reference)) {
      continue;
    }
    const key = headerFooterReferenceKey(reference);
    if (
      consumeReferenceCount(serializedReferenceCounts, key) ||
      consumeReferenceCount(removedReferenceCounts, key)
    ) {
      continue;
    }
    missingRefs.push(reference);
  }
  if (missingRefs.length > 0) {
    throw new DocxPackageFidelityError(
      "Full DOCX repack would drop header/footer references. Use selective patching instead.",
    );
  }
  return written;
}

// ============================================================================
// COMMENTS SERIALIZATION
// ============================================================================

async function serializeCommentsToZip(
  doc: Document,
  zip: ZipArchive,
  compressionLevel: number,
): Promise<void> {
  const comments = doc.package.document.comments ?? [];
  const sourceCommentsFile = findZipEntryCaseInsensitive(
    zip,
    "word/comments.xml",
  );
  const sourceCommentsXml = sourceCommentsFile
    ? await sourceCommentsFile.text()
    : undefined;
  if (keepsSourceCommentsPart(doc, sourceCommentsXml)) return;

  // One plan, both parts: the order they are written in and the paraId each
  // comment is threaded by are decided once, keyed by `w:id`.
  const plan = planCommentParts(comments);

  const commentsXml = serializeComments(plan, {
    claimed: doc.package.foreignNamespaces,
    ...(sourceCommentsXml === undefined
      ? {}
      : { sourceBindings: readRootNamespaceBindings(sourceCommentsXml) }),
    preserved: doc.package.document.commentsPreserved,
  });
  const path = sourceCommentsFile?.path ?? "word/comments.xml";
  zip.set(path, commentsXml, { level: compressionLevel });

  // Sequential, not Promise.all: comments.xml and commentsExtended.xml both
  // edit [Content_Types].xml and document.xml.rels, so concurrent
  // read-modify-write would drop one part's override/relationship.
  await registerCommentPart({ kind: "comments", path }, zip, compressionLevel);
  await syncCommentsExtendedPart(plan, zip, compressionLevel);
}

/**
 * Bring `word/commentsExtended.xml` and its packaging (content-type override +
 * relationship) in line with the model: write the part when there is thread /
 * resolved state to record, or remove the part AND its override AND its
 * relationship together when there is none. Managing all three consistently
 * keeps the package valid (a dangling override or a relationship pointing at a
 * removed part triggers Word's repair prompt). The reply-thread markers in
 * `document.xml` are synthesized separately (see {@link applyReplyThreadMarkers}).
 */
async function syncCommentsExtendedPart(
  plan: CommentPartPlan,
  zip: ZipArchive,
  compressionLevel: number,
): Promise<void> {
  const xml = serializeCommentsExtended(plan);
  const existing = findZipEntryCaseInsensitive(
    zip,
    COMMENTS_EXTENDED_PART_LOWER,
  );

  if (!xml) {
    // No thread/resolved state to record. Drop the part with its override and
    // relationship so a removed thread neither resurrects nor dangles.
    if (!existing) {
      return;
    }
    zip.delete(existing.path);
    const removed = { kind: "commentsExtended", path: existing.path } as const;
    await transformPackagingFile(
      zip,
      "[Content_Types].xml",
      (contentTypesXml) =>
        replaceContentTypePart(contentTypesXml, {
          partName: `/${removed.path}`,
          contentType: undefined,
        }),
      compressionLevel,
    );
    await transformPackagingFile(
      zip,
      COMMENTS_RELS_PART,
      (relsXml) =>
        withoutPartRelationship(relsXml, commentPartRelationship(removed)),
      compressionLevel,
    );
    return;
  }

  const path = existing?.path ?? COMMENTS_EXTENDED_PART;
  zip.set(path, xml, { level: compressionLevel });
  await registerCommentPart(
    { kind: "commentsExtended", path },
    zip,
    compressionLevel,
  );
}

/** Give a comment part its content type and the document's relationship to it. */
async function registerCommentPart(
  part: CommentPart,
  zip: ZipArchive,
  compressionLevel: number,
): Promise<void> {
  await transformPackagingFile(
    zip,
    "[Content_Types].xml",
    (contentTypesXml) => withCommentPartContentType(contentTypesXml, part),
    compressionLevel,
  );
  await transformPackagingFile(
    zip,
    COMMENTS_RELS_PART,
    (relsXml) => withCommentPartRelationship(relsXml, part),
    compressionLevel,
  );
}

/** Read a packaging file, apply a pure transform, and write it back if it changed. */
async function transformPackagingFile(
  zip: ZipArchive,
  path: string,
  transform: (xml: string) => string,
  compressionLevel: number,
): Promise<void> {
  const file = zip.entry(path);
  if (!file && !path.endsWith(".rels")) {
    return;
  }
  const xml = file ? await file.text() : await readRelsOrStub(zip, path);
  const next = transform(xml);
  if (next !== xml) {
    zip.set(path, next, { level: compressionLevel });
  }
}

function findZipEntryCaseInsensitive(
  zip: ZipArchive,
  lowerPath: string,
): ZipEntry | null {
  const direct = zip.entry(lowerPath);
  if (direct) {
    return direct;
  }
  for (const file of zip.entries()) {
    const { path } = file;
    if (path.toLowerCase() === lowerPath) {
      return file;
    }
  }
  return null;
}

// ============================================================================
// NEW IMAGE HANDLING
// ============================================================================

type DocxPart = {
  relsPath: string;
  blocks: BlockContent[];
  /**
   * The relationships the model keeps for a part besides the main document:
   * those its relationships part held when read, with those an edit placing
   * content into it gave it since.
   */
  relationships?: ReadonlyMap<string, Relationship>;
};

function headerFooterFilename(target: string): string {
  return target.startsWith("/") ? target.slice(1) : `word/${target}`;
}

/**
 * The relationships part for a header/footer. A part at `<dir>/<name>` keeps its
 * rels at `<dir>/_rels/<name>.rels` — e.g. `word/headers/header1.xml` ->
 * `word/headers/_rels/header1.xml.rels`, not a flattened `word/_rels/...`.
 */
function headerFooterRelsPath(target: string): string {
  const partPath = headerFooterFilename(target);
  const lastSlash = partPath.lastIndexOf("/");
  const directory = lastSlash === -1 ? "" : partPath.slice(0, lastSlash);
  const name = lastSlash === -1 ? partPath : partPath.slice(lastSlash + 1);
  return `${directory ? `${directory}/` : ""}_rels/${name}.rels`;
}

/**
 * Every package part whose block content may mint relationships (images,
 * external hyperlinks), paired with the rels part those relationships belong
 * to. Header/footer parts own `word/_rels/<part>.rels`; footnotes, endnotes
 * and comments own `word/_rels/<part>.rels`, derived from the ZIP entry the
 * part serializer resolves (case-insensitively) so a producer's casing is reused
 * instead of minting a second, lowercase rels part.
 */
function collectDocxParts(doc: Document, zip: ZipArchive): DocxPart[] {
  const parts: DocxPart[] = [
    {
      relsPath: "word/_rels/document.xml.rels",
      blocks: doc.package.document.content,
    },
  ];

  const rels = doc.package.relationships;
  const addHeaderFooterParts = (
    map: Map<string, HeaderFooter> | undefined,
    type: string,
  ) => {
    if (!map || !rels) {
      return;
    }
    for (const [rId, headerFooter] of map.entries()) {
      const rel = rels.get(rId);
      if (!rel || rel.type !== type || !rel.target) {
        continue;
      }
      const relationships = doc.package.annotationRelationships?.get(
        headerFooterRelationshipsKey(
          type === RELATIONSHIP_TYPES.header ? "header" : "footer",
          rId,
        ),
      );
      parts.push({
        relsPath: headerFooterRelsPath(rel.target),
        blocks: headerFooter.content,
        ...(relationships === undefined ? {} : { relationships }),
      });
    }
  };
  addHeaderFooterParts(doc.package.headers, RELATIONSHIP_TYPES.header);
  addHeaderFooterParts(doc.package.footers, RELATIONSHIP_TYPES.footer);

  const addNoteParts = (
    notes: readonly (Footnote | Endnote | Comment)[] | undefined,
    conventionalLowerPath:
      "word/footnotes.xml" | "word/endnotes.xml" | "word/comments.xml",
  ) => {
    if (!notes || notes.length === 0) {
      return;
    }
    const partPath =
      findNotePartEntry(zip, conventionalLowerPath)?.path ??
      conventionalLowerPath;
    const relationships = doc.package.annotationRelationships?.get(
      conventionalLowerPath.slice("word/".length, -".xml".length),
    );
    parts.push({
      relsPath: notePartRelsPath(partPath),
      blocks: notes.flatMap((note): BlockContent[] => note.content),
      ...(relationships === undefined ? {} : { relationships }),
    });
  };
  addNoteParts(doc.package.footnotes, "word/footnotes.xml");
  addNoteParts(doc.package.endnotes, "word/endnotes.xml");
  // Comment bodies resolve their images and links against the comments
  // part's own relationships, as a note's do against its part's.
  addNoteParts(doc.package.document.comments, "word/comments.xml");

  return parts;
}

/**
 * A relationships part to add to. A package need not have one for a part that
 * has no relationships yet, so a missing part reads as an empty one: adding to
 * it must create it, never skip the relationship it was asked for.
 */
export async function readRelsOrStub(
  zip: ZipArchive,
  relsPath: string,
): Promise<string> {
  const file = zip.entry(relsPath);
  return file ? await file.text() : EMPTY_RELS_XML;
}

function findMaxImageNum(zip: ZipArchive): number {
  let maxImageNum = 0;
  for (const relativePath of zip.paths()) {
    const m = /^word\/media\/image(?<num>\d+)\./u.exec(relativePath);
    if (m) {
      // SAFETY: named group `num` always present when regex matches
      const num = Number.parseInt(m.groups!["num"]!, 10);
      if (num > maxImageNum) {
        maxImageNum = num;
      }
    }
  }
  return maxImageNum;
}

async function registerImageExtensions(
  zip: ZipArchive,
  extensions: Set<string>,
  compressionLevel: number,
): Promise<void> {
  if (extensions.size === 0) {
    return;
  }
  const ctFile = zip.entry("[Content_Types].xml");
  if (!ctFile) {
    return;
  }

  let ctXml = await ctFile.text();
  let changed = false;
  for (const ext of extensions) {
    if (ctXml.includes(`Extension="${ext}"`)) {
      continue;
    }
    const contentType = getContentTypeForExtension(ext, "");
    ctXml = ctXml.replace(
      "</Types>",
      `<Default Extension="${ext}" ContentType="${contentType}"/></Types>`,
    );
    changed = true;
  }

  if (!changed) {
    return;
  }
  zip.set("[Content_Types].xml", ctXml, { level: compressionLevel });
}

function collectNewImages(blocks: BlockContent[]): DrawingContent[] {
  const images: DrawingContent[] = [];

  const collectFromRun = (run: Run): void => {
    for (const c of run.content) {
      if (isNewDataUrlDrawing(c)) {
        images.push(c);
      }
    }
  };

  for (const block of blocks) {
    if (block.type === "paragraph") {
      for (const item of block.content) {
        if (item.type === "run") {
          collectFromRun(item);
        } else if (
          // A picture inserted/deleted/moved under track changes lives inside
          // an ins/del/moveFrom/moveTo wrapper. Descend so its media part
          // still gets written. eigenpal #641.
          item.type === "insertion" ||
          item.type === "deletion" ||
          item.type === "moveFrom" ||
          item.type === "moveTo"
        ) {
          for (const sub of item.content) {
            if (sub.type === "run") {
              collectFromRun(sub);
            }
          }
        }
      }
    } else if (block.type === "table") {
      for (const row of block.rows) {
        for (const cell of row.cells) {
          images.push(...collectNewImages(cell.content));
        }
      }
    } else if (block.type === "blockSdt" || block.type === "blockCustomXml") {
      images.push(...collectNewImages(block.content));
    }
  }

  return images;
}

/** Map MIME type to file extension (inverse of getContentTypeForExtension) */
/**
 * Decode a data URL to binary ArrayBuffer and file extension.
 */
function decodeDataUrl(dataUrl: string): {
  data: ArrayBuffer;
  extension: string;
} {
  const match =
    /^data:(?<mime>[^;,]+)(?<parameters>(?:;[^,]*)?),(?<data>[\s\S]*)$/u.exec(
      dataUrl,
    );
  if (!match) {
    panic("Invalid data URL");
  }

  // SAFETY: named groups are always present when the regex matches.
  const payload = match.groups!["data"]!;
  const parameters = match.groups!["parameters"]!;
  let bytes: Uint8Array;
  const isBase64 = parameters
    .split(";")
    .some((parameter) => parameter.toLowerCase() === "base64");
  if (isBase64) {
    bytes = base64ToBytes(payload);
  } else {
    bytes = encodeUtf8(decodeURIComponent(payload));
  }

  return {
    data: bytes.slice().buffer,
    extension: imageExtensionOf(match.groups!["mime"]!) ?? "png",
  };
}

/**
 * Process newly inserted images: add binary data to ZIP, create relationships,
 * update content types, and rewrite rIds in the document model so the serializer
 * outputs correct references.
 *
 * Mutates the images' rId fields in-place.
 */
async function processNewImages(
  parts: DocxPart[],
  zip: ZipArchive,
  compressionLevel: number,
): Promise<void> {
  let maxImageNum = findMaxImageNum(zip);
  const extensionsAdded = new Set<string>();

  for (const { relsPath, blocks } of parts) {
    const newImages = collectNewImages(blocks);
    if (newImages.length === 0) {
      continue;
    }

    // oxlint-disable-next-line no-await-in-loop -- image filenames advance sequentially across parts
    const relsXml = await readRelsOrStub(zip, relsPath);
    const writer = relationshipsForSave(relsXml, relsPath);
    const relEntries: Relationship[] = [];
    // The part owning these rels (e.g. word/headers/header1.xml). Relationship
    // targets are resolved relative to it, so a subdirectory header needs
    // `../media/...` rather than `media/...`.
    const partPath = relsPath.replace("/_rels/", "/").replace(/\.rels$/u, "");

    for (const drawing of newImages) {
      const { image } = drawing;
      if (!image.src) {
        continue;
      }
      const { data, extension } = decodeDataUrl(image.src);

      maxImageNum++;
      const mediaFilename = `image${maxImageNum}.${extension}`;
      const mediaPath = `word/media/${mediaFilename}`;
      const newRId = writer.nextId();

      // Add binary to ZIP
      zip.set(mediaPath, new Uint8Array(data), { level: compressionLevel });

      // Build relationship entry (target relative to the owning part).
      relEntries.push({
        id: newRId,
        type: RELATIONSHIP_TYPES.image,
        target: relativeTarget(partPath, mediaPath),
      });

      extensionsAdded.add(extension);

      // Rewrite the image's rId so the serializer outputs the correct reference
      if (drawing.rawXml) {
        drawing.rawXml =
          rebindDrawingImageRelationship({
            xml: drawing.rawXml,
            previousId: image.rId ?? "",
            nextId: newRId,
          }) ??
          panic("A detached drawing lost its embedded image relationship");
      }
      image.rId = newRId;
    }

    if (relEntries.length > 0) {
      const updatedRelsXml = writer.withEntries(relEntries);
      zip.set(relsPath, updatedRelsXml, { level: compressionLevel });
    }
  }

  await registerImageExtensions(zip, extensionsAdded, compressionLevel);
}

type MaterializeEmbeddedMediaOptions = {
  document: Document;
  zip: ZipArchive;
  compressionLevel: number;
};

/** Materialize detached embedded media without replacing any existing package part. */
const materializeEmbeddedMedia = async ({
  document,
  zip,
  compressionLevel,
}: MaterializeEmbeddedMediaOptions): Promise<void> => {
  const extensions = new Set<string>();
  for (const media of document.package.media?.values() ?? []) {
    if (findZipEntryCaseInsensitive(zip, media.path.toLowerCase())) continue;
    if (
      isUnsafePackagePath(media.path) ||
      !media.path.startsWith("word/media/")
    )
      panic("Detached media has an invalid package path");
    const extension = media.path.split(".").at(-1)?.toLowerCase();
    if (!extension || !/^[a-z0-9]+$/u.test(extension))
      panic("Embedded media has an invalid extension");
    zip.set(media.path, new Uint8Array(media.data), {
      level: compressionLevel,
    });
    extensions.add(extension);
  }
  await registerImageExtensions(zip, extensions, compressionLevel);
};

const CanonicalImageRelationshipRefusalErrorBase: TaggedErrorClass<"CanonicalImageRelationshipRefusalError"> =
  TaggedError("CanonicalImageRelationshipRefusalError");

/**
 * A picture the save cannot publish: the model and the package disagree on its
 * relationship (`conflict` in the main document part, `unresolved`), its
 * bytes are missing, or its target is unsafe.
 */
export class CanonicalImageRelationshipRefusalError extends CanonicalImageRelationshipRefusalErrorBase<{
  message: string;
  part: string;
  relationshipId: string;
  reason: "conflict" | "unresolved" | "missingMedia" | "unsafeTarget";
}> {}

type PublishCanonicalImageResourcesOptions = {
  /**
   * The save's own copy of the document: a copied picture whose id another
   * binding in its header, footer or note part already holds is published
   * under a fresh id in that part, written onto this copy's picture.
   */
  document: Document;
  /** The opened package, which says what a picture's binding was before the save. */
  sourceZip: ZipArchive;
  zip: ZipArchive;
  compressionLevel: number;
  /**
   * Whether the caller may rebind such a picture. A caller that cannot passes
   * false and receives the parts that need it, to save another way.
   */
  rebind: boolean;
};

/**
 * Write the media a canonical session replaced or removed since the package
 * was opened. A replaced part takes the model's bytes, and its content type
 * when that changed; a removed part leaves the package unless a relationship
 * still targets it, since dropping it then would break that relationship.
 */
const publishCanonicalMediaReplacements = async ({
  document,
  zip,
  compressionLevel,
}: Omit<
  PublishCanonicalImageResourcesOptions,
  "rebind" | "sourceZip"
>): Promise<void> => {
  const baseline = getDocumentSourceBaseline(document);
  if (baseline.type !== "captured") return;
  const contentTypes: { partName: string; contentType: string | undefined }[] =
    [];
  let targets: ReadonlySet<string> | undefined;
  const relationshipTargets = async (): Promise<ReadonlySet<string>> => {
    const found = new Set<string>();
    for (const entry of zip.entries()) {
      if (!entry.path.toLowerCase().endsWith(".rels")) continue;
      // oxlint-disable-next-line no-await-in-loop -- read only when media leaves the package
      const xml = await entry.text();
      for (const relationship of parseRelationships(xml).values())
        if (relationship.targetMode !== "External")
          found.add(
            resolveRelativePath(entry.path, relationship.target).toLowerCase(),
          );
    }
    return found;
  };
  for (const [path, source] of baseline.resourceMedia) {
    // The model also keys media by its story-relative alias; the package path
    // is the one entry that names the part.
    if (!path.startsWith("word/media/")) continue;
    const current = document.package.media?.get(path);
    const entry = findZipEntryCaseInsensitive(zip, path.toLowerCase());
    if (!entry) continue;
    if (current === undefined) {
      targets ??= await relationshipTargets();
      if (targets.has(path.toLowerCase())) continue;
      zip.delete(entry.path);
      contentTypes.push({ partName: `/${entry.path}`, contentType: undefined });
      continue;
    }
    const sourceBytes = new Uint8Array(source.data);
    const currentBytes = new Uint8Array(current.data);
    if (
      source.mimeType === current.mimeType &&
      sourceBytes.length === currentBytes.length &&
      sourceBytes.every((byte, index) => byte === currentBytes[index])
    )
      continue;
    zip.set(entry.path, currentBytes, { level: compressionLevel });
    if (source.mimeType !== current.mimeType)
      contentTypes.push({
        partName: `/${entry.path}`,
        contentType: current.mimeType,
      });
  }
  if (contentTypes.length === 0) return;
  const registry = zip.entry("[Content_Types].xml");
  if (!registry)
    throw new DocxPackageFidelityError(
      "Cannot record replaced media: the DOCX package is missing content types",
    );
  let xml = await registry.text();
  for (const part of contentTypes) xml = replaceContentTypePart(xml, part);
  zip.set(registry.path, xml, { level: compressionLevel });
};

type SourcePictureBindingOptions = {
  sourceZip: ZipArchive;
  partPath: string;
  relsPath: string;
  id: NonNullable<Image["rId"]>;
  desired: Relationship | undefined;
};

/**
 * Whether the opened package's part already named this picture relationship and
 * bound it to the same target, or to nothing. Such a binding may lead outside
 * the package or nowhere; writing it back adds no reference the package lacked,
 * so it is not the save's to refuse.
 */
const isSourcePictureBinding = async ({
  sourceZip,
  partPath,
  relsPath,
  id,
  desired,
}: SourcePictureBindingOptions): Promise<boolean> => {
  const xml = await sourceZip.entry(partPath)?.text();
  if (xml === undefined) return false;
  if (!xml.includes(`"${id}"`) && !xml.includes(`'${id}'`)) return false;
  const held = parseRelationships(
    await readRelsOrStub(sourceZip, relsPath),
  ).get(id);
  if (held === undefined || desired === undefined) return held === desired;
  return (
    held.type === desired.type &&
    held.target === desired.target &&
    (held.targetMode === "External") === (desired.targetMode === "External")
  );
};

/** Publish allocated pictures into each owning story without rebinding canonical ids. */
export const publishCanonicalImageResources = async ({
  document,
  sourceZip,
  zip,
  compressionLevel,
  rebind,
}: PublishCanonicalImageResourcesOptions): Promise<readonly string[]> => {
  const rebindingParts: string[] = [];
  await publishCanonicalMediaReplacements({ document, zip, compressionLevel });
  const baseline = getDocumentSourceBaseline(document);
  for (const { relsPath, blocks, relationships: modelled } of collectDocxParts(
    document,
    zip,
  )) {
    const images: Image[] = [];
    visitBlockTreeRecords(blocks, (record) => {
      if (record.type !== "paragraph") return BLOCK_TREE_DESCENT.descend;
      visitParagraphRuns(record, (run) => {
        for (const content of run.content) {
          if (content.type === "drawing" && content.image.rId !== undefined)
            images.push(content.image);
        }
      });
      return BLOCK_TREE_DESCENT.descend;
    });
    if (images.length === 0) continue;
    // oxlint-disable-next-line no-await-in-loop -- each story owns an independent relationship table
    const xml = await readRelsOrStub(zip, relsPath);
    const local = parseRelationships(xml);
    const partPath = relsPath.replace("/_rels/", "/").replace(/\.rels$/u, "");
    const additions: Relationship[] = [];
    // Each copied picture id this part rebinds, to the part's own fresh id.
    const rebound = new Map<
      NonNullable<Image["rId"]>,
      NonNullable<Image["rId"]>
    >();
    for (const image of images) {
      const rootId = image.rId;
      if (rootId === undefined) continue;
      const reboundId = rebound.get(rootId);
      if (reboundId !== undefined) {
        image.rId = reboundId;
        continue;
      }
      let id = rootId;
      const refuse = (
        reason: CanonicalImageRelationshipRefusalError["reason"],
        message: string,
      ): never => {
        throw new CanonicalImageRelationshipRefusalError({
          message,
          part: relsPath,
          relationshipId: id,
          reason,
        });
      };
      let source = local.get(id);
      // A picture an edit placed into this part names a relationship the
      // edit gave the part, which its relationships part does not hold yet.
      const placed =
        source === undefined &&
        modelled?.get(id)?.type === RELATIONSHIP_TYPES.image
          ? modelled.get(id)
          : undefined;
      const allocated = document.package.relationships?.get(id);
      // Newly allocated root resources can be published into any story. Existing
      // secondary bindings retain their own identity when root ids happen to repeat.
      const allocatedMediaPath =
        allocated?.targetMode === "External" ||
        allocated?.type !== RELATIONSHIP_TYPES.image
          ? undefined
          : resolveRelativePath(
              "word/_rels/document.xml.rels",
              allocated.target,
            );
      const allocatedMedia =
        allocatedMediaPath === undefined
          ? undefined
          : document.package.media?.get(allocatedMediaPath);
      const newlyAllocated =
        allocated?.type === RELATIONSHIP_TYPES.image &&
        (baseline.type !== "captured" ||
          canonicalJson(allocated) !==
            canonicalJson(baseline.resourceRelationships?.get(id)));
      const identifiesAllocated =
        relsPath === "word/_rels/document.xml.rels" ||
        newlyAllocated ||
        (source === undefined &&
          image.src !== undefined &&
          (allocated?.targetMode === "External"
            ? image.src === allocated.target
            : image.src === allocatedMedia?.dataUrl));
      const desired = placed ?? (identifiesAllocated ? allocated : source);
      const isSourceBinding = () =>
        isSourcePictureBinding({ sourceZip, partPath, relsPath, id, desired });
      if (desired?.type !== RELATIONSHIP_TYPES.image) {
        // oxlint-disable-next-line no-await-in-loop -- each picture is decided against its own binding
        if (desired === undefined && (await isSourceBinding())) continue;
        return refuse(
          "unresolved",
          "A canonical inline picture has no owning image relationship.",
        );
      }
      const desiredRelsPath =
        desired === allocated && placed === undefined
          ? "word/_rels/document.xml.rels"
          : relsPath;
      const absolute =
        desired.targetMode === "External"
          ? undefined
          : resolveRelativePath(desiredRelsPath, desired.target);
      if (
        desired.targetMode === "External" &&
        !isAllowedExternalWatermarkImageUrl(desired.target)
      ) {
        // oxlint-disable-next-line no-await-in-loop -- each picture is decided against its own binding
        if (await isSourceBinding()) continue;
        return refuse(
          "unsafeTarget",
          "A canonical inline picture has an unsafe external target.",
        );
      }
      if (absolute !== undefined && isUnsafePackagePath(absolute))
        return refuse(
          "unsafeTarget",
          "A canonical inline picture has an unsafe media target.",
        );
      if (source) {
        const sourceAbsolute =
          source.targetMode === "External"
            ? undefined
            : resolveRelativePath(relsPath, source.target);
        if (
          source.type !== RELATIONSHIP_TYPES.image ||
          (source.targetMode === "External") !==
            (desired.targetMode === "External") ||
          (absolute === undefined
            ? source.target !== desired.target
            : sourceAbsolute !== absolute)
        ) {
          if (
            desired !== allocated ||
            relsPath === "word/_rels/document.xml.rels"
          )
            return refuse(
              "conflict",
              "A canonical inline picture relationship conflicts with its owning source binding.",
            );
          // A picture copied into this part took a document id another of the
          // part's bindings holds: it is published under a fresh id here.
          if (!rebind) {
            if (!rebindingParts.includes(partPath))
              rebindingParts.push(partPath);
            continue;
          }
          let index = 1;
          while (local.has(`rId${index}`)) index += 1;
          id = mintRelationshipId(index);
          rebound.set(rootId, id);
          image.rId = id;
          source = undefined;
        }
      }
      if (
        absolute !== undefined &&
        !findZipEntryCaseInsensitive(zip, absolute.toLowerCase())
      ) {
        const media = document.package.media?.get(absolute);
        // A binding the package already held to media it lacked stays as the
        // package held it: the save adds no reference.
        // oxlint-disable-next-line no-await-in-loop -- each picture is decided against its own binding
        if (!media && (desired === source || (await isSourceBinding())))
          continue;
        if (!media)
          return refuse(
            "missingMedia",
            "A canonical inline picture is missing its media bytes.",
          );
        if (isUnsafePackagePath(media.path) || media.path !== absolute)
          return refuse(
            "unsafeTarget",
            "A canonical inline picture media path does not match its relationship.",
          );
        zip.set(absolute, new Uint8Array(media.data), {
          level: compressionLevel,
        });
        const extension = absolute.split(".").at(-1)?.toLowerCase();
        if (!extension || !/^[a-z0-9]+$/u.test(extension))
          return refuse(
            "unsafeTarget",
            "A canonical inline picture media extension is invalid.",
          );
        // oxlint-disable-next-line no-await-in-loop -- shared content types advance with each materialized picture
        await registerImageExtensions(
          zip,
          new Set([extension]),
          compressionLevel,
        );
      }
      if (source) continue;
      const target =
        absolute === undefined
          ? desired.target
          : relativeTarget(partPath, absolute);
      const entry: Relationship = {
        id,
        type: RELATIONSHIP_TYPES.image,
        target,
        ...(desired.targetMode === "External"
          ? { targetMode: "External" }
          : {}),
      };
      additions.push(entry);
      local.set(id, entry);
    }
    if (additions.length > 0) {
      const writer = relationshipsForSave(xml, relsPath);
      const strict = getChildElements(writer.root).some((element) =>
        getAttribute(element, null, "Type")?.startsWith(
          "http://purl.oclc.org/ooxml/officeDocument/relationships/",
        ),
      );
      if (strict) {
        for (const entry of additions) {
          entry.type =
            "http://purl.oclc.org/ooxml/officeDocument/relationships/image";
        }
      }
      zip.set(relsPath, writer.withEntries(additions), {
        level: compressionLevel,
      });
    }
  }
  return rebindingParts;
};

// ============================================================================
// NEW HYPERLINK HANDLING
// ============================================================================

type ExternalHyperlinkResource =
  | { type: "text"; hyperlink: Hyperlink }
  | {
      type: "drawing";
      image: Image;
      drawing: Extract<DrawingContent, { rawXmlMode?: never }>;
    };

const collectExternalHyperlinkResources = (
  blocks: BlockContent[],
): ExternalHyperlinkResource[] => {
  const resources: ExternalHyperlinkResource[] = [];
  visitBlockTreeRecords(blocks, (record) => {
    if (record.type !== "paragraph") return BLOCK_TREE_DESCENT.descend;
    visitInlineContentSlots(record, ({ item }) => {
      if (item.type === "hyperlink" && item.href && !item.anchor) {
        resources.push({ type: "text", hyperlink: item });
      }
    });
    visitParagraphRuns(record, (run) => {
      for (const drawing of run.content) {
        if (
          drawing.type === "drawing" &&
          drawing.rawXmlMode === undefined &&
          drawing.image.hlinkHref
        ) {
          resources.push({ type: "drawing", image: drawing.image, drawing });
        }
      }
    });
    return BLOCK_TREE_DESCENT.descend;
  });
  return resources;
};

const externalHyperlinkTarget = (resource: ExternalHyperlinkResource) => {
  switch (resource.type) {
    case "text":
      return { id: resource.hyperlink.rId, href: resource.hyperlink.href };
    case "drawing":
      return { id: resource.image.hlinkRId, href: resource.image.hlinkHref };
    default: {
      const unreachable: never = resource;
      return unreachable;
    }
  }
};

/** Newly authored text links; the census shares the complete owning-part traversal. */
export function collectHyperlinksWithoutRId(
  blocks: BlockContent[],
): Hyperlink[] {
  return collectExternalHyperlinkResources(blocks).flatMap((resource) =>
    resource.type === "text" && !resource.hyperlink.rId
      ? [resource.hyperlink]
      : [],
  );
}

/** The selective save boundary must use the same resource census as full repack. */
export const hasUnmaterializedInlineResources = (
  blocks: BlockContent[],
): boolean =>
  collectNewImages(blocks).length > 0 ||
  collectExternalHyperlinkResources(blocks).some(
    (resource) => externalHyperlinkTarget(resource).id === undefined,
  );

const matchesExternalHyperlink = (
  relation: Relationship | undefined,
  href: string,
): boolean =>
  relation?.type === RELATIONSHIP_TYPES.hyperlink &&
  relation.targetMode === "External" &&
  relation.target === href;

/** Compare against the already loaded source ZIP, without mutating model or package. */
export const hasUnmaterializedHyperlinkBindings = async (
  document: Document,
  zip: ZipArchive,
): Promise<boolean> => {
  for (const { blocks, relsPath } of collectDocxParts(document, zip)) {
    const resources = collectExternalHyperlinkResources(blocks);
    if (resources.length === 0) continue;
    // oxlint-disable-next-line no-await-in-loop -- each owning part has a distinct relationship table
    const relationships = parseRelationships(
      await readRelsOrStub(zip, relsPath),
    );
    for (const resource of resources) {
      const { id, href } = externalHyperlinkTarget(resource);
      if (
        href &&
        (id === undefined ||
          !matchesExternalHyperlink(relationships.get(id), href))
      )
        return true;
    }
  }
  return false;
};

type RebindCapturedDrawingLinkOptions = {
  xml: string;
  previousId: string;
  nextId: string;
};
const rebindCapturedDrawingLink = ({
  xml,
  previousId,
  nextId,
}: RebindCapturedDrawingLinkOptions): string => {
  const parsed = Result.try({
    try: () => parseXml(xml, OOXML_NAMESPACE_SCOPE),
    catch: () =>
      new DocxPackageFidelityError(
        "Cannot rebind invalid captured drawing hyperlink XML.",
      ),
  });
  if (parsed.isErr()) throw parsed.error;
  let rebound = 0;
  const visit = (element: XmlElement): void => {
    const attribute = findAttributeByNamespaceUri(
      element,
      OFFICE_RELATIONSHIP_NAMESPACE_URIS,
      "id",
    );
    if (attribute?.value === previousId && element.attributes !== undefined) {
      element.attributes[attribute.name] = nextId;
      rebound += 1;
    }
    for (const child of element.elements ?? []) visit(child);
  };
  visit(parsed.value);
  if (rebound !== 1)
    throw new DocxPackageFidelityError(
      "Captured drawing hyperlink must own exactly one click relationship.",
    );
  return (parsed.value.elements ?? []).map(captureVerbatimXml).join("");
};

/** Materialize each modeled hyperlink against the actual owning ZIP relationship table. */
async function processNewHyperlinks(
  parts: DocxPart[],
  zip: ZipArchive,
  compressionLevel: number,
): Promise<void> {
  for (const { relsPath, blocks } of parts) {
    const resources = collectExternalHyperlinkResources(blocks);
    if (resources.length === 0) continue;
    // oxlint-disable-next-line no-await-in-loop -- rels parts are read and rewritten one at a time so each part's rId counter stays consistent
    const relsXml = await readRelsOrStub(zip, relsPath);
    const writer = relationshipsForSave(relsXml, relsPath);
    const relationships = relationshipsFromRoot(writer.root);
    const strictRelationshipNamespace =
      "http://purl.oclc.org/ooxml/officeDocument/relationships";
    const relationshipType = getChildElements(writer.root).some((child) =>
      getAttribute(child, null, "Type")?.startsWith(
        `${strictRelationshipNamespace}/`,
      ),
    )
      ? `${strictRelationshipNamespace}/hyperlink`
      : RELATIONSHIP_TYPES.hyperlink;
    const byTarget = new Map<string, string>();
    for (const relation of relationships.values()) {
      if (
        relation.type === RELATIONSHIP_TYPES.hyperlink &&
        relation.targetMode === "External" &&
        !byTarget.has(relation.target)
      ) {
        byTarget.set(relation.target, relation.id);
      }
    }
    const relEntries: Relationship[] = [];
    for (const resource of resources) {
      const { id, href } = externalHyperlinkTarget(resource);
      if (
        !href ||
        (id !== undefined &&
          matchesExternalHyperlink(relationships.get(id), href))
      )
        continue;
      let nextId = byTarget.get(href);
      if (nextId === undefined) {
        if (id !== undefined && !relationships.has(id)) nextId = id;
        else {
          do {
            nextId = writer.nextId();
          } while (relationships.has(nextId));
        }
        relationships.set(nextId, {
          id: nextId,
          type: RELATIONSHIP_TYPES.hyperlink,
          target: href,
          targetMode: "External",
        });
        byTarget.set(href, nextId);
        relEntries.push({
          id: nextId,
          type: relationshipType,
          target: href,
          targetMode: "External",
        });
      }
      switch (resource.type) {
        case "text":
          resource.hyperlink.rId = nextId;
          break;
        case "drawing": {
          const source = resource.image.hlinkClickSource;
          if (source !== undefined && source.rId === id && id !== undefined) {
            resource.image.hlinkClickSource = {
              xml: rebindCapturedDrawingLink({
                xml: source.xml,
                previousId: id,
                nextId,
              }),
              rId: nextId,
            };
          }
          resource.image.hlinkRId = nextId;
          delete resource.drawing.rawXml;
          delete resource.drawing.rawImageFingerprint;
          break;
        }
        default: {
          const unreachable: never = resource;
          panic(
            `Unsupported hyperlink resource ${JSON.stringify(unreachable)}`,
          );
        }
      }
    }
    if (relEntries.length > 0) {
      zip.set(relsPath, writer.withEntries(relEntries), {
        level: compressionLevel,
      });
    }
  }
}

// ============================================================================
// MAIN REPACKER
// ============================================================================

/**
 * Options for repacking DOCX
 */
export type RepackOptions = SaveDiagnosticOptions &
  DocumentBodyAuthorityOptions &
  SourceReplayOptions &
  HeaderFootersAsReadOptions & {
    /** Compression level (0-9, default: 6) */
    compressionLevel?: number;
    /** Whether to update modification date in docProps/core.xml */
    updateModifiedDate?: boolean;
    /** Custom modifier name for lastModifiedBy */
    modifiedBy?: string;
    /** Changed note paragraphs that must be serialized even without source paraIds. */
    changedNoteParaIds?: ReadonlySet<string>;
  };

/**
 * Bring the ids a package addresses itself by inside the bounds the format
 * gives them.
 *
 * Both bounds belong to the package rather than to a part, and neither is
 * something one serializer can see on its own. A revision `w:id` is unique
 * across the package, and one logical revision serializes as several physical
 * wrappers — a word diff cut around unchanged words, a revision split around a
 * hyperlink. A paragraph id is 31-bit, and a paragraph is referenced by id
 * from parts other than the one it lives in. So the passes run at the exits,
 * over every `word/*.xml` part including the ones a save left untouched.
 */
const normalizePackageIdsInZip = async ({
  zip,
  compressionLevel,
  xmlParts,
  validDocumentIds,
  spelling,
}: {
  zip: ZipArchive;
  compressionLevel: number;
  xmlParts: Map<string, string>;
  validDocumentIds: boolean;
  spelling: WrittenDocument["spelling"];
}): Promise<void> => {
  for (const [path, xml] of xmlParts) {
    if (path === "word/document.xml" && validDocumentIds) continue;
    assertValidOoxmlNumericIds(xml, path);
  }
  const normalizedParts = normalizeParaIdRangeInXmlParts(
    normalizeRevisionIdsInXmlParts(xmlParts),
  );
  for (const [path, xml] of await withParagraphIds({
    zip,
    parts: normalizedParts,
    spelling,
  }))
    normalizedParts.set(path, xml);
  for (const [path, xml] of normalizedParts) {
    if (xml !== xmlParts.get(path)) {
      assertValidOoxmlNumericIds(xml, path);
      zip.set(path, xml, { level: compressionLevel });
    }
  }
};

/**
 * The parts that give each paragraph lacking a paragraph id one on save, by
 * the rule the editor's ingest applies (`ensureParaIds`): ids a
 * paragraph holds stay, a fresh one is unique in the package and a pure
 * function of the part's markup, so a second save writes the same ids. A
 * signed package keeps its parts, and so does one the rule cannot read,
 * whether a part's XML or its stored bytes are what fail.
 */
const withParagraphIds = async ({
  zip,
  parts,
  spelling,
}: {
  zip: ZipArchive;
  parts: ReadonlyMap<string, string>;
  spelling: WrittenDocument["spelling"];
}): Promise<ReadonlyMap<string, string>> => {
  const entries = zip.paths();
  if (isDigitallySignedPackage(entries)) return new Map();
  try {
    const plan = await planParaIdsReading({
      written: spelling,
      entries,
      read: async (name) => {
        const known = parts.get(name);
        if (known !== undefined) return known;
        return (await zip.entry(name)?.text()) ?? null;
      },
    });
    return plan.updates;
  } catch (error) {
    if (error instanceof EnsureParaIdsError || error instanceof ZipError)
      return new Map();
    throw error;
  }
};

const EXTENDED_PROPERTIES_PATH = "docProps/app.xml";

/**
 * Read an optional `docProps/*` XML entry only when it is both readable from
 * the archive and syntactically valid XML. Malformed, DTD-bearing, or corrupt
 * entries return `undefined` so their original stored bytes pass through
 * unchanged on save.
 */
export const readOptionalDocPropsXml = async (
  zip: ZipArchive,
  path: string,
): Promise<string | undefined> => {
  const entry = zip.entry(path);
  if (!entry) {
    return undefined;
  }
  const read = await Result.tryPromise({
    try: async () => await entry.bytes(),
    catch: (cause) => cause,
  });
  if (Result.isError(read)) {
    if (
      read.error instanceof ZipError &&
      read.error.reason === "corrupt-entry"
    ) {
      return undefined;
    }
    throw read.error;
  }
  const xml = decodePartText(read.value, { byteOrderMark: "drop" });
  const preflight = Result.try({
    try: () => assertXmlResourceLimits({ xml, partPath: path }),
    catch: (cause) => cause,
  });
  if (Result.isError(preflight)) {
    if (
      preflight.error instanceof XmlResourceLimitError &&
      preflight.error.limit === "syntax"
    ) {
      return undefined;
    }
    throw preflight.error;
  }
  if (parseStreamingXml(xml).status !== "parsed") {
    return undefined;
  }
  return xml;
};

/**
 * Bring the application version the package states about itself into the form
 * the schema gives it. A package that holds no extended properties keeps
 * holding none.
 */
const normalizeAppVersionInZip = async (
  zip: ZipArchive,
  compressionLevel: number,
): Promise<void> => {
  const xml = await readOptionalDocPropsXml(zip, EXTENDED_PROPERTIES_PATH);
  if (xml === undefined) {
    return;
  }
  const normalized = normalizeAppVersionInExtendedProperties(xml);
  if (normalized !== xml) {
    zip.set(EXTENDED_PROPERTIES_PATH, normalized, { level: compressionLevel });
  }
};

const writtenPartIssues = (xml: string): string[] =>
  wellFormedXmlIssues(xml, { namespaces: "require-bound-prefixes" });

/**
 * Every XML part this save wrote is well-formed and binds each prefix it uses,
 * including each one a markup-compatibility list names, so a splice that
 * forgets a binding fails every save that reaches it. A part kept as read is
 * the source's own and is not judged, nor is each issue the part already had
 * in `source`, which a save that keeps its bytes carries over: any issue the
 * source did not have fails, whatever else it had. The check runs before the
 * id passes rewrite kept parts.
 */
const readValidatedPackageParts = async (
  zip: ZipArchive,
  { source, written }: PackageSource,
) => {
  let validDocumentIds = false;
  let spelling: WrittenDocument["spelling"];
  const xmlParts = new Map<string, string>();
  for (const file of zip.entries()) {
    const forIds = file.path.startsWith("word/") && file.path.endsWith(".xml");
    const validate =
      file.origin === ZIP_ENTRY_ORIGINS.WRITTEN &&
      /\.(?:xml|rels)$/iu.test(file.path);
    if (!forIds && !validate) continue;
    // oxlint-disable-next-line no-await-in-loop -- decode once and share the text with the package id passes
    const xml = await file.text();
    if (forIds) xmlParts.set(file.path, xml);
    if (!validate) continue;
    // Reconciliation and encoding can change the serialized text before the ZIP exit.
    let issues: string[];
    if (file.path === "word/document.xml") {
      const main = written?.xml === xml ? written : scanWrittenDocument(xml);
      validDocumentIds = main.validIds;
      if (main.spelling) spelling = { ...main.spelling, xml };
      issues = main.issues;
    } else issues = writtenPartIssues(xml);
    if (issues.length === 0) continue;
    // oxlint-disable-next-line no-await-in-loop -- read only for a part that failed
    const previous = await source?.entry(file.path)?.text();
    const carried = new Set(
      previous === undefined ? [] : writtenPartIssues(previous),
    );
    const issue = issues.find((each) => !carried.has(each));
    if (issue === undefined) continue;
    throw new DocxPackageFidelityError(
      `The save would write ${file.path} with ${issue}.`,
    );
  }
  return { xmlParts, validDocumentIds, spelling };
};

type PackageSource = {
  source?: ZipArchive | undefined;
  written?: WrittenDocument | undefined;
};

/**
 * Every pass a save owes the package as a whole, in one function so that the
 * full repack and the selective save cannot drift into running different ones.
 */
const normalizePackageOnSave = async (
  zip: ZipArchive,
  compressionLevel: number,
  source: PackageSource,
): Promise<void> => {
  const validated = await readValidatedPackageParts(zip, source);
  source.written = undefined;
  await normalizePackageIdsInZip({ zip, compressionLevel, ...validated });
  await normalizeAppVersionInZip(zip, compressionLevel);
};

/**
 * The single exit for a repacked package. Reconciliation runs here rather than
 * at each caller so no save path can emit a package whose relationships or
 * content types name a part it does not hold.
 */
const generateDocxZip = async (
  zip: ZipArchive,
  compressionLevel: number,
  context: PackageSource = {},
): Promise<ArrayBuffer> => {
  await reconcilePackageReferences(zip, compressionLevel, context.source);
  await normalizePackageOnSave(zip, compressionLevel, context);
  return zip
    .generate({ level: compressionLevel })
    .then((bytes) => bytes.buffer);
};

/**
 * Section facts of each source package's `word/document.xml`, keyed by the
 * source buffer. Hosts save repeatedly against one baseline buffer, often
 * through a fresh `Document` each time, so the buffer is the identity that
 * survives between saves. The facts are reused only while the part read from
 * it is still the same string, so a buffer rewritten in place is read again.
 */
const sourceDocumentSectionFacts = new WeakMap<
  ArrayBuffer,
  { xml: string; facts: DocumentSectionFacts }
>();

/** The source package's `word/document.xml`; its section facts are read on first use. */
type OriginalDocumentPart = {
  xml: string;
  sectionFacts: () => DocumentSectionFacts;
};

export const originalDocumentPart = (
  buffer: ArrayBuffer,
  xml: string | undefined,
): OriginalDocumentPart | undefined => {
  if (xml === undefined) {
    return undefined;
  }
  return {
    xml,
    sectionFacts: () => {
      const cached = sourceDocumentSectionFacts.get(buffer);
      if (cached?.xml === xml) {
        return cached.facts;
      }
      const facts = readDocumentSectionFacts(xml);
      sourceDocumentSectionFacts.set(buffer, { xml, facts });
      return facts;
    },
  };
};

type ParsedZipSource = {
  buffer: ArrayBuffer;
  zip: ZipArchive;
  document: OriginalDocumentPart | undefined;
  corePropertiesXml: string | undefined;
};

const parsedZipSources = new WeakMap<Document, ParsedZipSource>();

const loadParsedZipSource = async (
  document: Document,
  buffer: ArrayBuffer,
): Promise<ParsedZipSource> => {
  const cached = parsedZipSources.get(document);
  if (cached?.buffer === buffer) {
    return cached;
  }

  const zip = await readPackageForSave(buffer);
  removeUnsafeEntries(zip);
  const [documentXml, corePropertiesXml] = await Promise.all([
    zip.entry("word/document.xml")?.text(),
    readOptionalDocPropsXml(zip, "docProps/core.xml"),
  ]);
  const source = {
    buffer,
    zip,
    document: originalDocumentPart(buffer, documentXml),
    corePropertiesXml,
  };
  parsedZipSources.set(document, source);
  return source;
};

const cloneDocxZip = (source: ZipArchive): ZipArchive => source.clone();

type FinishRepackOptions = SaveDiagnosticOptions &
  DocumentBodyAuthorityOptions &
  SourceReplayOptions &
  HeaderFootersAsReadOptions & {
    document: Document;
    originalZip: ZipArchive;
    outputZip: ZipArchive;
    /** Whether the package was built for this document, its styles written. */
    seeded?: true;
    /** Undefined also where a source package has no main document part. */
    originalDocument: OriginalDocumentPart | undefined;
    originalCorePropertiesXml: string | undefined;
    compressionLevel: number;
    updateModifiedDate: boolean;
    modifiedBy?: string;
    changedNoteParaIds?: ReadonlySet<string>;
    sectionEndpointRemoval?: TrackedSectionEndpointRemoval;
    sectionReferenceRemovals?: readonly RemovedSectionReference[];
  };

const normalizeExportDrawingIds = ({
  package: docxPackage,
}: Document): void => {
  normalizeDrawingIds({
    documentBody: docxPackage.document,
    ...(docxPackage.headers !== undefined
      ? { headers: docxPackage.headers }
      : {}),
    ...(docxPackage.footers !== undefined
      ? { footers: docxPackage.footers }
      : {}),
    ...(docxPackage.footnotes !== undefined
      ? { footnotes: docxPackage.footnotes }
      : {}),
    ...(docxPackage.endnotes !== undefined
      ? { endnotes: docxPackage.endnotes }
      : {}),
  });
};

/** Keep export mutations off authority while retaining the source-buffer cache key. */
const cloneExportDocument = (sourceDocument: Document): Document => {
  const { originalBuffer, ...graph } = sourceDocument;
  const document = cloneDocumentWithParagraphPropertySources(graph);
  if (originalBuffer !== undefined) document.originalBuffer = originalBuffer;
  copyDocumentParagraphPropertySourceContract(document, sourceDocument);
  return document;
};

const finishRepack = async ({
  document: sourceDocument,
  originalZip,
  outputZip,
  seeded,
  originalDocument,
  originalCorePropertiesXml,
  compressionLevel,
  updateModifiedDate,
  modifiedBy,
  changedNoteParaIds,
  headerFootersAsRead,
  onDiagnostic,
  bodyAuthority,
  refilledParagraphs,
  sectionEndpointRemoval,
  sectionReferenceRemovals,
}: FinishRepackOptions): Promise<ArrayBuffer> => {
  const document = await materializeNewHeaderFooterParts(
    cloneExportDocument(sourceDocument),
    outputZip,
    compressionLevel,
  );
  await materializeEmbeddedMedia({
    document,
    zip: outputZip,
    compressionLevel,
  });
  await publishCopiedPackageParts({
    document,
    zip: outputZip,
    compressionLevel,
  });

  if (bodyAuthority === "canonical")
    await publishCanonicalImageResources({
      document,
      sourceZip: originalZip,
      zip: outputZip,
      compressionLevel,
      rebind: true,
    });
  const parts = collectDocxParts(document, outputZip);
  normalizeExportDrawingIds(document);
  await processNewImages(parts, outputZip, compressionLevel);
  await processNewHyperlinks(parts, outputZip, compressionLevel);

  assertValidFolioDocumentModel(
    document,
    "Cannot repack invalid DOCX document model",
  );

  applyReplyThreadMarkers(document);

  const documentXml = serializeDocument(
    document,
    originalDocument === undefined
      ? undefined
      : readRootNamespaceBindings(originalDocument.xml),
    {
      xml: originalDocument?.xml,
      onDiagnostic,
      bodyAuthority,
      refilledParagraphs,
    },
  );
  let written: WrittenDocument | undefined;
  if (originalDocument?.xml) {
    written = assertDocumentPackageFidelity({
      originalDocumentFacts: originalDocument.sectionFacts(),
      serializedDocumentXml: documentXml,
      doc: document,
      ...(sectionEndpointRemoval !== undefined && { sectionEndpointRemoval }),
      ...(sectionReferenceRemovals !== undefined && {
        sectionReferenceRemovals,
      }),
    });
  }
  await removeResolvedHeaderFooterParts({
    document,
    zip: outputZip,
    removedReferences: [
      ...(sectionReferenceRemovals ?? []),
      ...(sectionEndpointRemoval?.removedReferences ?? []),
    ],
    compressionLevel,
  });
  outputZip.set("word/document.xml", documentXml, { level: compressionLevel });

  await rebindWatermarkRelIds({
    document,
    zip: outputZip,
    compressionLevel,
    bodyAuthority,
  });

  await serializeHeadersFootersToZip({
    doc: document,
    zip: outputZip,
    compressionLevel,
    onDiagnostic,
    refilledParagraphs,
    ...(headerFootersAsRead === undefined ? {} : { headerFootersAsRead }),
  });

  await serializeNotesToZip({
    doc: document,
    originalZip,
    newZip: outputZip,
    compressionLevel,
    changedNoteParaIds,
  });

  await serializeNumberingIntoZip(
    document,
    originalZip,
    outputZip,
    compressionLevel,
  );
  // A seeded package already contains the definitions written by createDocumentSeedZip.
  if (seeded !== true)
    await serializeStylesIntoZip({
      doc: document,
      originalZip,
      newZip: outputZip,
      compressionLevel,
      bodyAuthority,
    });
  await serializeHeaderFooterSettingsIntoZip(
    document,
    outputZip,
    compressionLevel,
  );

  await serializeCommentsToZip(document, outputZip, compressionLevel);

  if (updateModifiedDate && originalCorePropertiesXml) {
    const updatedCoreProperties = updateCoreProperties(
      originalCorePropertiesXml,
      {
        updateModifiedDate,
        ...(modifiedBy !== undefined ? { modifiedBy } : {}),
      },
    );

    if (updatedCoreProperties !== originalCorePropertiesXml) {
      outputZip.set("docProps/core.xml", updatedCoreProperties, {
        level: compressionLevel,
      });
    }
  }

  return generateDocxZip(outputZip, compressionLevel, {
    source: originalZip,
    written,
  });
};

/**
 * Repack a Document into a valid DOCX file
 *
 * @param doc - Document with modified content
 * @param options - Optional repack options
 * @returns Promise resolving to DOCX as ArrayBuffer
 * @throws {Error} if document has no original buffer for round-trip
 */
type RepackDocxInternalOptions = {
  document: Document;
  options: RepackOptions;
  sectionEndpointRemoval?: TrackedSectionEndpointRemoval;
  sectionReferenceRemovals?: readonly RemovedSectionReference[];
};

async function repackDocxWithSectionEndpointRemoval({
  document: doc,
  options,
  sectionEndpointRemoval,
  sectionReferenceRemovals,
}: RepackDocxInternalOptions): Promise<ArrayBuffer> {
  if (isProtectedDocument(doc))
    throw new DocxPackageFidelityError(PROTECTED_READ_ONLY);
  // Validate we have an original buffer to base on
  if (!doc.originalBuffer) {
    panic(
      "Cannot repack document: no original buffer for round-trip. " +
        "Use createDocx() for new documents.",
    );
  }

  const {
    compressionLevel = 6,
    updateModifiedDate = true,
    modifiedBy,
    changedNoteParaIds,
    headerFootersAsRead,
  } = options;
  const exportDocument = withoutExhaustedComments(
    withoutOrphanCommentRanges(doc),
  );

  // Load the original ZIP
  const originalZip = await readPackageForSave(doc.originalBuffer);
  const [originalDocumentXml, originalCorePropertiesXml] = await Promise.all([
    originalZip.entry("word/document.xml")?.text(),
    readOptionalDocPropsXml(originalZip, "docProps/core.xml"),
  ]);

  removeUnsafeEntries(originalZip);
  const newZip = cloneDocxZip(originalZip);

  return finishRepack({
    document: exportDocument,
    originalZip,
    outputZip: newZip,
    originalDocument: originalDocumentPart(
      doc.originalBuffer,
      originalDocumentXml,
    ),
    originalCorePropertiesXml,
    compressionLevel,
    updateModifiedDate,
    onDiagnostic: options.onDiagnostic,
    bodyAuthority: options.bodyAuthority,
    refilledParagraphs: options.refilledParagraphs,
    ...(modifiedBy !== undefined ? { modifiedBy } : {}),
    ...(changedNoteParaIds !== undefined ? { changedNoteParaIds } : {}),
    ...(headerFootersAsRead !== undefined ? { headerFootersAsRead } : {}),
    ...(sectionEndpointRemoval !== undefined ? { sectionEndpointRemoval } : {}),
    ...(sectionReferenceRemovals !== undefined
      ? { sectionReferenceRemovals }
      : {}),
  });
}

export function repackDocx(
  doc: Document,
  options: RepackOptions = {},
): Promise<ArrayBuffer> {
  const sectionEndpointRemoval = consumeTrackedSectionEndpointRemoval(doc);
  const sectionReferenceRemovals = consumeSectionReferenceResolution(doc);
  return repackDocxWithSectionEndpointRemoval({
    document: doc,
    options,
    ...(sectionEndpointRemoval ? { sectionEndpointRemoval } : {}),
    sectionReferenceRemovals,
  });
}

/**
 * Repack a Document using raw content for more control
 *
 * @param doc - Document with modified content
 * @param rawContent - Original raw content from unzipDocx
 * @param options - Optional repack options
 * @returns Promise resolving to DOCX as ArrayBuffer
 */
export async function repackDocxFromRaw(
  doc: Document,
  rawContent: RawDocxContent,
  options: RepackOptions = {},
): Promise<ArrayBuffer> {
  if (isProtectedDocument(doc))
    throw new DocxPackageFidelityError(PROTECTED_READ_ONLY);
  const {
    compressionLevel = 6,
    updateModifiedDate = true,
    modifiedBy,
    changedNoteParaIds,
  } = options;
  let exportDocument = withoutExhaustedComments(
    withoutOrphanCommentRanges(cloneExportDocument(doc)),
  );

  // Start from every part of the original package; parts the save leaves
  // untouched pass through as their original compressed bytes.
  const newZip = rawContent.originalZip.clone();
  for (const path of newZip.paths()) {
    if (isUnsafePackagePath(path)) {
      newZip.delete(path);
    }
  }

  // Promote in-memory header/footer parts to real parts/relationships first, so
  // collectDocxParts sees them and processNewImages can write image relations
  // into a newly created header/footer's own rels.
  exportDocument = await materializeNewHeaderFooterParts(
    exportDocument,
    newZip,
    compressionLevel,
  );
  await materializeEmbeddedMedia({
    document: exportDocument,
    zip: newZip,
    compressionLevel,
  });

  if (options.bodyAuthority === "canonical")
    await publishCanonicalImageResources({
      document: exportDocument,
      sourceZip: rawContent.originalZip,
      zip: newZip,
      compressionLevel,
      rebind: true,
    });
  const parts = collectDocxParts(exportDocument, newZip);
  normalizeExportDrawingIds(exportDocument);
  await processNewImages(parts, newZip, compressionLevel);
  await processNewHyperlinks(parts, newZip, compressionLevel);

  assertValidFolioDocumentModel(
    exportDocument,
    "Cannot repack invalid DOCX document model",
  );

  // Give every reply comment its parent's anchor before serializing, so the
  // reply round-trips with matching commentRange markers + reference.
  applyReplyThreadMarkers(exportDocument);

  const documentXml = serializeDocument(
    exportDocument,
    rawContent.documentXml
      ? readRootNamespaceBindings(rawContent.documentXml)
      : undefined,
    {
      xml: rawContent.documentXml ?? undefined,
      onDiagnostic: options.onDiagnostic,
      bodyAuthority: options.bodyAuthority,
      refilledParagraphs: options.refilledParagraphs,
    },
  );
  let written: WrittenDocument | undefined;
  if (rawContent.documentXml) {
    written = assertDocumentPackageFidelity({
      originalDocumentFacts: readDocumentSectionFacts(rawContent.documentXml),
      serializedDocumentXml: documentXml,
      doc: exportDocument,
    });
  }
  newZip.set("word/document.xml", documentXml, { level: compressionLevel });

  // Rebind picture-watermark image rIds so each header references the image in
  // its own rels (materialization, run before image processing above, gave
  // coverage-created header parts a relationship target to anchor against).
  await rebindWatermarkRelIds({
    document: exportDocument,
    zip: newZip,
    compressionLevel,
    bodyAuthority: options.bodyAuthority,
  });

  // Serialize and update modified headers/footers
  await serializeHeadersFootersToZip({
    doc: exportDocument,
    zip: newZip,
    compressionLevel,
    onDiagnostic: options.onDiagnostic,
    refilledParagraphs: options.refilledParagraphs,
    ...(options.headerFootersAsRead === undefined
      ? {}
      : { headerFootersAsRead: options.headerFootersAsRead }),
  });
  await serializeHeaderFooterSettingsIntoZip(
    exportDocument,
    newZip,
    compressionLevel,
  );

  // Splice edited footnote/endnote bodies back into their parts (separators and
  // unedited notes stay byte-exact).
  await serializeNotesToZip({
    doc: exportDocument,
    originalZip: rawContent.originalZip,
    newZip,
    compressionLevel,
    changedNoteParaIds,
  });

  // Splice edited numbering definitions back into word/numbering.xml (untouched
  // definitions and the parts the model omits stay byte-exact).
  await serializeNumberingIntoZip(
    exportDocument,
    rawContent.originalZip,
    newZip,
    compressionLevel,
  );
  await serializeStylesIntoZip({
    doc: exportDocument,
    originalZip: rawContent.originalZip,
    newZip,
    compressionLevel,
    bodyAuthority: options.bodyAuthority,
  });

  // Serialize comments
  await serializeCommentsToZip(exportDocument, newZip, compressionLevel);

  // Optionally update core properties
  if (updateModifiedDate && rawContent.corePropsXml) {
    const updatedCoreProps = updateCoreProperties(rawContent.corePropsXml, {
      updateModifiedDate,
      ...(modifiedBy !== undefined ? { modifiedBy } : {}),
    });

    newZip.set("docProps/core.xml", updatedCoreProps, {
      level: compressionLevel,
    });
  }

  return generateDocxZip(newZip, compressionLevel, {
    source: rawContent.originalZip,
    written,
  });
}

// ============================================================================
// COMMENT PACKAGING HELPERS
// ============================================================================

export const COMMENTS_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";

export const COMMENTS_EXTENDED_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml";

export const COMMENTS_EXTENDED_PART = "word/commentsExtended.xml";
export const COMMENTS_EXTENDED_PART_LOWER = "word/commentsextended.xml";

/** How a document part reaches each comment part. */
const COMMENT_PART_PACKAGING = {
  comments: {
    contentType: COMMENTS_CONTENT_TYPE,
    relationshipType: RELATIONSHIP_TYPES.comments,
  },
  commentsExtended: {
    contentType: COMMENTS_EXTENDED_CONTENT_TYPE,
    relationshipType: RELATIONSHIP_TYPES.commentsExtended,
  },
} as const;

export type CommentPart = {
  kind: keyof typeof COMMENT_PART_PACKAGING;
  /** The part, as the archive names it. */
  path: string;
};

export const COMMENTS_RELS_PART = "word/_rels/document.xml.rels";

const commentPartRelationship = ({ kind, path }: CommentPart) => ({
  relsPath: COMMENTS_RELS_PART,
  type: COMMENT_PART_PACKAGING[kind].relationshipType,
  partPath: path,
});

// Pure [Content_Types].xml / .rels transforms for a comment part. Shared by
// the full-repack and selective save paths so both add and remove the part's
// override and relationship the same way (see syncCommentsExtendedPart).

export const withCommentPartContentType = (
  contentTypesXml: string,
  { kind, path }: CommentPart,
): string =>
  ensureContentTypePart(contentTypesXml, {
    partName: `/${path}`,
    contentType: COMMENT_PART_PACKAGING[kind].contentType,
  });

/** Throws when the document's relationships part is none: the comments it needs would be unreachable. */
export const withCommentPartRelationship = (
  relsXml: string,
  part: CommentPart,
): string => {
  const next = withPartRelationship(relsXml, commentPartRelationship(part));
  if (next === null)
    throw new DocxPackageFidelityError(
      "Cannot relate comments to a document with an invalid relationships part.",
    );
  return next;
};

// ============================================================================
// SELECTIVE UPDATES
// ============================================================================

/**
 * Update only document.xml in a DOCX buffer (minimal changes)
 *
 * @param originalBuffer - Original DOCX as ArrayBuffer
 * @param newDocumentXml - New document.xml content
 * @param options - Optional repack options
 * @returns Promise resolving to DOCX as ArrayBuffer
 */
export async function updateDocumentXml(
  originalBuffer: ArrayBuffer,
  newDocumentXml: string,
  options: RepackOptions = {},
): Promise<ArrayBuffer> {
  const { compressionLevel = 6 } = options;

  // Load original ZIP
  const zip = await readPackageForSave(originalBuffer);

  // Update document.xml
  zip.set("word/document.xml", newDocumentXml, { level: compressionLevel });

  // Generate new DOCX
  return zip
    .generate({ level: compressionLevel })
    .then((bytes) => bytes.buffer);
}

/**
 * Update a specific XML file in a DOCX buffer
 *
 * @param originalBuffer - Original DOCX as ArrayBuffer
 * @param path - Path within the ZIP (e.g., "word/styles.xml")
 * @param content - New XML content
 * @param options - Optional repack options
 * @returns Promise resolving to DOCX as ArrayBuffer
 */
export async function updateXmlFile(
  originalBuffer: ArrayBuffer,
  path: string,
  content: string,
  options: RepackOptions = {},
): Promise<ArrayBuffer> {
  const { compressionLevel = 6 } = options;

  const zip = await readPackageForSave(originalBuffer);

  zip.set(path, content, { level: compressionLevel });

  return zip
    .generate({ level: compressionLevel })
    .then((bytes) => bytes.buffer);
}

/**
 * Update multiple files in a DOCX buffer
 *
 * @param originalBuffer - Original DOCX as ArrayBuffer
 * @param updates - Map of path -> content for files to update
 * @param options - Optional repack options
 * @returns Promise resolving to DOCX as ArrayBuffer
 */
export async function updateMultipleFiles(
  originalBuffer: ArrayBuffer,
  updates: Map<string, string | ArrayBuffer>,
  options: RepackOptions = {},
): Promise<ArrayBuffer> {
  const zip = await readPackageForSave(originalBuffer);
  return applyUpdatesToZip(zip, updates, options);
}

/**
 * Apply file updates to an already-loaded ZipArchive instance and generate the output.
 * Use this when the zip is already loaded to avoid a redundant decompression pass.
 *
 * This is the selective save's exit, so it owes the package the same passes
 * {@link generateDocxZip} runs: a save that rewrites only the changed
 * paragraphs still has to see the parts it left alone, both to know which
 * revision ids are free and because an out-of-range paragraph id, or a
 * malformed application version, can sit in a part it never touched.
 */
export async function applyUpdatesToZip(
  zip: ZipArchive,
  updates: Map<string, string | ArrayBuffer>,
  options: RepackOptions = {},
): Promise<ArrayBuffer> {
  const { compressionLevel = 6 } = options;
  // Shares the read bytes; holds each part as it was before these updates.
  const source = zip.clone();

  for (const [path, content] of updates) {
    zip.set(
      path,
      typeof content === "string"
        ? encodeUtf8(content)
        : new Uint8Array(content),
      { level: compressionLevel },
    );
  }

  await normalizePackageOnSave(zip, compressionLevel, { source });

  return (await zip.generate({ level: compressionLevel })).buffer;
}

// ============================================================================
// RELATIONSHIP MANAGEMENT
// ============================================================================

/**
 * Add a new relationship to document.xml.rels
 *
 * @param originalBuffer - Original DOCX as ArrayBuffer
 * @param relationship - New relationship to add
 * @returns Promise resolving to { buffer: ArrayBuffer, rId: string }
 */
export async function addRelationship(
  originalBuffer: ArrayBuffer,
  relationship: {
    type: string;
    target: string;
    targetMode?: "External" | "Internal";
  },
): Promise<{ buffer: ArrayBuffer; rId: string }> {
  const zip = await readPackageForSave(originalBuffer);

  // Read existing relationships
  const relsPath = "word/_rels/document.xml.rels";
  const relsXml = await readRelsOrStub(zip, relsPath);

  const writer = relationshipsForSave(relsXml, relsPath);
  const newRId = writer.nextId();
  const updatedRelsXml = writer.withEntries([{ ...relationship, id: newRId }]);

  // Update the ZIP
  zip.set(relsPath, updatedRelsXml);

  const buffer = (await zip.generate({ level: 6 })).buffer;

  return { buffer, rId: newRId };
}

/**
 * Add a media file to the DOCX
 *
 * @param originalBuffer - Original DOCX as ArrayBuffer
 * @param filename - Filename for the media (e.g., "image1.png")
 * @param data - Binary data for the media file
 * @param mimeType - MIME type (e.g., "image/png")
 * @returns Promise resolving to { buffer: ArrayBuffer, rId: string, path: string }
 */
export async function addMedia(
  originalBuffer: ArrayBuffer,
  filename: string,
  data: ArrayBuffer,
  mimeType: string,
): Promise<{ buffer: ArrayBuffer; rId: string; path: string }> {
  const zip = await readPackageForSave(originalBuffer);

  // Determine media path
  const mediaPath = `word/media/${filename}`;

  // Add media file
  zip.set(mediaPath, new Uint8Array(data));

  // Add relationship
  const relResult = await addRelationship(
    (await zip.generate({ compression: "store" })).buffer,
    {
      type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
      target: `media/${filename}`,
    },
  );

  // Update content types if needed
  const contentTypesFile = zip.entry("[Content_Types].xml");
  if (contentTypesFile) {
    const contentTypesXml = await contentTypesFile.text();
    const extension = filename.split(".").pop()?.toLowerCase() || "";

    // Check if extension is already registered
    const hasExtension = contentTypesXml.includes(`Extension="${extension}"`);

    if (!hasExtension && extension) {
      // Add content type for this extension
      const contentType = getContentTypeForExtension(extension, mimeType);
      const extensionElement = `<Default Extension="${extension}" ContentType="${contentType}"/>`;

      // Insert after other defaults
      const updatedContentTypes = contentTypesXml.replace(
        "</Types>",
        `${extensionElement}</Types>`,
      );

      const finalZip = await readPackageForSave(relResult.buffer);
      finalZip.set("[Content_Types].xml", updatedContentTypes);

      return {
        buffer: (await finalZip.generate({ level: 6 })).buffer,
        rId: relResult.rId,
        path: mediaPath,
      };
    }
  }

  return {
    buffer: relResult.buffer,
    rId: relResult.rId,
    path: mediaPath,
  };
}

// ============================================================================
// HEADER/FOOTER SERIALIZATION
// ============================================================================

/**
 * Collect serialized header/footer XML updates from the document model.
 * Uses the relationship map to resolve rId → filename.
 */
const HEADER_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
const FOOTER_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";

/**
 * A header/footer is "unmaterialized" when it lives in the package map but its
 * rId has no resolvable relationship in `document.xml.rels` — i.e. it was
 * created in memory (header editor, watermark coverage) and still lacks a part,
 * relationship, and `[Content_Types]` entry. The selective fast-path can't
 * register those, so it must bail to a full repack when this returns true.
 */
export function hasUnmaterializedHeaderFooter(doc: Document): boolean {
  const rels = doc.package.relationships;
  const hasNew = (
    map: Map<string, HeaderFooter> | undefined,
    type: string,
  ): boolean => {
    if (!map) {
      return false;
    }
    for (const rId of map.keys()) {
      const rel = rels?.get(rId);
      if (!rel || rel.type !== type || !rel.target) {
        return true;
      }
    }
    return false;
  };
  return (
    hasNew(doc.package.headers, RELATIONSHIP_TYPES.header) ||
    hasNew(doc.package.footers, RELATIONSHIP_TYPES.footer)
  );
}

function findMaxHeaderFooterNum(
  zip: ZipArchive,
  prefix: "header" | "footer",
): number {
  let max = 0;
  const pattern = new RegExp(`^word/${prefix}(\\d+)\\.xml$`, "u");
  for (const relativePath of zip.paths()) {
    const m = pattern.exec(relativePath);
    if (m) {
      // SAFETY: capture group [1] always present when the regex matches.
      const num = Number.parseInt(m[1]!, 10);
      if (num > max) {
        max = num;
      }
    }
  }
  return max;
}

/**
 * Materialize header/footer parts created in memory (rId present in the package
 * map, absent from `document.xml.rels`). For each: mint a `word/<prefix>N.xml`
 * target, add a document relationship under the *existing* rId (a valid NCName,
 * so the section's `<w:headerReference r:id>` keeps resolving without rewriting
 * document.xml), and a `[Content_Types].xml` Override. The part body is written
 * afterwards by `serializeHeadersFootersToZip`, which can now resolve the new
 * relationship.
 */
async function materializeNewHeaderFooterParts(
  doc: Document,
  zip: ZipArchive,
  compressionLevel: number,
): Promise<Document> {
  if (!doc.package.headers?.size && !doc.package.footers?.size) return doc;
  // Registration belongs to this output; a later inverse still uses the input source ZIP.
  doc = {
    ...doc,
    package: {
      ...doc.package,
      relationships: new Map(doc.package.relationships),
      ...(doc.package.headers === undefined
        ? {}
        : { headers: new Map(doc.package.headers) }),
      ...(doc.package.footers === undefined
        ? {}
        : { footers: new Map(doc.package.footers) }),
    },
  };
  const rels =
    doc.package.relationships ?? panic("The export owns its relationship map.");

  const relEntries: Relationship[] = [];
  const contentTypeParts: { partName: string; contentType: string }[] = [];
  let maxHeaderNum = findMaxHeaderFooterNum(zip, "header");
  let maxFooterNum = findMaxHeaderFooterNum(zip, "footer");
  // The zip's document rels may hold relationships the model map does not
  // (the fresh-document seed writes styles/numbering/settings rels directly),
  // so they count as taken ids too.
  const relsPath = "word/_rels/document.xml.rels";
  const relsXml = await readRelsOrStub(zip, relsPath);
  // Reserve ids held by the model even before their parts materialize.
  const writer = relationshipsForSave(relsXml, relsPath, [
    ...rels.keys(),
    ...(doc.package.headers?.keys() ?? []),
    ...(doc.package.footers?.keys() ?? []),
  ]);

  const zipRels = relationshipsFromRoot(writer.root);
  const remapRefs = (
    refs: { rId: string }[] | undefined,
    oldRId: string,
    newRId: string,
  ): void => {
    for (const ref of refs ?? []) {
      if (ref.rId === oldRId) {
        ref.rId = newRId;
      }
    }
  };

  const materialize = (
    map: Map<string, HeaderFooter> | undefined,
    relType: string,
    prefix: "header" | "footer",
    contentType: string,
    isHeader: boolean,
  ): void => {
    if (!map) {
      return;
    }
    for (const rId of [...map.keys()]) {
      const registered = zipRels.get(rId);
      const existing = registered ?? rels.get(rId);
      if (existing && existing.type === relType && existing.target) {
        rels.set(rId, existing);
        const path = resolveRelativePath(relsPath, existing.target);
        contentTypeParts.push({ partName: `/${path}`, contentType });
        if (!registered)
          relEntries.push({ id: rId, type: relType, target: existing.target });
        continue;
      }
      // When the id is already taken by an unrelated relationship, mint a fresh
      // one and re-point the section references — reusing it would duplicate the
      // id or resolve the header reference to the wrong (non-header) target.
      let effectiveRId = rId;
      if (existing) {
        effectiveRId = writer.nextId();
        const headerFooter = map.get(rId);
        if (headerFooter) {
          map.delete(rId);
          map.set(effectiveRId, headerFooter);
        }
        const body = doc.package.document;
        doc.package.document = {
          ...body,
          content: updateSectionBreaks(
            body.content,
            ({ paragraph, properties }) =>
              cloneParagraphWithPropertySource(paragraph, {
                sectionProperties: structuredClone(properties),
              }),
          ),
          ...(body.finalSectionProperties === undefined
            ? {}
            : {
                finalSectionProperties: structuredClone(
                  body.finalSectionProperties,
                ),
              }),
        };
        for (const { properties } of sectionBreaks(
          doc.package.document.content,
        )) {
          remapRefs(
            isHeader
              ? properties.headerReferences
              : properties.footerReferences,
            rId,
            effectiveRId,
          );
        }
        const finalProps = doc.package.document.finalSectionProperties;
        remapRefs(
          isHeader
            ? finalProps?.headerReferences
            : finalProps?.footerReferences,
          rId,
          effectiveRId,
        );
      }
      const num = prefix === "header" ? ++maxHeaderNum : ++maxFooterNum;
      const filename = `${prefix}${num}.xml`;
      rels.set(effectiveRId, {
        id: effectiveRId,
        type: relType,
        target: filename,
      });
      relEntries.push({ id: effectiveRId, type: relType, target: filename });
      contentTypeParts.push({ partName: `/word/${filename}`, contentType });
    }
  };

  materialize(
    doc.package.headers,
    RELATIONSHIP_TYPES.header,
    "header",
    HEADER_CONTENT_TYPE,
    true,
  );
  materialize(
    doc.package.footers,
    RELATIONSHIP_TYPES.footer,
    "footer",
    FOOTER_CONTENT_TYPE,
    false,
  );

  const compressionOptions = { level: compressionLevel };
  if (relEntries.length > 0)
    zip.set(relsPath, writer.withEntries(relEntries), compressionOptions);

  const ctFile = zip.entry("[Content_Types].xml");
  if (ctFile) {
    const original = await ctFile.text();
    const updated = registerContentTypeParts(original, contentTypeParts);
    if (updated !== original)
      zip.set("[Content_Types].xml", updated, compressionOptions);
  }
  return doc;
}

/**
 * A picture watermark is "model-driven" when its raw VML was cleared (so the
 * serializer synthesizes `<v:imagedata r:id>` from `imageRId`). Its image
 * relationship may need rebinding into the header's own rels — work only the
 * full-repack path does — so the selective fast-path bails whenever any such
 * watermark is present, regardless of header count (a single header's rId could
 * have been set without yet resolving in that header's rels).
 */
export function hasModelDrivenPictureWatermark(doc: Document): boolean {
  const headers = doc.package.headers;
  if (!headers) {
    return false;
  }
  for (const hf of headers.values()) {
    if (hf.watermark?.kind === "picture" && !hf.rawWatermarkXml) {
      return true;
    }
  }
  return false;
}

/**
 * Rebind each picture watermark's `imageRId` so it resolves in its own header
 * part's rels. A watermark propagated across headers (or onto a header created
 * by coverage) carries the source header's rId, which is meaningless in a
 * sibling header's `word/_rels/header*.xml.rels`. Per header: keep the rId if
 * it already resolves; otherwise reuse an existing relationship to the same
 * media target, or mint a new one. Media bytes are materialized before this step. Raw watermark XML
 * changes only when its image relationship must be rebound.
 */
type RebindWatermarkRelIdsOptions = {
  document: Document;
  zip: ZipArchive;
  compressionLevel: number;
  bodyAuthority: "canonical" | "model" | undefined;
};
async function rebindWatermarkRelIds({
  document: doc,
  zip,
  compressionLevel,
  bodyAuthority,
}: RebindWatermarkRelIdsOptions): Promise<void> {
  const rels = doc.package.relationships;
  const headers = doc.package.headers;
  if (!headers) return;
  if (!rels) {
    if (
      bodyAuthority === "canonical" &&
      [...headers.values()].some(
        ({ watermark }) => watermark?.kind === "picture",
      )
    )
      throw new DocxPackageFidelityError(
        "A canonical picture watermark has no header relationship map",
      );
    return;
  }

  type PendingHeader = {
    watermark: Extract<Watermark, { kind: "picture" }>;
    header: HeaderFooter;
    relsPath: string;
    partPath: string;
  };
  const pending: PendingHeader[] = [];
  for (const [rId, hf] of headers) {
    const watermark = hf.watermark;
    if (!watermark || watermark.kind !== "picture") {
      continue;
    }
    const rel = rels.get(rId);
    if (!rel?.target) {
      if (bodyAuthority === "canonical")
        throw new DocxPackageFidelityError(
          `A canonical picture watermark has no header target for ${rId}`,
        );
      continue;
    }
    pending.push({
      watermark,
      header: hf,
      relsPath: headerFooterRelsPath(rel.target),
      partPath: headerFooterFilename(rel.target),
    });
  }
  if (pending.length === 0) {
    return;
  }

  // Read every header's rels (keyed by path), not only the ones being rebound:
  // the canonical image may live in a header whose own watermark is raw-replayed
  // (not pending). `document.xml.rels` is excluded — header rIds and body rIds
  // both start at rId1, so it could resolve a watermark to an unrelated body
  // image sharing the rId.
  const relsXmlByPath = new Map<string, string>();
  const headerRelsPaths = new Set<string>(pending.map((p) => p.relsPath));
  for (const rel of rels.values()) {
    if (rel.type === RELATIONSHIP_TYPES.header && rel.target) {
      headerRelsPaths.add(headerFooterRelsPath(rel.target));
    }
  }
  for (const relsPath of headerRelsPaths) {
    // oxlint-disable-next-line no-await-in-loop -- sequential rels reads populate the shared relsXmlByPath map keyed by path
    relsXmlByPath.set(relsPath, await readRelsOrStub(zip, relsPath));
  }

  // The canonical image a watermark points at: an embedded media part (as a
  // package-absolute path) or an external (linked) URL.
  type CanonicalImage =
    { mode: "internal"; absolute: string } | { mode: "external"; url: string };

  const relImage = (
    rel: { type: string; target?: string; targetMode?: string } | undefined,
    relsPath: string,
  ): CanonicalImage | undefined => {
    if (rel?.type !== RELATIONSHIP_TYPES.image || !rel.target) {
      return undefined;
    }
    return rel.targetMode === "External"
      ? { mode: "external", url: rel.target }
      : {
          mode: "internal",
          absolute: resolveRelativePath(relsPath, rel.target),
        };
  };

  const sameImage = (a: CanonicalImage, b: CanonicalImage): boolean =>
    a.mode === "internal" && b.mode === "internal"
      ? a.absolute === b.absolute
      : a.mode === "external" && b.mode === "external" && a.url === b.url;

  // The source header is the one whose own rels maps the rId to an image.
  const resolveCanonical = (imageRId: string): CanonicalImage | undefined => {
    for (const [relsPath, xml] of relsXmlByPath) {
      const canonical = relImage(
        parseRelationships(xml).get(imageRId),
        relsPath,
      );
      if (canonical) {
        return canonical;
      }
    }
    return undefined;
  };

  const changedPaths = new Set<string>();
  for (const { watermark, header, relsPath, partPath } of pending) {
    // Anchored at parse time (imageTarget, embedded or external); fall back to
    // a scan only for watermarks built without a parsed source.
    let canonical: CanonicalImage | undefined;
    if (watermark.imageTarget !== undefined) {
      if (watermark.imageTargetExternal) {
        // Defense in depth: the watermark dialogs validate the scheme before
        // calling onApply, but a `Watermark` can also arrive from a
        // programmatically-built document (API/import). Never emit an
        // external relationship for a non-http(s) target — that would let a
        // `file:` URL or UNC path into the exported package's relationships.
        // Fall back to whatever the rId already resolves to (or drop it,
        // same as an orphaned rId) rather than trusting the raw string.
        if (
          bodyAuthority === "canonical" &&
          !isAllowedExternalWatermarkImageUrl(watermark.imageTarget)
        )
          throw new DocxPackageFidelityError(
            "A canonical picture watermark has an unsafe external target",
          );
        canonical = isAllowedExternalWatermarkImageUrl(watermark.imageTarget)
          ? { mode: "external", url: watermark.imageTarget }
          : resolveCanonical(watermark.imageRId);
      } else {
        canonical = { mode: "internal", absolute: watermark.imageTarget };
      }
    } else {
      canonical = resolveCanonical(watermark.imageRId);
    }
    if (!canonical) {
      if (bodyAuthority === "canonical")
        throw new DocxPackageFidelityError(
          "A canonical picture watermark image cannot be resolved",
        );
      continue; // Orphaned rId with no embedded media anywhere — cannot invent.
    }
    if (
      bodyAuthority === "canonical" &&
      canonical.mode === "internal" &&
      !zip.entry(canonical.absolute)
    )
      throw new DocxPackageFidelityError(
        "A canonical picture watermark image part is missing",
      );

    const relsXml = relsXmlByPath.get(relsPath) ?? EMPTY_RELS_XML;
    const localRels = parseRelationships(relsXml);
    const local = relImage(localRels.get(watermark.imageRId), relsPath);
    if (local && sameImage(local, canonical)) {
      // Already resolves to the canonical image. (A local rId resolving to a
      // *different* image — header rIds repeat across parts — must still be
      // rebound.)
      continue;
    }

    const addImage = (requestedId?: string) => {
      const writer = relationshipsForSave(relsXml, relsPath);
      const id = requestedId ?? writer.nextId();
      const type = RELATIONSHIP_TYPES.image;
      relsXmlByPath.set(
        relsPath,
        writer.withEntries([
          canonical.mode === "external"
            ? { id, type, target: canonical.url, targetMode: "External" }
            : {
                id,
                type,
                target: relativeTarget(partPath, canonical.absolute),
              },
        ]),
      );
      changedPaths.add(relsPath);
      return id;
    };
    if (bodyAuthority === "canonical") {
      if (localRels.has(watermark.imageRId))
        throw new DocxPackageFidelityError(
          `A canonical picture watermark relationship ${watermark.imageRId} has a conflicting target`,
        );
      addImage(watermark.imageRId);
      continue;
    }

    // Reuse an existing relationship to the same image, else mint one. An
    // external image keeps its URL and TargetMode="External".
    let resolvedRId: string | undefined;
    for (const [id, rel] of localRels) {
      const image = relImage(rel, relsPath);
      if (image && sameImage(image, canonical)) {
        resolvedRId = id;
        break;
      }
    }
    if (!resolvedRId) {
      resolvedRId = addImage();
    }
    if (header.rawWatermarkXml && watermark.imageRId !== resolvedRId) {
      header.rawWatermarkXml =
        rebindDrawingImageRelationship({
          xml: header.rawWatermarkXml,
          previousId: watermark.imageRId,
          nextId: resolvedRId,
        }) ?? panic("A watermark lost its embedded image relationship");
    }
    watermark.imageRId = resolvedRId;
  }

  const compressionOptions = { level: compressionLevel };
  for (const path of changedPaths) {
    const xml = relsXmlByPath.get(path);
    if (xml) {
      zip.set(path, xml, compressionOptions);
    }
  }
}

/**
 * Re-serialize every header/footer the model still owns, keyed by part path.
 *
 * `sourceZip` supplies each part as it stands before the save so the rebuilt
 * root can keep any prefix binding only the source document declared.
 */
type CollectHeaderFooterUpdatesOptions = SaveDiagnosticOptions &
  SourceReplayOptions &
  HeaderFootersAsReadOptions & {
    sourceZip: ZipArchive;
  };

export type HeaderFootersAsReadOptions = {
  /**
   * The headers and footers, by relationship id, as the model held them when
   * it read the source package. A part still holding that model stays as the
   * source wrote it: a model cannot hold everything a part states (an
   * insertion of nothing, say), so one written from it would lose that.
   */
  headerFootersAsRead?: ReadonlyMap<string, HeaderFooter>;
};

const headerFooterModelJson = new WeakMap<HeaderFooter, string>();

/** A part's model, without the source text a save replays it from. */
const headerFooterModelOf = (part: HeaderFooter): string => {
  const known = headerFooterModelJson.get(part);
  if (known !== undefined) return known;
  const {
    verbatimXml: _xml,
    verbatimFingerprint: _fingerprint,
    ...model
  } = part;
  const json = canonicalJson(model);
  headerFooterModelJson.set(part, json);
  return json;
};

const heldAsRead = (
  part: HeaderFooter,
  read: HeaderFooter | undefined,
): boolean =>
  read !== undefined &&
  (read === part || headerFooterModelOf(read) === headerFooterModelOf(part));

export async function collectHeaderFooterUpdates(
  doc: Document,
  {
    sourceZip,
    onDiagnostic,
    headerFootersAsRead,
    refilledParagraphs,
  }: CollectHeaderFooterUpdatesOptions,
): Promise<Map<string, string>> {
  const updates = new Map<string, string>();
  const rels = doc.package.relationships;
  if (!rels) {
    return updates;
  }

  const documentRelsPath = "word/_rels/document.xml.rels";
  const parts: {
    map: Map<string, HeaderFooter> | undefined;
    type: string;
  }[] = [
    { map: doc.package.headers, type: RELATIONSHIP_TYPES.header },
    { map: doc.package.footers, type: RELATIONSHIP_TYPES.footer },
  ];

  for (const { map, type } of parts) {
    if (!map) {
      continue;
    }
    for (const [rId, headerFooter] of map.entries()) {
      const rel = rels.get(rId);
      if (rel && rel.type === type && rel.target) {
        const path = resolveRelativePath(documentRelsPath, rel.target);
        const sourceFile = findZipEntryCaseInsensitive(
          sourceZip,
          path.toLowerCase(),
        );
        if (
          sourceFile !== null &&
          !holdsRefilled(headerFooter.content, refilledParagraphs) &&
          heldAsRead(headerFooter, headerFootersAsRead?.get(rId))
        )
          continue;
        const bindings = sourceFile
          ? readRootNamespaceBindings(await sourceFile.text())
          : new Map<string, string>();
        updates.set(
          path,
          serializeHeaderFooter(headerFooter, {
            path,
            bindings,
            claimed: doc.package.foreignNamespaces,
            onDiagnostic,
            originalBuffer: doc.originalBuffer,
            refilledParagraphs,
          }),
        );
      }
    }
  }

  return updates;
}

/**
 * Serialize modified headers and footers into the ZIP
 */
type SerializeHeadersFootersOptions = SaveDiagnosticOptions &
  SourceReplayOptions &
  HeaderFootersAsReadOptions & {
    doc: Document;
    zip: ZipArchive;
    compressionLevel: number;
  };
async function serializeHeadersFootersToZip({
  doc,
  zip,
  compressionLevel,
  onDiagnostic,
  headerFootersAsRead,
  refilledParagraphs,
}: SerializeHeadersFootersOptions): Promise<void> {
  const compressionOptions = { level: compressionLevel };
  for (const [filename, xml] of await collectHeaderFooterUpdates(doc, {
    sourceZip: zip,
    onDiagnostic,
    refilledParagraphs,
    ...(headerFootersAsRead === undefined ? {} : { headerFootersAsRead }),
  })) {
    zip.set(filename, xml, compressionOptions);
  }
}

/**
 * Write edited footnote/endnote bodies into the repacked ZIP.
 *
 * The full repack rebuilds document.xml from the model, but note parts are
 * preserved from the original ZIP: the model only retains the normal notes, so
 * re-emitting the whole part would drop the separator / continuationSeparator
 * notes Word requires. Instead each edited note paragraph is spliced by `paraId`
 * into the ORIGINAL part, so an edited note gets the model content while
 * separators and every unedited note stay byte-exact.
 *
 * Full repack has no change-tracking signal, so "edited" is detected by
 * comparing the current model's note serialization against a BASELINE that
 * re-parses and re-serializes the original part. Both go through the same
 * parse+serialize, so an unedited note matches its baseline and is left
 * verbatim; only a genuine body edit differs and is spliced. A note the part
 * already has carries its own reference mark, or none, in the model; only a
 * note new to the part is given one.
 */
/**
 * What `newZip` holds before the notes are written: a copy of `originalZip`,
 * whose unchanged note parts stay as they are, or another saved package,
 * whose note parts the original holds are written from it, unchanged or not,
 * and whose others are left alone.
 */
type NoteOutput = "originalCopy" | "otherPackage";

type SerializeNotesToZipOptions = {
  doc: Document;
  originalZip: ZipArchive;
  newZip: ZipArchive;
  compressionLevel: number;
  changedNoteParaIds: ReadonlySet<string> | undefined;
  output?: NoteOutput;
};

type NotePartSerializations = Pick<PatchNotePartIntoZipOptions, "fromOriginal">;

/** The model's notes of one kind as a note part, and the source part's baseline. */
const notePartSerializations = (
  doc: Document,
  elementName: "footnote" | "endnote",
): NotePartSerializations => {
  if (elementName === "footnote") {
    return {
      fromOriginal: (xml) => {
        const bindings = readRootNamespaceBindings(xml);
        const footnotes = spelledForKeptRoot({
          bindings,
          claimed: doc.package.foreignNamespaces,
          model: doc.package.footnotes ?? [],
        });
        const source = spelledForKeptRoot({
          bindings,
          claimed: doc.package.foreignNamespaces,
          model: sourceWithDocumentPrefixes(
            parseFootnotes(xml).getNormalFootnotes(),
            doc.package,
          ),
        });
        return {
          currentXml: serializeFootnotes(footnotes, bindings),
          baselineXml: serializeFootnotes(source, bindings),
          replacementXml: serializeNewFootnotesPart(footnotes, {
            sourceBindings: bindings,
            document: doc,
            sourceNoteIds: new Set(source.map(({ id }) => id)),
          }),
        };
      },
    };
  }

  return {
    fromOriginal: (xml) => {
      const bindings = readRootNamespaceBindings(xml);
      const endnotes = spelledForKeptRoot({
        bindings,
        claimed: doc.package.foreignNamespaces,
        model: doc.package.endnotes ?? [],
      });
      const source = spelledForKeptRoot({
        bindings,
        claimed: doc.package.foreignNamespaces,
        model: sourceWithDocumentPrefixes(
          parseEndnotes(xml).getNormalEndnotes(),
          doc.package,
        ),
      });
      return {
        currentXml: serializeEndnotes(endnotes, bindings),
        baselineXml: serializeEndnotes(source, bindings),
        replacementXml: serializeNewEndnotesPart(endnotes, {
          sourceBindings: bindings,
          document: doc,
          sourceNoteIds: new Set(source.map(({ id }) => id)),
        }),
      };
    },
  };
};

type PatchNotePartXmlOptions = {
  doc: Document;
  elementName: "footnote" | "endnote";
  originalXml: string;
  changedParaIds: ReadonlySet<string>;
};

/**
 * The source note part patched from the model as a repack patches it: changed
 * paragraphs spliced, a note whose shape changed (a table, a row, a cell's
 * properties, a row-level revision) rewritten whole, every other note
 * byte-exact. See {@link buildPatchedNotePartXml}.
 */
export const patchNotePartXml = ({
  doc,
  elementName,
  originalXml,
  changedParaIds,
}: PatchNotePartXmlOptions): NotePartPatch => {
  const { fromOriginal } = notePartSerializations(doc, elementName);
  const { currentXml, baselineXml, replacementXml } = fromOriginal(originalXml);
  return buildPatchedNotePartXml({
    originalXml,
    baselineXml,
    serializedXml: currentXml,
    replacementXml,
    elementName,
    changedParaIds,
  });
};

async function serializeNotesToZip({
  doc,
  originalZip,
  newZip,
  compressionLevel,
  changedNoteParaIds,
  output = "originalCopy",
}: SerializeNotesToZipOptions): Promise<void> {
  const footnotes = doc.package.footnotes ?? [];
  // A part the model emptied is patched too: its notes went with their references.
  const originalFootnotes =
    doc.package.footnotes === undefined
      ? null
      : findNotePartEntry(originalZip, "word/footnotes.xml");
  if (footnotes.length > 0 || originalFootnotes) {
    if (originalFootnotes) {
      await patchNotePartIntoZip({
        conventionalLowerPath: "word/footnotes.xml",
        ...notePartSerializations(doc, "footnote"),
        elementName: "footnote",
        changedNoteParaIds,
        originalZip,
        newZip,
        compressionLevel,
        output,
      });
    } else if (output === "originalCopy") {
      await materializeNewNotePart({
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
        newZip,
        partPath: "word/footnotes.xml",
        relationshipType: RELATIONSHIP_TYPES.footnotes,
        serializedPart: serializeNewFootnotesPart(footnotes, { document: doc }),
        compressionLevel,
      });
    }
  }
  const endnotes = doc.package.endnotes ?? [];
  // A part the model emptied is patched too: its notes went with their references.
  const originalEndnotes =
    doc.package.endnotes === undefined
      ? null
      : findNotePartEntry(originalZip, "word/endnotes.xml");
  if (endnotes.length > 0 || originalEndnotes) {
    if (originalEndnotes) {
      await patchNotePartIntoZip({
        conventionalLowerPath: "word/endnotes.xml",
        ...notePartSerializations(doc, "endnote"),
        elementName: "endnote",
        changedNoteParaIds,
        originalZip,
        newZip,
        compressionLevel,
        output,
      });
    } else if (output === "originalCopy") {
      await materializeNewNotePart({
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
        newZip,
        partPath: "word/endnotes.xml",
        relationshipType: RELATIONSHIP_TYPES.endnotes,
        serializedPart: serializeNewEndnotesPart(endnotes, { document: doc }),
        compressionLevel,
      });
    }
  }
}

type MaterializeNewNotePartOptions = {
  contentType: string;
  newZip: ZipArchive;
  partPath:
    | "word/settings.xml"
    | "word/footnotes.xml"
    | "word/endnotes.xml"
    | "word/numbering.xml"
    | typeof STYLES_PART_PATH;
  relationshipType: string;
  serializedPart: string;
  compressionLevel: number;
};

async function materializeNewNotePart({
  contentType,
  newZip,
  partPath,
  relationshipType,
  serializedPart,
  compressionLevel,
}: MaterializeNewNotePartOptions): Promise<void> {
  const contentTypesFile = findNotePartEntry(newZip, "[content_types].xml");
  if (!contentTypesFile) {
    throw new DocxPackageFidelityError(
      `Cannot create ${partPath}: the DOCX package is missing content types`,
    );
  }
  // A document that refers to no other part may have no relationships part;
  // the first part it gains starts one, as every other writer does.
  const relationshipsPath =
    findNotePartEntry(newZip, "word/_rels/document.xml.rels")?.path ??
    "word/_rels/document.xml.rels";

  const compressionOptions = { level: compressionLevel };
  const contentTypesXml = await contentTypesFile.text();
  const partName = `/${partPath}`;
  if (!contentTypesXml.toLowerCase().includes(partName.toLowerCase())) {
    newZip.set(
      contentTypesFile.path,
      contentTypesXml.replace(
        "</Types>",
        () =>
          `<Override PartName="${partName}" ContentType="${contentType}"/></Types>`,
      ),
      compressionOptions,
    );
  }

  const relationshipsXml = await readRelsOrStub(newZip, relationshipsPath);
  const writer = relationshipsForSave(relationshipsXml, relationshipsPath);
  const existing = relationshipsFromRoot(writer.root);
  if (![...existing.values()].some(({ type }) => type === relationshipType)) {
    const target = partPath.slice("word/".length);
    newZip.set(
      relationshipsPath,
      writer.withEntries([
        { id: writer.nextId(), type: relationshipType, target },
      ]),
      compressionOptions,
    );
  }

  newZip.set(partPath, serializedPart, compressionOptions);
}

const SETTINGS_PART = "word/settings.xml";

/** Only this modeled switch changes on story lifecycle edits; preserve all other settings. */
async function serializeHeaderFooterSettingsIntoZip(
  doc: Document,
  zip: ZipArchive,
  compressionLevel: number,
): Promise<void> {
  if (!doc.package.settings) return;
  const enabled = doc.package.settings.evenAndOddHeaders;
  const file = zip.entry(SETTINGS_PART);
  if (!file) {
    if (enabled === undefined) return;
    await materializeNewNotePart({
      contentType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
      newZip: zip,
      partPath: "word/settings.xml",
      relationshipType: RELATIONSHIP_TYPES.settings,
      serializedPart: serializeSettingsXml(doc.package.settings),
      compressionLevel,
    });
    return;
  }
  const xml = await file.text();
  if (parseSettings(xml).evenAndOddHeaders === enabled) return;
  const patched = updateEvenAndOddHeaders(xml, enabled);
  if (patched === null)
    throw new DocxPackageFidelityError(
      "Cannot update malformed header/footer settings",
    );
  zip.set(file.path, patched, { level: compressionLevel });
}

/**
 * Write edited numbering definitions into word/numbering.xml.
 *
 * Like the note parts, numbering.xml is preserved verbatim by the copy loop:
 * the model does not faithfully retain it (abstractNums drop `w:nsid`/`w:tmpl`,
 * custom number formats collapse, level `w:pPr`/`w:rPr` keep only a subset), so
 * re-emitting the whole part would lose those pieces. Instead each edited
 * `w:abstractNum` / `w:num` is spliced by id into the ORIGINAL part.
 *
 * Full repack has no change-tracking signal, so "edited" is detected by
 * comparing the model's numbering serialization against a BASELINE that
 * re-parses and re-serializes the original part. Both go through the same
 * (lossy) parse+serialize, so an unedited definition matches its baseline and
 * is left byte-exact; only a genuine definition edit differs and is spliced.
 */
type NumberingBaseline = {
  originalBuffer: ArrayBuffer | undefined;
  originalXml: string;
  serializedXml: string;
};

const numberingBaselines = new WeakMap<Document, NumberingBaseline>();

async function serializeNumberingIntoZip(
  doc: Document,
  originalZip: ZipArchive,
  newZip: ZipArchive,
  compressionLevel: number,
): Promise<void> {
  const numbering = doc.package.numbering;
  if (
    !numbering ||
    (numbering.abstractNums.length === 0 && numbering.nums.length === 0)
  ) {
    return;
  }
  const file = findNotePartEntry(originalZip, "word/numbering.xml");
  const writeWholePart = () =>
    materializeNewNotePart({
      contentType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
      newZip,
      partPath: "word/numbering.xml",
      relationshipType: RELATIONSHIP_TYPES.numbering,
      serializedPart: serializeNumberingXml(numbering),
      compressionLevel,
    });
  if (!file) {
    await writeWholePart();
    return;
  }
  let baseline = doc.originalBuffer ? numberingBaselines.get(doc) : undefined;
  if (!baseline || baseline.originalBuffer !== doc.originalBuffer) {
    const originalXml = await file.text();
    baseline = {
      originalBuffer: doc.originalBuffer,
      originalXml,
      serializedXml: serializeNumberingXml(
        spelledForKeptRoot({
          bindings: readRootNamespaceBindings(originalXml),
          claimed: doc.package.foreignNamespaces,
          model: sourceWithDocumentPrefixes(
            parseNumbering(originalXml).definitions,
            doc.package,
          ),
        }),
      ),
    };
    if (doc.originalBuffer) {
      numberingBaselines.set(doc, baseline);
    }
  }
  const spelled = spelledForKeptRoot({
    bindings: readRootNamespaceBindings(baseline.originalXml),
    model: numbering,
    claimed: doc.package.foreignNamespaces,
  });
  const currentXml = serializeNumberingXml(spelled);
  const patched = patchNumberingDefinitions({
    originalXml: baseline.originalXml,
    baselineXml: baseline.serializedXml,
    currentXml,
  });
  if (patched === baseline.originalXml) return;
  if (patched === null) {
    // A part without a numbering root states no definition to keep.
    if (!hasNumberingRoot(baseline.originalXml)) {
      await writeWholePart();
      return;
    }
    throw new DocxPackageFidelityError(
      `Cannot update definitions in ${file.path}`,
    );
  }
  newZip.set(
    file.path,
    withKeptRootBindings({
      xml: patched,
      partPath: file.path,
      model: spelled,
    }),
    { level: compressionLevel },
  );
}

const STYLES_PART_PATH = "word/styles.xml";
const STYLES_CLOSE_ROOT = "</w:styles>";

/** Resolve generated names using the same claims as the kept root. */
const generatedStyle = (markup: string, model: unknown) => {
  const bindings = new Map(
    [...writtenPrefixBindings(model, STYLES_PART_PATH)].map(
      ([prefix, { uri }]) => [prefix, uri] as const,
    ),
  );
  const node = getChildElements(parseXml(markup, { bindings })).at(0);
  if (!node)
    throw new DocxPackageFidelityError("Cannot read a generated style");
  return node;
};

/**
 * The style table a package folio creates starts from: `docDefaults` and
 * `Normal`, and nothing else. A document that carries its own style table
 * replaces this part wholesale.
 */
const SEED_STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>
        <w:sz w:val="22"/>
      </w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr>
        <w:spacing w:after="200" w:line="276" w:lineRule="auto"/>
      </w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
</w:styles>`;

/**
 * The seed part plus the reference styles this package's comments and notes
 * need. A document with no style table of its own never reaches
 * {@link styleDefinitionsToSerialize}, so without this its reference marks
 * would carry a `w:rStyle` naming nothing — the defect
 * `noteReferenceStyles.ts` exists to remove, on the one path that skips it.
 */
const seedStylesXmlWith = (missing: readonly Style[]): string => {
  if (missing.length === 0) {
    return SEED_STYLES_XML;
  }
  const rootClose = SEED_STYLES_XML.lastIndexOf(STYLES_CLOSE_ROOT);
  return (
    SEED_STYLES_XML.slice(0, rootClose) +
    missing.map((style) => serializeStyle(style)).join("") +
    SEED_STYLES_XML.slice(rootClose)
  );
};
const hasDefinitions = (styles: Readonly<StyleDefinitions>) =>
  styles.styles.length > 0 ||
  styles.docDefaults !== undefined ||
  styles.latentStyles !== undefined;

type WritableStyleRoot = {
  root: XmlElement;
  close: number;
  end: number;
};
type StyleRoot =
  | { type: "absent" }
  | { type: "unreadable" }
  | ({ type: "empty" } & WritableStyleRoot)
  | ({ type: "populated" } & WritableStyleRoot);

/** The tolerant reader may have recovered definitions that a rebuild would erase. */
const stylesRoot = (
  xml: string,
  baseline: Readonly<StyleDefinitions>,
): StyleRoot => {
  const parsed = parseStreamingXmlWithSourceRanges(xml);
  const root =
    parsed.status === "parsed"
      ? (findChildByNamespaceUri(
          parsed.value,
          WORDPROCESSINGML_NAMESPACE_URIS,
          "styles",
        ) ??
        getChildElements(parsed.value).find(
          (node) => node.name === "styles" && !getNamespaceUri(node),
        ))
      : undefined;
  const range = root && getXmlSourceRange(root);
  if (!root || !range)
    return hasDefinitions(baseline)
      ? { type: "unreadable" }
      : { type: "absent" };
  const closed = xml.slice(range.end - 2, range.end) === "/>";
  const close = closed ? range.end - 2 : xml.lastIndexOf("</", range.end - 1);
  return {
    type: getChildElements(root).length ? "populated" : "empty",
    root,
    close,
    end: closed ? range.end : close,
  };
};

/**
 * The style ids `word/styles.xml` already defines.
 *
 * Read by parsing the part, because the model holds the *decoded* id and the
 * part holds its XML spelling: `w:styleId='Body A'` is single-quoted,
 * `w:styleId="Header &amp; Footer"` is escaped, and either may sit behind an
 * attribute value containing `>`. A reader that misses one of those reports a
 * style the part already defines as missing, and
 * {@link serializeStylesIntoZip} appends it — on every save, for ever.
 */
const definedStyleIds = (styles: XmlElement): ReadonlySet<string> => {
  const ids = new Set<string>();
  for (const style of findChildrenByNamespaceUri(
    styles,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "style",
  )) {
    const id =
      getAttributeByNamespaceUri(
        style,
        WORDPROCESSINGML_NAMESPACE_URIS,
        "styleId",
      ) ?? style.attributes?.["w:styleId"];
    if (id !== undefined && id !== null && id !== "") {
      ids.add(String(id));
    }
  }
  return ids;
};

/**
 * The styles to write into a package folio is authoring: the model's, plus any
 * reference character style the serializers are about to emit for this
 * package's comments and notes but the style table does not define. See
 * `noteReferenceStyles.ts` — the reference mark would otherwise carry a
 * `w:rStyle` pointing at nothing.
 *
 * Only for a package folio writes from scratch. Repacking a document someone
 * else authored preserves unedited definitions byte for byte. Adding a
 * definition there would rewrite a part the user never edited: their document,
 * their style table, missing reference style included.
 */
const styleDefinitionsToSerialize = (
  doc: Document,
): StyleDefinitions | undefined => {
  const styles = doc.package.styles;
  if (!styles) {
    return undefined;
  }
  const missing = missingNoteReferenceStyles(
    styles,
    noteReferenceNeeds(doc.package),
  );
  return missing.length === 0
    ? styles
    : { ...styles, styles: [...styles.styles, ...missing] };
};

type AddedStylesPlan =
  | { type: "unchanged" }
  | { type: "materialize"; styles: StyleDefinitions }
  | { type: "patch"; path: string; xml: string };

const definitionDiffers = (before: unknown, after: unknown) =>
  JSON.stringify(before) !== JSON.stringify(after) &&
  canonicalJson(before) !== canonicalJson(after);

type StyleOmissions = "keep" | "remove";

type StyleInputs = {
  baseline: Readonly<StyleDefinitions>;
  current: StyleDefinitions;
  omissions: StyleOmissions;
};

const styleChanges = ({ baseline, current, omissions }: StyleInputs) => {
  const shouldReplace = (before: unknown, after: unknown) =>
    (after !== undefined || omissions === "remove") &&
    definitionDiffers(before, after);
  const currentById = new Map(
    current.styles.map((style) => [style.styleId, style]),
  );
  const changedStyles = new Map(
    baseline.styles
      .filter((style) => shouldReplace(style, currentById.get(style.styleId)))
      .map((style) => [style.styleId, style] as const),
  );
  const defaultsChanged = shouldReplace(
    baseline.docDefaults,
    current.docDefaults,
  );
  const latentChanged = shouldReplace(
    baseline.latentStyles,
    current.latentStyles,
  );
  const ids = new Set(baseline.styles.map((style) => style.styleId));
  const added = current.styles.filter(({ styleId }) => {
    if (ids.has(styleId)) return false;
    ids.add(styleId);
    return true;
  });
  if (
    !added.length &&
    !changedStyles.size &&
    !defaultsChanged &&
    !latentChanged
  )
    return undefined;
  return {
    baseline,
    current,
    currentById,
    changedStyles,
    defaultsChanged,
    latentChanged,
    added,
  };
};

// Partial records state only their own indents. Resolved records already
// carry which groups were present where the list was bound.
const withIndentOwnership = (style: Style): Style => {
  const { pPr } = style;
  if (
    !pPr ||
    pPr.numberingStyleIndentOverrides ||
    !bindsStyleNumbering(style.type, pPr)
  )
    return style;
  return {
    ...style,
    pPr: { ...pPr, numberingStyleIndentOverrides: paragraphIndentGroups(pPr) },
  };
};

type SavedParent = {
  style: Style;
  inherited?: XmlElement;
  removed?: XmlElement;
  rebound?: XmlElement;
};

/** Resolve each complete same-kind chain once, even when children come first. */
const addedStyleParents = (styles: Map<string, Style>) => {
  const cache = new Map<string, SavedParent | null>();
  const resolve = (id: string) => {
    const chain: Style[] = [];
    let cursor = styles.get(id);
    while (cursor && !cache.has(cursor.styleId)) {
      // A link back into the unfinished path makes the whole chain unreliable.
      cache.set(cursor.styleId, null);
      chain.push(cursor);
      cursor = cursor.basedOn ? styles.get(cursor.basedOn) : undefined;
    }
    for (const style of chain.reverse()) {
      if (!style.basedOn) {
        cache.set(style.styleId, { style });
        continue;
      }
      const parent = cache.get(style.basedOn);
      if (parent?.style.type === style.type)
        cache.set(style.styleId, { style: inheritStyle(style, parent.style) });
    }
    return cache.get(id);
  };
  return (child: Style) => {
    if (!child.basedOn) return undefined;
    const entry = resolve(child.basedOn);
    if (!entry || entry.style.type !== child.type) return undefined;
    const parent = entry.style;
    const pPr = baseUnderNumberingRemoval(parent.pPr, child.pPr);
    const before = (style: Style) =>
      generatedStyle(serializeStyle(style), style);
    if (pPr !== undefined && pPr !== parent.pPr)
      return (entry.removed ??= before({ ...parent, pPr }));
    const own = child.pPr?.numberingStyleIndentOverrides;
    const inherited = pPr?.numberingStyleIndentOverrides;
    if (
      bindsStyleNumbering(child.type, child.pPr) &&
      (definitionDiffers(pPr?.numPr, child.pPr?.numPr) ||
        (own &&
          inherited &&
          ((!own.left && inherited.left) ||
            (!own.firstLine && inherited.firstLine))))
    ) {
      // Stating the binding resets both indent groups, even for the same id.
      // Compare against a base with neither the binding nor its overrides.
      const { numPr: _binding, ...rest } = pPr ?? {};
      return (entry.rebound ??= before({
        ...parent,
        pPr: {
          ...rest,
          numberingStyleIndentOverrides: { left: false, firstLine: false },
        },
      }));
    }
    return (entry.inherited ??= before(parent));
  };
};

type SourceStyleReplacementOptions = {
  changes: NonNullable<ReturnType<typeof styleChanges>>;
  target: WritableStyleRoot;
  written: StyleParts;
  xml: string;
  partPath: string;
};

/** Preserve source markup and insert all missing definitions in schema order. */
const withSourceStyleReplacements = async ({
  changes: {
    baseline,
    current,
    currentById,
    changedStyles,
    defaultsChanged,
    latentChanged,
    added,
  },
  target: { root, close: rootClose, end },
  written,
  xml,
  partPath,
}: SourceStyleReplacementOptions): Promise<string> => {
  const fail = (message: string): never => {
    throw new DocxPackageFidelityError(`${message} in ${partPath}`);
  };
  const splices: { start: number; end: number; newXml: string }[] = [];
  let firstChild: number | undefined;
  const seen: {
    defaults: boolean;
    latent: boolean;
    firstStyle: number | undefined;
  } = { defaults: false, latent: false, firstStyle: undefined };
  type Range = { start: number; end: number };
  // The elements a replacement rewrites, by local name. A child with no entry,
  // and any element the session left alone, keeps its source bytes.
  const rewrite = new Map<string, (child: XmlElement, range: Range) => void>([
    [
      "docDefaults",
      (child, range) => {
        seen.defaults = true;
        if (!defaultsChanged) return;
        splices.push({
          ...range,
          newXml:
            current.docDefaults === undefined
              ? ""
              : editedStyle({
                  source: child,
                  xml,
                  before: generatedStyle(
                    serializeDocumentDefaults(baseline),
                    baseline.docDefaults,
                  ),
                  after: generatedStyle(
                    serializeDocumentDefaults(current),
                    current.docDefaults,
                  ),
                  fail,
                }),
        });
      },
    ],
    [
      "latentStyles",
      (child, range) => {
        seen.latent = true;
        if (!latentChanged) return;
        splices.push({
          ...range,
          newXml:
            current.latentStyles === undefined
              ? ""
              : editedStyle({
                  source: child,
                  xml,
                  before: generatedStyle(
                    baseline.latentStyles
                      ? serializeLatentStylesAround(baseline.latentStyles, "")
                      : "<w:latentStyles/>",
                    baseline.latentStyles,
                  ),
                  after: generatedStyle(
                    serializeLatentStylesAround(current.latentStyles, ""),
                    current.latentStyles,
                  ),
                  fail,
                }),
        });
      },
    ],
    [
      "style",
      (child, range) => {
        seen.firstStyle ??= range.start;
        const styleId =
          getAttributeByNamespaceUri(
            child,
            WORDPROCESSINGML_NAMESPACE_URIS,
            "styleId",
          ) ??
          (!getNamespaceUri(child)
            ? getAttribute(child, null, "styleId")
            : null);
        if (styleId === null) return;
        const before = changedStyles.get(styleId);
        if (!before) return;
        const after = currentById.get(styleId);
        if (!after) {
          splices.push({ ...range, newXml: "" });
          return;
        }
        const newXml = editedStyle({
          source: child,
          xml,
          before: generatedStyle(serializeStyle(before, "resolved"), before),
          after: generatedStyle(serializeStyle(after, "resolved"), after),
          fail,
        });
        if (newXml !== xml.slice(range.start, range.end))
          splices.push({ ...range, newXml });
      },
    ],
  ]);
  for (const child of getChildElements(root)) {
    const range = getXmlSourceRange(child);
    if (!range) return fail("Cannot locate a style table element");
    firstChild ??= range.start;
    if (
      WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(child) ?? "") ||
      (!getNamespaceUri(root) && !getNamespaceUri(child))
    )
      rewrite.get(getLocalName(child.name ?? ""))?.(child, range);
  }
  // ECMA-376 orders the defaults first, then the latent styles, then styles;
  // two elements the part lacks may land at one position, in that order.
  const insertions = new Map<number, string>();
  const insert = (at: number, node: XmlElement | string) =>
    insertions.set(
      at,
      (insertions.get(at) ?? "") +
        (typeof node === "string"
          ? node
          : captureInPlaceXml(inSourceScope(node, root))),
    );
  if (defaultsChanged && !seen.defaults && current.docDefaults !== undefined)
    insert(
      firstChild ?? rootClose,
      generatedStyle(serializeDocumentDefaults(current), current.docDefaults),
    );
  if (latentChanged && !seen.latent && current.latentStyles !== undefined)
    insert(
      seen.firstStyle ?? rootClose,
      generatedStyle(
        serializeLatentStylesAround(current.latentStyles, ""),
        current.latentStyles,
      ),
    );
  if (added.length) {
    // A tolerant read can skip an id the source still declares.
    const existing = definedStyleIds(root);
    // A changed ancestor can alter an untouched parent's resolved formatting.
    // Read that result only when edits and inheriting additions share a save.
    const effective =
      splices.length > 0 && added.some((style) => style.basedOn)
        ? await readSourceStyles(
            written,
            spliceXml(xml, splices) ??
              fail("Cannot read the updated style table"),
          )
        : baseline;
    const styles = new Map(
      effective.styles.map((style) => [style.styleId, style]),
    );
    const additions = added
      .filter((style) => !existing.has(style.styleId))
      .map(withIndentOwnership);
    for (const style of additions) styles.set(style.styleId, style);
    const parentOf = addedStyleParents(styles);
    for (const style of additions) {
      const parent = parentOf(style);
      const after = generatedStyle(serializeStyle(style), style);
      insert(
        rootClose,
        parent
          ? editedStyle({
              root,
              before: parent,
              after,
              fail,
            })
          : after,
      );
    }
  }
  for (const [at, markup] of insertions) {
    const open = at === rootClose && end !== rootClose;
    splices.push({
      start: at,
      end: open ? end : at,
      newXml: open ? `>${markup}</${root.name}>` : markup,
    });
  }
  return spliceXml(xml, splices) ?? fail("Cannot splice the style table");
};

/** Full saves write the ZIP directly. Selective saves stage part updates. */
type StyleParts = {
  zip: ZipArchive;
  updates?: ReadonlyMap<string, string>;
};

/** For a clone or a later source part, rebuild the same style inputs as parseDocx. */
const readSourceStyles = async ({ zip, updates }: StyleParts, xml: string) => {
  const numbering = findNotePartEntry(zip, "word/numbering.xml");
  const [themeXml, settingsXml, numberingXml] = await Promise.all([
    findNotePartEntry(zip, "word/theme/theme1.xml")?.text(),
    findNotePartEntry(zip, SETTINGS_PART)?.text(),
    numbering && (updates?.get(numbering.path) ?? numbering.text()),
  ]);
  const theme = parseTheme(themeXml ?? null);
  applyThemeFontLang(theme, parseSettings(settingsXml ?? null).themeFontLang);
  const { styleDefinitions } = parseStylesPackage(xml, theme);
  normalizeStyleNumberingReferences({
    styles: styleDefinitions.styles,
    numbering: parseNumbering(numberingXml ?? null),
  });
  return styleDefinitions;
};

type PlanStylesOptions = {
  doc: Document;
  originalZip: ZipArchive;
  omissions: StyleOmissions;
  written?: StyleParts;
};

/**
 * Both writers patch edited definitions and append additions. Only canonical
 * sessions own the whole style table and can delete omitted styles, defaults
 * or latent styles. A host model may supply just the definitions it edits.
 */
export async function planStyles({
  doc,
  originalZip,
  written = { zip: originalZip },
  omissions,
}: PlanStylesOptions): Promise<AddedStylesPlan> {
  const styles = doc.package.styles;
  if (omissions === "keep" && styles === undefined)
    return { type: "unchanged" };
  const file = findNotePartEntry(originalZip, STYLES_PART_PATH);
  const originalXml = file ? await file.text() : null;
  const materialize = (): AddedStylesPlan =>
    styles && hasDefinitions(styles)
      ? { type: "materialize", styles }
      : { type: "unchanged" };
  if (file === null || originalXml === null) return materialize();
  const scope = {
    bindings: readRootNamespaceBindings(originalXml),
    claimed: doc.package.foreignNamespaces,
  };
  const spelled = spelledForKeptRoot({ ...scope, model: styles });
  const source = getDocumentSourceStyles(doc);
  const baseline =
    source.type === "captured" && source.stylesXml === originalXml
      ? source.styles
      : await readSourceStyles({ zip: originalZip }, originalXml);
  const changes = styleChanges({
    baseline: spelledForKeptRoot({
      ...scope,
      model: baseline ?? { styles: [] },
    }),
    current: spelled ?? { styles: [] },
    omissions,
  });
  // An untouched capture needs neither a second parse nor a writable root.
  if (!changes) return { type: "unchanged" };
  const target = stylesRoot(originalXml, changes.baseline);
  switch (target.type) {
    case "absent":
      return materialize();
    case "unreadable":
      throw new DocxPackageFidelityError(
        `Cannot update definitions in ${file.path}`,
      );
    case "empty":
    case "populated": {
      const xml = await withSourceStyleReplacements({
        changes,
        target,
        written,
        xml: originalXml,
        partPath: file.path,
      });
      return xml === originalXml
        ? { type: "unchanged" }
        : {
            type: "patch",
            path: file.path,
            xml: withKeptRootBindings({
              xml,
              partPath: file.path,
              model: spelled,
            }),
          };
    }
    default: {
      const exhaustive: never = target;
      return exhaustive;
    }
  }
}

type SerializeStylesIntoZipOptions = {
  doc: Document;
  originalZip: ZipArchive;
  newZip: ZipArchive;
  compressionLevel: number;
  bodyAuthority: "canonical" | "model" | undefined;
};

async function serializeStylesIntoZip({
  doc,
  originalZip,
  newZip,
  compressionLevel,
  bodyAuthority,
}: SerializeStylesIntoZipOptions): Promise<void> {
  const plan = await planStyles({
    doc,
    originalZip,
    written: { zip: newZip },
    omissions: bodyAuthority === "canonical" ? "remove" : "keep",
  });
  switch (plan.type) {
    case "unchanged":
      return;
    case "materialize":
      await materializeNewNotePart({
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
        newZip,
        partPath: STYLES_PART_PATH,
        relationshipType: RELATIONSHIP_TYPES.styles,
        serializedPart: serializeStylesXml(plan.styles),
        compressionLevel,
      });
      return;
    case "patch":
      newZip.set(plan.path, plan.xml, { level: compressionLevel });
      return;
    default: {
      const exhaustive: never = plan;
      return exhaustive;
    }
  }
}

type PatchNotePartIntoZipOptions = {
  conventionalLowerPath: string;
  /**
   * The source part re-read and re-written (the baseline an unedited note
   * matches), and the model's part as a new one would be written, which marks
   * only the notes the source part does not have.
   */
  fromOriginal: (originalXml: string) => {
    currentXml: string;
    baselineXml: string;
    replacementXml: string;
  };
  elementName: "footnote" | "endnote";
  changedNoteParaIds: ReadonlySet<string> | undefined;
  originalZip: ZipArchive;
  newZip: ZipArchive;
  compressionLevel: number;
  output: NoteOutput;
};

type NotePartXmlForOptions = {
  patch: NotePartPatch;
  originalXml: string;
  replacementXml: string;
  hasDirtyParagraph: boolean;
  elementName: "footnote" | "endnote";
  partName: string;
};

/**
 * The XML to write for a patched note part, or null to keep the original.
 *
 * A refusal over comment-range balance is not a failure to serialize: the
 * splice was too narrow to keep a comment's range whole, so the part is
 * written from the model, which is balanced with itself and with the
 * `document.xml` this repack rewrites beside it. Word's required separator
 * notes come back synthesized rather than byte-exact, the price of keeping the
 * comment anchored to the text it was written about. Any other refusal means a
 * changed paragraph could not be located in the part at all, which no wider
 * rewrite fixes.
 */
const notePartXmlFor = ({
  patch,
  originalXml,
  replacementXml,
  hasDirtyParagraph,
  elementName,
  partName,
}: NotePartXmlForOptions): string | null => {
  // Leaving the part alone is right for an unedited one and loses the edit for
  // an edited one.
  const keepOriginal = (): null => {
    if (hasDirtyParagraph) {
      throw new DocxPackageFidelityError(
        `Cannot serialize changed ${elementName} paragraphs into ${partName}`,
      );
    }
    return null;
  };

  switch (patch.type) {
    case "patched":
      // Dirty ids are routing hints, including suggested edits rejected from
      // the save snapshot. A successful splice may therefore be a no-op.
      return patch.xml === originalXml ? null : patch.xml;
    case "refused":
      switch (patch.reason) {
        case "comment-range-balance":
          return replacementXml;
        case "unroutable-paragraph":
          return keepOriginal();
        default: {
          const unreachable: never = patch.reason;
          return panic("Unhandled note-part patch refusal", {
            reason: unreachable,
          });
        }
      }
    default: {
      const unreachable: never = patch;
      return panic("Unhandled note-part patch", { patch: unreachable });
    }
  }
};

async function patchNotePartIntoZip({
  conventionalLowerPath,
  fromOriginal,
  elementName,
  changedNoteParaIds,
  originalZip,
  newZip,
  compressionLevel,
  output,
}: PatchNotePartIntoZipOptions): Promise<void> {
  const file = findNotePartEntry(originalZip, conventionalLowerPath);
  if (!file) {
    return;
  }
  const originalBytes = await file.bytes();
  const originalXml = decodePartText(originalBytes);
  const { currentXml, baselineXml, replacementXml } = fromOriginal(originalXml);
  const effectiveChangedNoteParaIds =
    changedNoteParaIds ?? collectChangedNoteParaIds(baselineXml, currentXml);
  const currentParaIds = collectParaIds(currentXml);
  const patchedXml = notePartXmlFor({
    patch: buildPatchedNotePartXml({
      originalXml,
      baselineXml,
      serializedXml: currentXml,
      replacementXml,
      elementName,
      changedParaIds: effectiveChangedNoteParaIds,
    }),
    originalXml,
    replacementXml,
    hasDirtyParagraph: [...effectiveChangedNoteParaIds].some((paraId) =>
      currentParaIds.has(paraId),
    ),
    elementName,
    partName: file.path,
  });
  if (patchedXml === null || patchedXml === originalXml) {
    // Another package's part is replaced by the original's, byte for byte.
    if (output === "otherPackage")
      newZip.set(file.path, originalBytes, { level: compressionLevel });
    return;
  }
  newZip.set(file.path, patchedXml, { level: compressionLevel });
}

type WithNotePartsFromSourceOptions = {
  document: Document;
  /** The package whose note parts the notes are written against. */
  source: ArrayBuffer;
  /** A saved package, its note parts rewritten. */
  saved: ArrayBuffer;
  /** The note paragraphs whose content differs from the source's. */
  changedNoteParaIds: ReadonlySet<string>;
  compressionLevel?: number;
};

/**
 * `saved` with each note part `source` holds written against the source
 * part: the paragraphs `changedNoteParaIds` names from the model, every other
 * note as the source holds it. A save that patched a later package writes its
 * notes as a save of the source would.
 */
export const withNotePartsFromSource = async ({
  document,
  source,
  saved,
  changedNoteParaIds,
  compressionLevel = 6,
}: WithNotePartsFromSourceOptions): Promise<ArrayBuffer> => {
  const [sourceZip, savedZip] = await Promise.all([
    readPackageForSave(source),
    readPackageForSave(saved),
  ]);
  await serializeNotesToZip({
    doc: document,
    originalZip: sourceZip,
    newZip: savedZip,
    compressionLevel,
    changedNoteParaIds,
    output: "otherPackage",
  });
  return savedZip
    .generate({ level: compressionLevel })
    .then((bytes) => bytes.buffer);
};

/** `word/Footnotes.xml` -> `word/_rels/Footnotes.xml.rels` (casing preserved). */
export function notePartRelsPath(partPath: string): string {
  const lastSlash = partPath.lastIndexOf("/");
  return `${partPath.slice(0, lastSlash + 1)}_rels/${partPath.slice(lastSlash + 1)}.rels`;
}

/**
 * Locate a note part in the ZIP, matching case-insensitively so a producer that
 * cased the entry differently still resolves to the existing part.
 */
function findNotePartEntry(
  zip: ZipArchive,
  conventionalLowerPath: string,
): ZipEntry | null {
  const direct = zip.entry(conventionalLowerPath);
  if (direct) {
    return direct;
  }
  for (const file of zip.entries()) {
    const { path } = file;
    if (path.toLowerCase() === conventionalLowerPath) {
      return file;
    }
  }
  return null;
}

// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================

/** Update existing core-property values without synthesizing absent metadata. */
export function updateCoreProperties(
  corePropsXml: string,
  {
    updateModifiedDate,
    modifiedBy,
  }: { updateModifiedDate?: boolean; modifiedBy?: string },
): string {
  let result = corePropsXml;

  if (updateModifiedDate) {
    const now = new Date().toISOString();

    // The value alone changes: the start tag keeps the attributes the part
    // wrote, whose prefixes only its own declarations bind.
    if (result.includes("<dcterms:modified")) {
      result = result.replace(
        /(<dcterms:modified[^<>]*>)[^<]*(<\/dcterms:modified>)/u,
        `$1${now}$2`,
      );
    }
  }

  if (modifiedBy) {
    // Update cp:lastModifiedBy
    if (result.includes("<cp:lastModifiedBy")) {
      result = result.replace(
        /<cp:lastModifiedBy>[^<]*<\/cp:lastModifiedBy>/u,
        `<cp:lastModifiedBy>${escapeXmlText(modifiedBy)}</cp:lastModifiedBy>`,
      );
    }
  }

  return result;
}

/**
 * Get content type for a file extension
 */
function getContentTypeForExtension(
  extension: string,
  mimeType: string,
): string {
  // Use provided mime type or fall back to common types
  if (mimeType) {
    return mimeType;
  }

  const contentTypes: Record<string, string> = {
    png: "image/png",
    jpg: "image/jpeg",
    jpeg: "image/jpeg",
    gif: "image/gif",
    bmp: "image/bmp",
    tif: "image/tiff",
    tiff: "image/tiff",
    svg: "image/svg+xml",
    webp: "image/webp",
    wmf: "image/x-wmf",
    emf: "image/x-emf",
  };

  return contentTypes[extension] || "application/octet-stream";
}

// ============================================================================
// VALIDATION
// ============================================================================

/**
 * Validate that a buffer is a valid DOCX file
 *
 * @param buffer - Buffer to validate
 * @returns Promise resolving to validation result
 */
export const validateDocx = async (
  buffer: ArrayBuffer,
): Promise<{
  valid: boolean;
  errors: string[];
  warnings: string[];
}> => {
  const result = await validateDocxPackage(buffer);
  return result.valid
    ? { valid: true, errors: [], warnings: [] }
    : { valid: false, errors: [result.error], warnings: [] };
};

/**
 * Check if buffer looks like a DOCX file (quick check)
 *
 * @param buffer - Buffer to check
 * @returns true if buffer starts with ZIP signature
 */
export function isDocxBuffer(buffer: ArrayBuffer): boolean {
  if (buffer.byteLength < 4) {
    return false;
  }

  const view = new Uint8Array(buffer);

  // ZIP file signature: PK (0x50, 0x4B)
  return view[0] === 0x50 && view[1] === 0x4b;
}

// ============================================================================
// CREATE NEW DOCX
// ============================================================================

/**
 * The document properties a package built from scratch states about itself.
 *
 * A property the host does not name is not written at all: the package states
 * an author and an application only when a caller supplies one. Both are
 * ignored for a document that carries a source package, which keeps the
 * properties that package already states.
 */
export type DocumentPropertiesOptions = SaveDiagnosticOptions &
  DocumentBodyAuthorityOptions & {
    /** `dc:creator` in `docProps/core.xml`. Omitted when absent. */
    creator?: string;
    /** `Application` in `docProps/app.xml`. Omitted, with `AppVersion`, when absent. */
    application?: string;
  };

/**
 * The application version a newly created package states.
 *
 * `AppVersion` describes the application, so it is written only alongside one,
 * and it says nothing about the host beyond the `XX.YYYY` form the schema
 * fixes. Deriving it from the mapping every save exit already uses keeps the
 * two from drifting apart.
 */
const CREATED_APP_VERSION = appVersionInSchemaForm("1");

/**
 * Create a new empty DOCX file
 *
 * @param properties - Document properties the package states about itself
 * @returns Promise resolving to minimal DOCX as ArrayBuffer
 */
export function createEmptyDocx(
  properties: DocumentPropertiesOptions = {},
): Promise<ArrayBuffer> {
  return generateDocxZip(createEmptyDocxZip(properties), 6);
}

const createEmptyDocxZip = ({
  creator,
  application,
}: DocumentPropertiesOptions): ZipArchive => {
  const zip = new ZipArchive();

  // Content Types
  zip.set(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>`,
  );

  // Package relationships
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>`,
  );

  // Document relationships
  zip.set(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
  );

  // Document
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p>
      <w:r>
        <w:t></w:t>
      </w:r>
    </w:p>
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`,
  );

  // Minimal styles
  zip.set(STYLES_PART_PATH, SEED_STYLES_XML);

  // Core properties
  const now = new Date().toISOString();
  const creatorElement =
    creator === undefined
      ? ""
      : `\n  <dc:creator>${escapeXmlText(creator)}</dc:creator>`;
  zip.set(
    "docProps/core.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">${creatorElement}
  <dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>
</cp:coreProperties>`,
  );

  // App properties
  const applicationElements =
    application === undefined
      ? ""
      : `\n  <Application>${escapeXmlText(application)}</Application>\n  <AppVersion>${CREATED_APP_VERSION}</AppVersion>`;
  zip.set(
    "docProps/app.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">${applicationElements}
</Properties>`,
  );

  return zip;
};

/**
 * Create a new DOCX from a Document (without requiring original buffer)
 *
 * @param doc - Document to serialize
 * @param properties - Document properties a package built from scratch states
 *   about itself; ignored when `doc` carries a source package
 * @returns Promise resolving to DOCX as ArrayBuffer
 */
export async function createDocx(
  doc: Document,
  properties: DocumentPropertiesOptions = {},
): Promise<ArrayBuffer> {
  if (isProtectedDocument(doc))
    throw new DocxPackageFidelityError(PROTECTED_READ_ONLY);
  if (doc.originalBuffer) {
    const source = await loadParsedZipSource(doc, doc.originalBuffer);
    return finishRepack({
      document: withoutOrphanCommentRanges(doc),
      originalZip: source.zip,
      outputZip: cloneDocxZip(source.zip),
      originalDocument: source.document,
      originalCorePropertiesXml: source.corePropertiesXml,
      compressionLevel: 6,
      updateModifiedDate: true,
      onDiagnostic: properties.onDiagnostic,
      bodyAuthority: properties.bodyAuthority,
    });
  }

  const zip = await createDocumentSeedZip(doc, properties);
  return finishRepack({
    document: withoutOrphanCommentRanges(doc),
    originalZip: zip,
    outputZip: zip,
    seeded: true,
    originalDocument: undefined,
    originalCorePropertiesXml: await zip.entry("docProps/core.xml")?.text(),
    compressionLevel: 6,
    updateModifiedDate: true,
    onDiagnostic: properties.onDiagnostic,
    bodyAuthority: properties.bodyAuthority,
  });
}

const createDocumentSeedZip = async (
  doc: Document,
  properties: DocumentPropertiesOptions,
): Promise<ZipArchive> => {
  const zip = createEmptyDocxZip(properties);
  const relationships: string[] = [
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
  ];
  const overrides: string[] = [];
  let nextRelationshipId = 2;

  const styleDefinitions = styleDefinitionsToSerialize(doc);
  if (styleDefinitions) {
    assertStyleNumberingReferences(doc);
    zip.set(STYLES_PART_PATH, serializeStylesXml(styleDefinitions));
  } else {
    zip.set(
      STYLES_PART_PATH,
      seedStylesXmlWith(
        missingNoteReferenceStyles(undefined, noteReferenceNeeds(doc.package)),
      ),
    );
  }

  const numbering = doc.package.numbering;
  if (
    numbering &&
    (numbering.abstractNums.length > 0 || numbering.nums.length > 0)
  ) {
    zip.set("word/numbering.xml", serializeNumberingXml(numbering));
    relationships.push(
      relationshipXml(nextRelationshipId, "numbering", "numbering.xml"),
    );
    overrides.push(
      overrideXml(
        "/word/numbering.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
      ),
    );
    nextRelationshipId += 1;
  }

  if (doc.package.theme) {
    zip.set("word/theme/theme1.xml", serializeThemeXml(doc.package.theme));
    relationships.push(
      relationshipXml(nextRelationshipId, "theme", "theme/theme1.xml"),
    );
    overrides.push(
      overrideXml(
        "/word/theme/theme1.xml",
        "application/vnd.openxmlformats-officedocument.theme+xml",
      ),
    );
    nextRelationshipId += 1;
  }

  if (doc.package.fontTable && doc.package.fontTable.fonts.length > 0) {
    zip.set("word/fontTable.xml", serializeFontTableXml(doc.package.fontTable));
    relationships.push(
      relationshipXml(nextRelationshipId, "fontTable", "fontTable.xml"),
    );
    overrides.push(
      overrideXml(
        "/word/fontTable.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml",
      ),
    );
    nextRelationshipId += 1;
  }

  if (doc.package.settings) {
    zip.set("word/settings.xml", serializeSettingsXml(doc.package.settings));
    relationships.push(
      relationshipXml(nextRelationshipId, "settings", "settings.xml"),
    );
    overrides.push(
      overrideXml(
        "/word/settings.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
      ),
    );
  }

  zip.set(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships.join("")}</Relationships>`,
  );
  if (overrides.length > 0) {
    const contentTypesFile = zip.entry("[Content_Types].xml");
    if (!contentTypesFile) {
      panic("Fresh DOCX seed is missing [Content_Types].xml");
    }
    const contentTypes = await contentTypesFile.text();
    zip.set(
      "[Content_Types].xml",
      contentTypes.replace("</Types>", `${overrides.join("")}\n</Types>`),
    );
  }

  return zip;
};

const relationshipXml = (id: number, type: string, target: string): string =>
  `<Relationship Id="rId${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`;

const overrideXml = (partName: string, contentType: string): string =>
  `<Override PartName="${partName}" ContentType="${contentType}"/>`;

/**
 * A package this build assembles from a Document must define the numbering its
 * styles name: Word reads a styles.xml reference nothing resolves as no
 * numbering at all, silently dropping the style's list.
 *
 * The panic is an invariant over Folio's own output, not input validation. A
 * source file can carry a dangling style reference, and it never arrives here:
 * `normalizeStyleNumberingReferences` rewrites one to the "no numbering"
 * sentinel at every boundary that mints a Document from user styles (`parseDocx`
 * and the style-set extraction entry points). What reaches this point is what
 * Folio itself put in the model, so a miss is a defect in Folio.
 */
const assertStyleNumberingReferences = (doc: Document): void => {
  const referenced = new Set<number>();
  for (const style of doc.package.styles?.styles ?? []) {
    const numId = paragraphNumberingReferenceId(style.pPr?.numPr);
    if (numId !== undefined) {
      referenced.add(numId);
    }
  }
  if (referenced.size === 0) {
    return;
  }
  const definitions = doc.package.numbering ?? { abstractNums: [], nums: [] };
  // Only what a style names: an unreferenced `w:num` numbers nothing, and the
  // model carries the source's numbering part as it found it.
  for (const numId of referenced) {
    if (!definitions.nums.some((instance) => instance.numId === numId)) {
      panic(`Style references missing numbering definition ${numId}`);
    }
    if (!numberingInstanceResolves(definitions, numId)) {
      panic(`Numbering definition ${numId} defines no level`);
    }
  }
};

// ============================================================================
// EXPORTS
// ============================================================================
