import {
  panic,
  Result,
  TaggedError,
  type TaggedErrorClass,
} from "better-result";

import {
  assertValidOoxmlNumericIds,
  escapeXmlAttribute,
  escapeXmlText,
  validateDocxPackage,
} from "@stll/docx-core";
import {
  mintRelationshipId,
  numberingInstanceResolves,
} from "@stll/docx-core/model";
import {
  getXmlSourceRange,
  parseStreamingXml,
  parseStreamingXmlWithSourceRanges,
} from "@stll/docx-core/xml";
import {
  assertXmlResourceLimits,
  XmlResourceLimitError,
} from "@stll/docx-core/xml/limits";
import { ZipArchive, type ZipEntry, ZipError } from "@stll/docx-core/zip";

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
 * - styles.xml, theme1.xml, fontTable.xml remain untouched
 * - Media files preserved
 * - Relationships preserved
 * - Only document.xml is updated with new content
 *
 * OOXML Package Structure:
 * - [Content_Types].xml - Content type declarations
 * - _rels/.rels - Package relationships
 * - word/document.xml - Main document (modified)
 * - word/styles.xml - Styles (preserved)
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
import { base64ToBytes, decodeText, encodeUtf8 } from "../utils/textEncoding";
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
  withoutPartRelationship,
  withPartRelationship,
} from "./partRelationships";
import {
  parseRelationships,
  RELATIONSHIP_TYPES,
  resolveRelativePath,
} from "./relsParser";
import { removeResolvedHeaderFooterParts } from "./removeHeaderFooterParts";
import { normalizeRevisionIdsInXmlParts } from "./revisionIdNormalization";
import type { SaveDiagnosticOptions } from "./saveDiagnostics";
import {
  buildPatchedNotePartXml,
  collectChangedNoteParaIds,
  collectParaIds,
  type NotePartPatch,
  patchNumberingDefinitions,
  spliceXml,
} from "./selectiveXmlPatch";
import {
  canReplayCommentsPart,
  type CommentPartPlan,
  hasOwnedCommentsPart,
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
  serializePartElement,
} from "./serializer/partNamespaces";
import { serializeSettingsXml } from "./serializer/settingsSerializer";
import {
  MODELED_STYLE_ATTRIBUTES,
  MODELED_STYLE_CHILDREN,
  serializeDocumentDefaults,
  serializeLatentStylesAround,
  serializeStyle,
  serializeStylesXml,
} from "./serializer/stylesSerializer";
import { serializeThemeXml } from "./serializer/themeSerializer";
import { updateEvenAndOddHeaders } from "./settingsHeaderFooterUpdate";
import { parseSettings } from "./settingsParser";
import type { RawDocxContent } from "./unzip";
import { captureVerbatimXml } from "./verbatimCapture";
import { hasCanonicalWordprocessingPrefixes } from "./wordprocessingPrefixes";
import { decodeXmlBytes } from "./xmlEncoding";
import {
  findAttributeByNamespaceUri,
  findChild,
  findChildByNamespaceUri,
  findChildrenByNamespaceUri,
  getAttribute,
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getNamespaceUri,
  matchesName,
  OFFICE_RELATIONSHIP_NAMESPACE_URIS,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  parseXmlDocument,
  resolveAttributeNamespaceUri,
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

/**
 * Find the highest rId number in a relationships XML string.
 */
function findMaxRId(relsXml: string): number {
  let maxId = 0;
  for (const match of relsXml.matchAll(/Id="rId(?<id>\d+)"/gu)) {
    // SAFETY: named group `id` always present when regex matches
    const id = Number.parseInt(match.groups!["id"]!, 10);
    if (id > maxId) {
      maxId = id;
    }
  }
  return maxId;
}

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
const sectionCarrierParagraphs = (doc: Document): Paragraph[] => {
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
}: AssertDocumentPackageFidelityOptions): void {
  const serializedDocumentFacts = readDocumentSectionFacts(
    serializedDocumentXml,
  );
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
    ? await sourceCommentsFile
        .bytes()
        .then((bytes) => decodeText(bytes, { ignoreBOM: true }))
    : undefined;
  if (
    sourceCommentsXml !== undefined &&
    canReplayCommentsPart(doc, sourceCommentsXml)
  )
    return;
  if (comments.length === 0) {
    // An empty source part is already a fixed point. Preserve it and its
    // packaging verbatim: adding a missing relationship or pruning an empty
    // extension part would turn a no-op save into a structural package edit.
    //
    // A non-empty source part with an empty current model is different: the
    // user removed the last comment, so it must still be overwritten below to
    // prevent the old thread from reappearing.
    const ownsCommentsPart = hasOwnedCommentsPart(doc);
    if (
      sourceCommentsXml === undefined
        ? !ownsCommentsPart
        : !hasCommentEntries(sourceCommentsXml)
    ) {
      return;
    }
  }

  // One plan, both parts: the order they are written in and the paraId each
  // comment is threaded by are decided once, keyed by `w:id`.
  const plan = planCommentParts(comments);

  const commentsXml = serializeComments(
    plan,
    sourceCommentsXml === undefined
      ? undefined
      : readRootNamespaceBindings(sourceCommentsXml),
  );
  const path = sourceCommentsFile?.path ?? "word/comments.xml";
  zip.set(path, commentsXml, { level: compressionLevel });

  // Sequential, not Promise.all: comments.xml and commentsExtended.xml both
  // edit [Content_Types].xml and document.xml.rels, so concurrent
  // read-modify-write would drop one part's override/relationship.
  await registerCommentPart({ kind: "comments", path }, zip, compressionLevel);
  await syncCommentsExtendedPart(plan, zip, compressionLevel);
}

const hasCommentEntries = (xml: string): boolean => {
  const root = parseXml(xml);
  const comments = findChild(root, "w", "comments") ?? root;
  return getChildElements(comments).some((element) =>
    matchesName(element, "w", "comment"),
  );
};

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
  const xml = file
    ? await file.bytes().then((bytes) => decodeText(bytes, { ignoreBOM: true }))
    : await readRelsOrStub(zip, path);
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

const PACKAGE_RELATIONSHIPS_NAMESPACE_URI =
  "http://schemas.openxmlformats.org/package/2006/relationships";
const EMPTY_RELS_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  `<Relationships xmlns="${PACKAGE_RELATIONSHIPS_NAMESPACE_URI}"></Relationships>`;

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
 * Express an absolute package path as a relationship target relative to the
 * part at `partPath`. e.g. media `word/media/image1.png` for a part at
 * `word/headers/header2.xml` -> `../media/image1.png` (and `media/image1.png`
 * for a part at the `word/` root). The inverse of `resolveRelativePath`.
 */
function relativeTargetForPart(
  partPath: string,
  absoluteTarget: string,
): string {
  const lastSlash = partPath.lastIndexOf("/");
  const fromDir =
    lastSlash === -1 ? [] : partPath.slice(0, lastSlash).split("/");
  const to = absoluteTarget.split("/");
  let shared = 0;
  while (
    shared < fromDir.length &&
    shared < to.length - 1 &&
    fromDir[shared] === to[shared]
  ) {
    shared += 1;
  }
  return `${"../".repeat(fromDir.length - shared)}${to.slice(shared).join("/")}`;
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
  const xml = file
    ? await file.bytes().then((bytes) => decodeText(bytes, { ignoreBOM: true }))
    : EMPTY_RELS_XML;
  return xml.replace(
    /<Relationships(?<attrs>[^>]*)\/>/u,
    "<Relationships$<attrs>></Relationships>",
  );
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

  let ctXml = await ctFile
    .bytes()
    .then((bytes) => decodeText(bytes, { ignoreBOM: true }));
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

    // oxlint-disable-next-line no-await-in-loop -- each part's rels feed shared maxImageNum/maxId counters that must advance sequentially
    const relsXml = await readRelsOrStub(zip, relsPath);
    let maxId = findMaxRId(relsXml);
    const relEntries: string[] = [];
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
      maxId++;
      const mediaFilename = `image${maxImageNum}.${extension}`;
      const mediaPath = `word/media/${mediaFilename}`;
      const newRId = mintRelationshipId(maxId);

      // Add binary to ZIP
      zip.set(mediaPath, new Uint8Array(data), { level: compressionLevel });

      // Build relationship entry (target relative to the owning part).
      relEntries.push(
        `<Relationship Id="${newRId}" Type="${RELATIONSHIP_TYPES.image}" Target="${escapeXmlAttribute(relativeTargetForPart(partPath, mediaPath))}"/>`,
      );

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
      const updatedRelsXml = relsXml.replace(
        "</Relationships>",
        `${relEntries.join("")}</Relationships>`,
      );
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
}: Omit<PublishCanonicalImageResourcesOptions, "rebind">): Promise<void> => {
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
      const xml = decodeText(await entry.bytes(), { ignoreBOM: true });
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
  let xml = decodeText(await registry.bytes(), { ignoreBOM: true });
  for (const part of contentTypes) xml = replaceContentTypePart(xml, part);
  zip.set(registry.path, xml, { level: compressionLevel });
};

/** Publish allocated pictures into each owning story without rebinding canonical ids. */
export const publishCanonicalImageResources = async ({
  document,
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
    let xml = await readRelsOrStub(zip, relsPath);
    const local = parseRelationships(xml);
    const partPath = relsPath.replace("/_rels/", "/").replace(/\.rels$/u, "");
    let changed = false;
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
      if (desired?.type !== RELATIONSHIP_TYPES.image)
        return refuse(
          "unresolved",
          "A canonical inline picture has no owning image relationship.",
        );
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
      )
        return refuse(
          "unsafeTarget",
          "A canonical inline picture has an unsafe external target.",
        );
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
        if (!media && desired === source) continue;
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
      const root = parseXmlDocument(xml);
      const strict =
        root !== null &&
        getChildElements(root).some((element) =>
          getAttribute(element, null, "Type")?.startsWith(
            "http://purl.oclc.org/ooxml/officeDocument/relationships/",
          ),
        );
      const type = strict
        ? "http://purl.oclc.org/ooxml/officeDocument/relationships/image"
        : RELATIONSHIP_TYPES.image;
      const target =
        absolute === undefined
          ? desired.target
          : relativeTargetForPart(partPath, absolute);
      xml = appendCanonicalRelationship({
        xml,
        partPath: relsPath,
        relationshipXml: `<Relationship Id="${escapeXmlAttribute(id)}" Type="${type}" Target="${escapeXmlAttribute(target)}"${desired.targetMode === "External" ? ' TargetMode="External"' : ""}/>`,
      });
      local.set(id, {
        id,
        type: RELATIONSHIP_TYPES.image,
        target,
        ...(desired.targetMode === "External"
          ? { targetMode: "External" }
          : {}),
      });
      changed = true;
    }
    if (changed) zip.set(relsPath, xml, { level: compressionLevel });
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
    const relationships = parseRelationships(relsXml);
    const root = parseXmlDocument(relsXml);
    if (
      root?.name === undefined ||
      getLocalName(root.name) !== "Relationships" ||
      getNamespaceUri(root) !== PACKAGE_RELATIONSHIPS_NAMESPACE_URI
    ) {
      throw new DocxPackageFidelityError(
        "Cannot materialize hyperlinks into an invalid relationship part.",
      );
    }
    const strictRelationshipNamespace =
      "http://purl.oclc.org/ooxml/officeDocument/relationships";
    const relationshipType = getChildElements(root).some((child) =>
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
    let maxId = findMaxRId(relsXml);
    const relEntries: XmlElement[] = [];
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
            maxId += 1;
            nextId = `rId${maxId}`;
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
          type: "element",
          name: `${root.name.slice(0, -"Relationships".length)}Relationship`,
          attributes: {
            Id: nextId,
            Type: relationshipType,
            Target: href,
            TargetMode: "External",
          },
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
      (root.elements ??= []).push(...relEntries);
      zip.set(relsPath, captureVerbatimXml(root), { level: compressionLevel });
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
  DocumentBodyAuthorityOptions & {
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
const normalizePackageIdsInZip = async (
  zip: ZipArchive,
  compressionLevel: number,
): Promise<void> => {
  const xmlParts = new Map<string, string>();
  for (const file of zip.entries()) {
    const { path } = file;
    if (path.startsWith("word/") && path.endsWith(".xml")) {
      // oxlint-disable-next-line no-await-in-loop -- package parts share one id space and must be collected before rewriting
      const xml = await file
        .bytes()
        .then((bytes) => decodeText(bytes, { ignoreBOM: true }));
      assertValidOoxmlNumericIds(xml, path);
      xmlParts.set(path, xml);
    }
  }
  const normalizedParts = normalizeParaIdRangeInXmlParts(
    normalizeRevisionIdsInXmlParts(xmlParts),
  );
  for (const [path, xml] of await withParagraphIds(zip, normalizedParts))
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
const withParagraphIds = async (
  zip: ZipArchive,
  parts: ReadonlyMap<string, string>,
): Promise<ReadonlyMap<string, string>> => {
  const entries = zip.paths();
  if (isDigitallySignedPackage(entries)) return new Map();
  try {
    const plan = await planParaIdsReading({
      entries,
      read: async (name) => {
        const known = parts.get(name);
        if (known !== undefined) return known;
        const bytes = await zip.entry(name)?.bytes();
        return bytes === undefined
          ? null
          : decodeText(bytes, { ignoreBOM: true });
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
  const xml = decodeXmlBytes(read.value);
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

/**
 * Every pass a save owes the package as a whole, in one function so that the
 * full repack and the selective save cannot drift into running different ones.
 */
const normalizePackageOnSave = async (
  zip: ZipArchive,
  compressionLevel: number,
): Promise<void> => {
  await normalizePackageIdsInZip(zip, compressionLevel);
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
  source?: ZipArchive,
): Promise<ArrayBuffer> => {
  await reconcilePackageReferences(zip, compressionLevel, source);
  await normalizePackageOnSave(zip, compressionLevel);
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

const originalDocumentPart = (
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
    zip
      .entry("word/document.xml")
      ?.bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true })),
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
  DocumentBodyAuthorityOptions & {
    document: Document;
    originalZip: ZipArchive;
    outputZip: ZipArchive;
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
  originalDocument,
  originalCorePropertiesXml,
  compressionLevel,
  updateModifiedDate,
  modifiedBy,
  changedNoteParaIds,
  onDiagnostic,
  bodyAuthority,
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
    { xml: originalDocument?.xml, onDiagnostic, bodyAuthority },
  );
  if (originalDocument?.xml) {
    assertDocumentPackageFidelity({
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

  await dropAttachedTemplateReference(outputZip, compressionLevel);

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

  return generateDocxZip(outputZip, compressionLevel, originalZip);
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
  } = options;
  const exportDocument = withoutExhaustedComments(
    withoutOrphanCommentRanges(doc),
  );

  // Load the original ZIP
  const originalZip = await readPackageForSave(doc.originalBuffer);
  const [originalDocumentXml, originalCorePropertiesXml] = await Promise.all([
    originalZip
      .entry("word/document.xml")
      ?.bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true })),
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
    ...(modifiedBy !== undefined ? { modifiedBy } : {}),
    ...(changedNoteParaIds !== undefined ? { changedNoteParaIds } : {}),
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
    },
  );
  if (rawContent.documentXml) {
    assertDocumentPackageFidelity({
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

  await dropAttachedTemplateReference(newZip, compressionLevel);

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

  return generateDocxZip(newZip, compressionLevel, rawContent.originalZip);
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
// SETTINGS PART: ATTACHED TEMPLATE REFERENCE
// ============================================================================

const SETTINGS_PART = "word/settings.xml";
const SETTINGS_RELS_PART = "word/_rels/settings.xml.rels";

const ATTACHED_TEMPLATE_LOCAL_NAME = "attachedTemplate";

// Candidate spans in the raw payload. Which of them are actually removed is
// decided from the parsed tree, not from the prefix these patterns capture.
const ATTACHED_TEMPLATE_ELEMENT =
  /<(?<prefix>[\w.-]+:)?attachedTemplate\b[^>]*?(?:\/>|>\s*<\/(?:[\w.-]+:)?attachedTemplate>)/giu;

const RELATIONSHIP_ELEMENT =
  /<Relationship\b[^>]*?(?:\/>|>\s*<\/Relationship>)/giu;

// `Id` is spelled exactly that way in the package relationships schema.
const RELATIONSHIP_ID_ATTRIBUTE =
  /\bId\s*=\s*(?<quote>["'])(?<value>[^"']*)\k<quote>/u;

/** Result of filtering the settings part; `undefined` means "leave as it is". */
type SettingsWithoutAttachedTemplate = {
  settingsXml: string | undefined;
  relsXml: string | undefined;
};

/**
 * Drop `w:attachedTemplate` from a `word/settings.xml` payload together with the
 * relationships it resolves through.
 *
 * The elements are located in the parsed tree by namespace URI plus local name,
 * so both the Transitional and the Strict WordprocessingML namespace are
 * covered and a same-named element from a foreign namespace is left alone. Only
 * the relationship ids those elements reference are removed from the `.rels`
 * part: the settings part may also carry mail-merge and transform
 * relationships, and their `r:id` values must keep resolving.
 *
 * The removal itself is a byte splice, so everything else in both parts
 * round-trips exactly as authored.
 */
export function withoutAttachedTemplate(
  settingsXml: string,
  relsXml: string | undefined,
): SettingsWithoutAttachedTemplate {
  const root = parseXmlDocument(settingsXml);
  if (!root) {
    return { settingsXml: undefined, relsXml: undefined };
  }

  // Prefixes (empty string for the default namespace) that actually bind to
  // WordprocessingML on an `attachedTemplate` element in this part.
  const prefixes = new Set<string>();
  const referencedRIds = new Set<string>();
  for (const element of getChildElements(root)) {
    if (
      getLocalName(element.name) !== ATTACHED_TEMPLATE_LOCAL_NAME ||
      !WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(element) ?? "")
    ) {
      continue;
    }
    const name = element.name ?? "";
    const separatorIndex = name.indexOf(":");
    prefixes.add(separatorIndex === -1 ? "" : name.slice(0, separatorIndex));
    const rId = getAttribute(element, "r", "id");
    if (rId) {
      referencedRIds.add(rId);
    }
  }

  if (prefixes.size === 0) {
    return { settingsXml: undefined, relsXml: undefined };
  }

  const filteredSettings = settingsXml.replace(
    ATTACHED_TEMPLATE_ELEMENT,
    (match, prefix: string | undefined) =>
      prefixes.has(prefix?.slice(0, -1) ?? "") ? "" : match,
  );

  return {
    settingsXml:
      filteredSettings === settingsXml ? undefined : filteredSettings,
    relsXml:
      relsXml === undefined
        ? undefined
        : withoutRelationships(relsXml, referencedRIds),
  };
}

/** Drop the named relationships from a `.rels` payload; `undefined` when unchanged. */
function withoutRelationships(
  relsXml: string,
  ids: ReadonlySet<string>,
): string | undefined {
  if (ids.size === 0) {
    return undefined;
  }
  const filtered = relsXml.replace(RELATIONSHIP_ELEMENT, (relationship) => {
    const id = RELATIONSHIP_ID_ATTRIBUTE.exec(relationship)?.groups?.["value"];
    return id !== undefined && ids.has(id) ? "" : relationship;
  });
  return filtered === relsXml ? undefined : filtered;
}

/**
 * The settings part and its relationships are otherwise copied from the source
 * package byte for byte. `w:attachedTemplate` resolves through a relationship
 * whose target sits outside the package (`TargetMode="External"`); the document
 * model has no field for it, so a preserved copy would carry a reference folio
 * can neither read nor rewrite. Both sides are filtered on save.
 */
async function dropAttachedTemplateReference(
  zip: ZipArchive,
  compressionLevel: number,
): Promise<void> {
  const settingsFile = zip.entry(SETTINGS_PART);
  if (!settingsFile) {
    return;
  }
  const relsFile = zip.entry(SETTINGS_RELS_PART);
  const filtered = withoutAttachedTemplate(
    await settingsFile
      .bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true })),
    await relsFile
      ?.bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true })),
  );

  if (filtered.settingsXml !== undefined) {
    zip.set(SETTINGS_PART, filtered.settingsXml, { level: compressionLevel });
  }
  if (filtered.relsXml !== undefined) {
    zip.set(SETTINGS_RELS_PART, filtered.relsXml, { level: compressionLevel });
  }
}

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

  for (const [path, content] of updates) {
    zip.set(
      path,
      typeof content === "string"
        ? encodeUtf8(content)
        : new Uint8Array(content),
      { level: compressionLevel },
    );
  }

  await normalizePackageOnSave(zip, compressionLevel);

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

  // Generate new rId
  const newRId = `rId${findMaxRId(relsXml) + 1}`;

  // Build new relationship element
  const targetModeAttr =
    relationship.targetMode === "External" ? ' TargetMode="External"' : "";

  const newRelElement = `<Relationship Id="${newRId}" Type="${relationship.type}" Target="${escapeXmlAttribute(relationship.target)}"${targetModeAttr}/>`;

  // Insert before closing tag
  const updatedRelsXml = relsXml.replace(
    "</Relationships>",
    `${newRelElement}</Relationships>`,
  );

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
    const contentTypesXml = await contentTypesFile
      .bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true }));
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

  const relEntries: string[] = [];
  const contentTypeParts: { partName: string; contentType: string }[] = [];
  let maxHeaderNum = findMaxHeaderFooterNum(zip, "header");
  let maxFooterNum = findMaxHeaderFooterNum(zip, "footer");
  // The zip's document rels may hold relationships the model map does not
  // (the fresh-document seed writes styles/numbering/settings rels directly),
  // so they count as taken ids too.
  const relsPath = "word/_rels/document.xml.rels";
  const relsXml = await readRelsOrStub(zip, relsPath);
  const zipRels = parseRelationships(relsXml);
  // Seed the rId counter above every numeric id already in use — in the
  // relationship map, the zip rels, AND as a header/footer map key — so a
  // freshly minted id can never collide with another (possibly
  // not-yet-materialized) part.
  let maxRId = findMaxRId(relsXml);
  const considerNumericRId = (id: string): void => {
    const match = /^rId(?<num>\d+)$/u.exec(id);
    if (match) {
      // SAFETY: named group `num` always present when the regex matches.
      const n = Number.parseInt(match.groups!["num"]!, 10);
      if (n > maxRId) {
        maxRId = n;
      }
    }
  };
  for (const id of rels.keys()) {
    considerNumericRId(id);
  }
  for (const id of doc.package.headers?.keys() ?? []) {
    considerNumericRId(id);
  }
  for (const id of doc.package.footers?.keys() ?? []) {
    considerNumericRId(id);
  }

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
          relEntries.push(
            `<Relationship Id="${escapeXmlAttribute(rId)}" Type="${relType}" Target="${escapeXmlAttribute(existing.target)}"/>`,
          );
        continue;
      }
      // When the id is already taken by an unrelated relationship, mint a fresh
      // one and re-point the section references — reusing it would duplicate the
      // id or resolve the header reference to the wrong (non-header) target.
      let effectiveRId = rId;
      if (existing) {
        effectiveRId = `rId${++maxRId}`;
        const headerFooter = map.get(rId);
        if (headerFooter) {
          map.delete(rId);
          map.set(effectiveRId, headerFooter);
        }
        const body = doc.package.document;
        doc.package.document = {
          ...body,
          content: body.content.map((block) =>
            block.type === "paragraph" && block.sectionProperties !== undefined
              ? cloneParagraphWithPropertySource(block, {
                  sectionProperties: structuredClone(block.sectionProperties),
                })
              : block,
          ),
          ...(body.finalSectionProperties === undefined
            ? {}
            : {
                finalSectionProperties: structuredClone(
                  body.finalSectionProperties,
                ),
              }),
        };
        for (const block of doc.package.document.content) {
          if (block.type === "paragraph") {
            remapRefs(
              isHeader
                ? block.sectionProperties?.headerReferences
                : block.sectionProperties?.footerReferences,
              rId,
              effectiveRId,
            );
          }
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
      relEntries.push(
        `<Relationship Id="${escapeXmlAttribute(effectiveRId)}" Type="${relType}" Target="${filename}"/>`,
      );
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
    zip.set(
      relsPath,
      relsXml.replace(
        "</Relationships>",
        `${relEntries.join("")}</Relationships>`,
      ),
      compressionOptions,
    );

  const ctFile = zip.entry("[Content_Types].xml");
  if (ctFile) {
    const original = await ctFile
      .bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true }));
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
type AppendCanonicalRelationshipOptions = {
  xml: string;
  relationshipXml: string;
  partPath: string;
};
const appendCanonicalRelationship = ({
  xml,
  relationshipXml,
  partPath,
}: AppendCanonicalRelationshipOptions): string => {
  const parsed = parseStreamingXmlWithSourceRanges(xml);
  if (parsed.status !== "parsed")
    throw new DocxPackageFidelityError(
      `Cannot read canonical relationships in ${partPath}`,
    );
  const root = getChildElements(parsed.value).find(
    (element) =>
      getLocalName(element.name ?? "") === "Relationships" &&
      getNamespaceUri(element) === PACKAGE_RELATIONSHIPS_NAMESPACE_URI,
  );
  const range = root ? getXmlSourceRange(root) : undefined;
  if (!root?.name || !range)
    throw new DocxPackageFidelityError(
      `Cannot find canonical relationship root in ${partPath}`,
    );
  const sourceRoot = xml.slice(range.start, range.end);
  const bound = relationshipXml.replace(
    "<Relationship ",
    `<Relationship xmlns="${PACKAGE_RELATIONSHIPS_NAMESPACE_URI}" `,
  );
  const selfClosing = sourceRoot.endsWith("/>");
  const close = xml.lastIndexOf("</", range.end);
  if (!selfClosing && close < range.start)
    throw new DocxPackageFidelityError(
      `Cannot extend canonical relationships in ${partPath}`,
    );
  const result = spliceXml(xml, [
    selfClosing
      ? {
          start: range.end - 2,
          end: range.end,
          newXml: ">" + bound + `</${root.name}>`,
        }
      : { start: close, end: close, newXml: bound },
  ]);
  if (result === null)
    throw new DocxPackageFidelityError(
      `Cannot splice canonical relationships in ${partPath}`,
    );
  return result;
};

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

    if (bodyAuthority === "canonical") {
      if (localRels.has(watermark.imageRId))
        throw new DocxPackageFidelityError(
          `A canonical picture watermark relationship ${watermark.imageRId} has a conflicting target`,
        );
      const relXml =
        canonical.mode === "external"
          ? `<Relationship Id="${escapeXmlAttribute(watermark.imageRId)}" Type="${RELATIONSHIP_TYPES.image}" Target="${escapeXmlAttribute(canonical.url)}" TargetMode="External"/>`
          : `<Relationship Id="${escapeXmlAttribute(watermark.imageRId)}" Type="${RELATIONSHIP_TYPES.image}" Target="${escapeXmlAttribute(relativeTargetForPart(partPath, canonical.absolute))}"/>`;
      relsXmlByPath.set(
        relsPath,
        appendCanonicalRelationship({
          xml: relsXml,
          relationshipXml: relXml,
          partPath: relsPath,
        }),
      );
      changedPaths.add(relsPath);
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
      resolvedRId = `rId${findMaxRId(relsXml) + 1}`;
      const relXml =
        canonical.mode === "external"
          ? `<Relationship Id="${resolvedRId}" Type="${RELATIONSHIP_TYPES.image}" Target="${escapeXmlAttribute(canonical.url)}" TargetMode="External"/>`
          : `<Relationship Id="${resolvedRId}" Type="${RELATIONSHIP_TYPES.image}" Target="${escapeXmlAttribute(relativeTargetForPart(partPath, canonical.absolute))}"/>`;
      relsXmlByPath.set(
        relsPath,
        relsXml.replace("</Relationships>", `${relXml}</Relationships>`),
      );
      changedPaths.add(relsPath);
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
type CollectHeaderFooterUpdatesOptions = SaveDiagnosticOptions & {
  sourceZip: ZipArchive;
};

export async function collectHeaderFooterUpdates(
  doc: Document,
  { sourceZip, onDiagnostic }: CollectHeaderFooterUpdatesOptions,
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
        const bindings = sourceFile
          ? readRootNamespaceBindings(
              await sourceFile
                .bytes()
                .then((bytes) => decodeText(bytes, { ignoreBOM: true })),
            )
          : new Map<string, string>();
        updates.set(
          path,
          serializeHeaderFooter(headerFooter, {
            path,
            bindings,
            onDiagnostic,
            originalBuffer: doc.originalBuffer,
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
type SerializeHeadersFootersOptions = SaveDiagnosticOptions & {
  doc: Document;
  zip: ZipArchive;
  compressionLevel: number;
};
async function serializeHeadersFootersToZip({
  doc,
  zip,
  compressionLevel,
  onDiagnostic,
}: SerializeHeadersFootersOptions): Promise<void> {
  const compressionOptions = { level: compressionLevel };
  for (const [filename, xml] of await collectHeaderFooterUpdates(doc, {
    sourceZip: zip,
    onDiagnostic,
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

type NotePartSerializations = Pick<
  PatchNotePartIntoZipOptions,
  "currentXml" | "fromOriginal"
>;

/** The model's notes of one kind as a note part, and the source part's baseline. */
const notePartSerializations = (
  doc: Document,
  elementName: "footnote" | "endnote",
): NotePartSerializations => {
  if (elementName === "footnote") {
    const footnotes = doc.package.footnotes ?? [];
    return {
      currentXml: serializeFootnotes(footnotes),
      fromOriginal: (xml) => {
        const source = parseFootnotes(xml).getNormalFootnotes();
        return {
          baselineXml: serializeFootnotes(source),
          replacementXml: serializeNewFootnotesPart(footnotes, {
            document: doc,
            sourceNoteIds: new Set(source.map(({ id }) => id)),
          }),
        };
      },
    };
  }
  const endnotes = doc.package.endnotes ?? [];
  return {
    currentXml: serializeEndnotes(endnotes),
    fromOriginal: (xml) => {
      const source = parseEndnotes(xml).getNormalEndnotes();
      return {
        baselineXml: serializeEndnotes(source),
        replacementXml: serializeNewEndnotesPart(endnotes, {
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
  const { currentXml, fromOriginal } = notePartSerializations(doc, elementName);
  const { baselineXml, replacementXml } = fromOriginal(originalXml);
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
  const contentTypesXml = await contentTypesFile
    .bytes()
    .then((bytes) => decodeText(bytes, { ignoreBOM: true }));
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
  if (!relationshipsXml.includes(relationshipType)) {
    const relationshipId = `rId${findMaxRId(relationshipsXml) + 1}`;
    const target = partPath.slice("word/".length);
    newZip.set(
      relationshipsPath,
      relationshipsXml.replace(
        "</Relationships>",
        () =>
          `<Relationship Id="${relationshipId}" Type="${relationshipType}" Target="${target}"/></Relationships>`,
      ),
      compressionOptions,
    );
  }

  newZip.set(partPath, serializedPart, compressionOptions);
}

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
  const xml = await file
    .bytes()
    .then((bytes) => decodeText(bytes, { ignoreBOM: true }));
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
  if (!file) {
    await materializeNewNotePart({
      contentType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
      newZip,
      partPath: "word/numbering.xml",
      relationshipType: RELATIONSHIP_TYPES.numbering,
      serializedPart: serializeNumberingXml(numbering),
      compressionLevel,
    });
    return;
  }
  let baseline = doc.originalBuffer ? numberingBaselines.get(doc) : undefined;
  if (!baseline || baseline.originalBuffer !== doc.originalBuffer) {
    const originalXml = await file
      .bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true }));
    baseline = {
      originalBuffer: doc.originalBuffer,
      originalXml,
      serializedXml: serializeNumberingXml(
        parseNumbering(originalXml).definitions,
      ),
    };
    if (doc.originalBuffer) {
      numberingBaselines.set(doc, baseline);
    }
  }
  const currentXml = serializeNumberingXml(numbering);
  const patched = patchNumberingDefinitions({
    originalXml: baseline.originalXml,
    baselineXml: baseline.serializedXml,
    currentXml,
  });
  if (patched === null || patched === baseline.originalXml) {
    return;
  }
  newZip.set(file.path, patched, { level: compressionLevel });
}

const STYLES_PART_PATH = "word/styles.xml";
const STYLES_CLOSE_ROOT = "</w:styles>";

/**
 * One serialized element with the namespace declarations its own prefixes
 * need, for splicing into a part whose root binds them differently (or not
 * at all). A prefix no table knows throws rather than being written unbound.
 */
const selfBoundFragment = (fragment: string, partPath: string): string => {
  const openEnd = fragment.indexOf(">");
  const selfClosing = fragment[openEnd - 1] === "/";
  const rootName = /^<(?<name>[^\s/>]+)/u.exec(fragment)?.groups?.["name"];
  if (openEnd === -1 || rootName === undefined) {
    throw new DocxPackageFidelityError(
      `Cannot splice a malformed element into ${partPath}`,
    );
  }
  return serializePartElement({
    partPath,
    rootName,
    rootAttributes: fragment
      .slice(rootName.length + 1, selfClosing ? openEnd - 1 : openEnd)
      .trim(),
    baselinePrefixes: [],
    sourceBindings: undefined,
    body: selfClosing
      ? ""
      : fragment.slice(openEnd + 1, fragment.lastIndexOf("</")),
  });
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
const definedStyleIds = (stylesXml: string): ReadonlySet<string> => {
  const root = parseXml(stylesXml);
  const styles =
    findChildByNamespaceUri(root, WORDPROCESSINGML_NAMESPACE_URIS, "styles") ??
    root;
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
 * Append styles the model defines but the original `word/styles.xml` lacks.
 * Existing styles stay byte-exact (edits to them are not written here, the
 * part is otherwise preserved verbatim); only minted definitions, such as the
 * per-language clones a bilingual transform adds, are emitted before the root
 * close so paragraphs referencing them resolve on reopen.
 */
/**
 * The styles to write into a package folio is authoring: the model's, plus any
 * reference character style the serializers are about to emit for this
 * package's comments and notes but the style table does not define. See
 * `noteReferenceStyles.ts` — the reference mark would otherwise carry a
 * `w:rStyle` pointing at nothing.
 *
 * Only for a package folio writes from scratch. Repacking a document someone
 * else authored preserves `word/styles.xml` byte for byte, and adding a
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

/**
 * The attributes of a source `w:style` the model does not hold, such as
 * `w:customStyle`, spelled for an element the serializer writes under `w:`.
 */
const unmodeledStyleAttributes = (element: XmlElement): string[] =>
  Object.entries(element.attributes ?? {}).flatMap(([name, value]) => {
    if (name === "xmlns" || name.startsWith("xmlns:")) return [];
    const local = getLocalName(name);
    const word = WORDPROCESSINGML_NAMESPACE_URIS.has(
      resolveAttributeNamespaceUri(element, name) ?? "",
    );
    if (word && MODELED_STYLE_ATTRIBUTES.has(local)) return [];
    return [
      `${word ? `w:${local}` : name}="${escapeXmlAttribute(String(value))}"`,
    ];
  });

type UnmodeledStyleChildrenOptions = {
  element: XmlElement;
  xml: string;
  canonicalPrefixes: boolean;
};

/**
 * The children of a source `w:style` the model does not hold (`w:aliases`,
 * `w:locked`, `w:rsid`, extensions): byte for byte from a part spelled with
 * the serializer's prefixes, otherwise with their own namespace bindings.
 */
const unmodeledStyleChildren = ({
  element,
  xml,
  canonicalPrefixes,
}: UnmodeledStyleChildrenOptions): { localName: string; xml: string }[] =>
  getChildElements(element).flatMap((child) => {
    const word = WORDPROCESSINGML_NAMESPACE_URIS.has(
      getNamespaceUri(child) ?? "",
    );
    const local = getLocalName(child.name ?? "");
    if (word && MODELED_STYLE_CHILDREN.has(local)) return [];
    const range = getXmlSourceRange(child);
    if (!range)
      throw new DocxPackageFidelityError(
        "Cannot locate a style definition child in word/styles.xml",
      );
    return [
      {
        localName: word ? local : "",
        xml: canonicalPrefixes
          ? xml.slice(range.start, range.end)
          : captureVerbatimXml(child),
      },
    ];
  });

type SourceStyleReplacementOptions = {
  document: Document;
  xml: string;
  partPath: string;
};

/**
 * The source style part with every definition the canonical document changed
 * since it was opened written in place: a changed style is replaced by the
 * model's serialization, a removed one is dropped, and changed defaults or
 * latent-style defaults replace their element. Every other byte of the part
 * stays as authored. Latent-style exceptions are not modeled, so the source's
 * own are kept inside the replaced element.
 */
const withSourceStyleReplacements = ({
  document,
  xml,
  partPath,
}: SourceStyleReplacementOptions): string => {
  const source = getDocumentSourceStyles(document);
  if (source.type !== "captured" || source.styles === undefined) return xml;
  const baseline = source.styles;
  const current: StyleDefinitions = document.package.styles ?? { styles: [] };
  const currentById = new Map(
    current.styles.map((style) => [style.styleId, style]),
  );
  const changedStyleIds = new Set(
    baseline.styles
      .filter(
        (style) =>
          canonicalJson(style) !==
          canonicalJson(currentById.get(style.styleId)),
      )
      .map(({ styleId }) => styleId),
  );
  const defaultsChanged =
    canonicalJson(baseline.docDefaults) !== canonicalJson(current.docDefaults);
  const latentChanged =
    canonicalJson(baseline.latentStyles) !==
    canonicalJson(current.latentStyles);
  if (changedStyleIds.size === 0 && !defaultsChanged && !latentChanged)
    return xml;
  const fail = (message: string): never => {
    throw new DocxPackageFidelityError(`${message} in ${partPath}`);
  };
  const parsed = parseStreamingXmlWithSourceRanges(xml);
  if (parsed.status !== "parsed") return fail("Cannot read the style table");
  const root = getChildElements(parsed.value).find(
    (element) =>
      getLocalName(element.name ?? "") === "styles" &&
      WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(element) ?? ""),
  );
  const rootRange = root ? getXmlSourceRange(root) : undefined;
  if (!root || !rootRange) return fail("Cannot find the style table root");
  const rootClose = xml.lastIndexOf("</", rootRange.end);
  if (rootClose < rootRange.start)
    return fail("Cannot extend an empty style table");
  // The serializer writes `w:`; a part spelled otherwise gets each written
  // element with its own namespace declarations, so the prefixes resolve.
  const canonicalPrefixes = hasCanonicalWordprocessingPrefixes(xml);
  const fragment = canonicalPrefixes
    ? (markup: string) => markup
    : (markup: string) =>
        markup === "" ? "" : selfBoundFragment(markup, partPath);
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
      (_child, range) => {
        seen.defaults = true;
        if (!defaultsChanged) return;
        splices.push({
          ...range,
          newXml:
            current.docDefaults === undefined
              ? ""
              : fragment(serializeDocumentDefaults(current)),
        });
      },
    ],
    [
      "latentStyles",
      (child, range) => {
        seen.latent = true;
        if (!latentChanged) return;
        // A part spelled with the serializer's prefixes keeps each exception
        // byte for byte; any other spelling carries its own bindings.
        const exceptions = getChildElements(child).map((exception) => {
          const exceptionRange = getXmlSourceRange(exception);
          if (!exceptionRange)
            return fail("Cannot locate a latent style exception");
          return canonicalPrefixes
            ? xml.slice(exceptionRange.start, exceptionRange.end)
            : captureVerbatimXml(exception);
        });
        splices.push({
          ...range,
          newXml:
            current.latentStyles === undefined
              ? ""
              : fragment(
                  serializeLatentStylesAround(
                    current.latentStyles,
                    exceptions.join(""),
                  ),
                ),
        });
      },
    ],
    [
      "style",
      (child, range) => {
        seen.firstStyle ??= range.start;
        const styleId = getAttributeByNamespaceUri(
          child,
          WORDPROCESSINGML_NAMESPACE_URIS,
          "styleId",
        );
        if (styleId === null || !changedStyleIds.has(styleId)) return;
        const next = currentById.get(styleId);
        splices.push({
          ...range,
          newXml:
            next === undefined
              ? ""
              : fragment(
                  serializeStyle(next, {
                    attributes: unmodeledStyleAttributes(child),
                    children: unmodeledStyleChildren({
                      element: child,
                      xml,
                      canonicalPrefixes,
                    }),
                  }),
                ),
        });
      },
    ],
  ]);
  for (const child of getChildElements(root)) {
    const range = getXmlSourceRange(child);
    if (!range) return fail("Cannot locate a style table element");
    firstChild ??= range.start;
    if (WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(child) ?? ""))
      rewrite.get(getLocalName(child.name ?? ""))?.(child, range);
  }
  // ECMA-376 orders the defaults first, then the latent styles, then styles;
  // two elements the part lacks may land at one position, in that order.
  const insertions = new Map<number, string>();
  const insert = (at: number, markup: string) =>
    insertions.set(at, (insertions.get(at) ?? "") + fragment(markup));
  if (defaultsChanged && !seen.defaults && current.docDefaults !== undefined)
    insert(firstChild ?? rootClose, serializeDocumentDefaults(current));
  if (latentChanged && !seen.latent && current.latentStyles !== undefined)
    insert(
      seen.firstStyle ?? rootClose,
      serializeLatentStylesAround(current.latentStyles, ""),
    );
  for (const [at, newXml] of insertions)
    splices.push({ start: at, end: at, newXml });
  return spliceXml(xml, splices) ?? fail("Cannot splice the style table");
};

/**
 * One style owner for full repack and selective overlays: styles the model
 * defines but the part lacks are appended, and on a canonical save every
 * definition the session changed is written in place.
 */
export async function planStyles(
  doc: Document,
  originalZip: ZipArchive,
  bodyAuthority: "canonical" | "model" | undefined,
): Promise<AddedStylesPlan> {
  const styles = doc.package.styles;
  const replacing =
    bodyAuthority === "canonical" &&
    getDocumentSourceStyles(doc).type === "captured";
  if (!replacing && (!styles || styles.styles.length === 0)) {
    return { type: "unchanged" };
  }
  const file = findNotePartEntry(originalZip, STYLES_PART_PATH);
  const originalXml = file
    ? await file.bytes().then((bytes) => decodeText(bytes, { ignoreBOM: true }))
    : null;
  // The root closes under whatever prefix the part binds WordprocessingML
  // to. Reading only `</w:styles>` took an `x:styles` part for "no usable
  // styles part" and replaced it wholesale with the model's serialization.
  const rootName =
    originalXml === null
      ? undefined
      : /<(?![?!])(?<name>[^\s/>]+)/u.exec(originalXml)?.groups?.["name"];
  const rootClose =
    originalXml !== null &&
    rootName !== undefined &&
    getLocalName(rootName) === "styles"
      ? originalXml.lastIndexOf(`</${rootName}>`)
      : -1;
  if (file === null || originalXml === null || rootClose < 0) {
    return !styles || styles.styles.length === 0
      ? { type: "unchanged" }
      : { type: "materialize", styles };
  }
  const replaced = replacing
    ? withSourceStyleReplacements({
        document: doc,
        xml: originalXml,
        partPath: file.path,
      })
    : originalXml;
  // The part's ids and the ids already appended in this pass: two model styles
  // sharing an id would otherwise both be written, and a duplicate `w:styleId`
  // makes the style a paragraph resolves to a matter of document order.
  const existing = new Set(definedStyleIds(originalXml));
  const added: Style[] = [];
  for (const style of styles?.styles ?? []) {
    if (existing.has(style.styleId)) {
      continue;
    }
    existing.add(style.styleId);
    added.push(style);
  }
  if (added.length === 0) {
    return replaced === originalXml
      ? { type: "unchanged" }
      : { type: "patch", path: file.path, xml: replaced };
  }
  // The serializer writes `w:`; a part spelled otherwise gets each appended
  // style with its own namespace declarations, so the prefixes resolve.
  const canonical = hasCanonicalWordprocessingPrefixes(replaced);
  const close = replaced.lastIndexOf(`</${rootName}>`);
  const patched =
    replaced.slice(0, close) +
    added
      .map((style) =>
        canonical
          ? serializeStyle(style)
          : selfBoundFragment(serializeStyle(style), file.path),
      )
      .join("") +
    replaced.slice(close);
  return { type: "patch", path: file.path, xml: patched };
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
  const plan = await planStyles(doc, originalZip, bodyAuthority);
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
  currentXml: string;
  /**
   * The source part re-read and re-written (the baseline an unedited note
   * matches), and the model's part as a new one would be written, which marks
   * only the notes the source part does not have.
   */
  fromOriginal: (originalXml: string) => {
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
  currentXml,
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
  const originalXml = decodeText(originalBytes, { ignoreBOM: true });
  const { baselineXml, replacementXml } = fromOriginal(originalXml);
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

    // Update dcterms:modified
    if (result.includes("<dcterms:modified")) {
      result = result.replace(
        /<dcterms:modified[^<>]*>[^<]*<\/dcterms:modified>/u,
        `<dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified>`,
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
    originalDocument: undefined,
    originalCorePropertiesXml: await zip
      .entry("docProps/core.xml")
      ?.bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true })),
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
    const contentTypes = await contentTypesFile
      .bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true }));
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
