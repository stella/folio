import { Result } from "better-result";

import { DOCX_CONFORMANCE_CLASSES } from "@stll/docx-core/model";
import {
  assertXmlResourceLimits,
  XmlResourceLimitError,
} from "@stll/docx-core/xml/limits";
import { type ZipArchive, type ZipEntry, ZipError } from "@stll/docx-core/zip";
/**
 * Selective Save Module
 *
 * Orchestrates selective XML patching for the save flow.
 * Serializes full document.xml, validates patch safety, builds patched XML,
 * and calls applyUpdatesToZip() to produce the final DOCX.
 *
 * Returns null on any failure, signaling the caller to fall back to full repack.
 */

import { recordSelectiveSaveAttempt } from "../layout-engine/layoutInstrumentation";
import type { Document } from "../types/document";
import type { SelectiveSaveDecline } from "../types/selectiveSaveDecline";
import { decodeText } from "../utils/textEncoding";
import {
  type CommentExtendedInfo,
  parseCommentsExtended,
} from "./commentParser";
import {
  withoutExhaustedComments,
  withoutOrphanCommentRanges,
} from "./commentRangeIntegrity";
import { hasUnsynthesizedReplyRanges } from "./commentReplyMarkers";
import { detectDocxConformanceClass } from "./conformance";
import { publishCopiedPackageParts } from "./copiedPackageParts";
import { readPackageForSave } from "./mainDocumentPart";
import { validateFolioDocumentModel } from "./modelValidation";
import { parseNumbering } from "./numberingParser";
import { normalizeImportedNumericIds } from "./numericIdNormalization";
import { isUnsafePackagePath } from "./packageParts";
import { visitDocxParagraphs } from "./paragraphTraversal";
import { RELATIONSHIP_TYPES, resolveRelativePath } from "./relsParser";
import {
  applyUpdatesToZip,
  collectHeaderFooterUpdates,
  type CommentPart,
  COMMENTS_EXTENDED_PART,
  COMMENTS_EXTENDED_PART_LOWER,
  COMMENTS_RELS_PART,
  hasModelDrivenPictureWatermark,
  hasUnmaterializedHeaderFooter,
  hasUnmaterializedHyperlinkBindings,
  hasUnmaterializedInlineResources,
  patchNotePartXml,
  planStyles,
  publishCanonicalImageResources,
  readRelsOrStub,
  updateCoreProperties,
  withCommentPartContentType,
  withCommentPartRelationship,
  withoutAttachedTemplate,
} from "./rezip";
import type { SaveDiagnostic, SaveDiagnosticOptions } from "./saveDiagnostics";
import { DEFAULT_SELECTIVE_SAVE_MAX_BYTES } from "./selectiveSaveFlags";
import {
  buildPatchedDocumentXml,
  buildPatchedNoteXml,
  collectAddedNumberingDefs,
  collectParaIds,
  patchNumberingDefinitions,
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
  serializeDocumentPart,
} from "./serializer/documentSerializer";
import {
  serializeEndnotes,
  serializeFootnotes,
} from "./serializer/noteSerializer";
import { serializeNumberingXml } from "./serializer/numberingSerializer";
import { readRootNamespaceBindings } from "./serializer/partNamespaces";
import { createReplayFragmentValidation } from "./storyBlockReplay";
import { buildStructuralDocumentPatch } from "./structuralXmlPatch";

/**
 * How a note part takes its edits. `paragraphs` splices the edited paragraphs
 * alone, which is faithful only when no note changed shape. `notes` is the
 * repack's note patch: it also rewrites a note whose tables, rows, cell
 * properties or row-level revisions changed, which sit outside every
 * paragraph.
 */
type NoteSplice = "paragraphs" | "notes";

type PatchNotePartsOptions = {
  zip: ZipArchive;
  doc: Document;
  candidateIds: Set<string>;
  updates: Map<string, string>;
  splice: NoteSplice;
};

/**
 * Splice edited footnote/endnote paragraphs into their parts and return the
 * candidate ids that could NOT be routed to a note part (an id that is neither
 * a body nor a note paragraph — the caller bails on those).
 *
 * The document model only retains the normal notes, so this never rewrites a
 * whole note part (that would drop the separator notes the model omits): it
 * splices the edited note paragraphs (or, under `notes`, the notes whose
 * shape changed), keeping separators and unedited notes byte-exact.
 *
 * Returns null to signal the caller should bail to a full repack (a note
 * paragraph could not be spliced safely).
 */
async function patchNoteParts({
  zip,
  doc,
  candidateIds,
  updates,
  splice,
}: PatchNotePartsOptions): Promise<Set<string> | null> {
  const footnotes = doc.package.footnotes ?? [];
  const endnotes = doc.package.endnotes ?? [];
  const remainingIds = new Set(candidateIds);
  if (footnotes.length === 0 && endnotes.length === 0) {
    return remainingIds;
  }

  // Word writes note parts at the conventional lowercase path; match
  // case-insensitively so a producer that cased them differently still hits the
  // existing entry (writing a new-cased path would duplicate the part).
  const findPart = (conventionalLowerPath: string) => {
    const direct = zip.entry(conventionalLowerPath);
    if (direct) {
      return direct;
    }
    for (const [path, file] of zip
      .entries()
      .map((archiveEntry) => [archiveEntry.path, archiveEntry] as const)) {
      if (path.toLowerCase() === conventionalLowerPath) {
        return file;
      }
    }
    return null;
  };

  const patchPart = async (
    elementName: "footnote" | "endnote",
    serialize: () => string,
  ): Promise<boolean> => {
    const file = findPart(`word/${elementName}s.xml`);
    if (!file) {
      return true;
    }
    const originalXml = await file
      .bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true }));
    const originalIds = collectParaIds(originalXml);
    switch (splice) {
      case "paragraphs": {
        const partIds = new Set<string>();
        for (const id of remainingIds) {
          if (originalIds.has(id)) {
            partIds.add(id);
          }
        }
        if (partIds.size === 0) {
          return true;
        }
        const patched = buildPatchedNoteXml(originalXml, serialize(), partIds);
        if (patched === null) {
          return false;
        }
        updates.set(file.path, patched);
        for (const id of partIds) {
          remainingIds.delete(id);
        }
        return true;
      }
      case "notes": {
        // A note paragraph is the part's when the source or the model holds
        // it there: one an edit inserted or removed counts too.
        const serializedIds = collectParaIds(serialize());
        const partIds = new Set(
          [...remainingIds].filter(
            (id) => originalIds.has(id) || serializedIds.has(id),
          ),
        );
        if (partIds.size === 0) {
          return true;
        }
        const patch = patchNotePartXml({
          doc,
          elementName,
          originalXml,
          changedParaIds: partIds,
        });
        // A refusal is the repack's to resolve: it rewrites the note part
        // from the model where a splice would break a comment range.
        if (patch.type === "refused") {
          return false;
        }
        if (patch.xml !== originalXml) {
          updates.set(file.path, patch.xml);
        }
        for (const id of partIds) {
          remainingIds.delete(id);
        }
        return true;
      }
      default: {
        const unreachable: never = splice;
        return unreachable;
      }
    }
  };

  if (
    footnotes.length > 0 &&
    !(await patchPart("footnote", () => serializeFootnotes(footnotes)))
  ) {
    return null;
  }
  if (
    endnotes.length > 0 &&
    !(await patchPart("endnote", () => serializeEndnotes(endnotes)))
  ) {
    return null;
  }

  return remainingIds;
}

const findZipEntryCaseInsensitive = (
  zip: ZipArchive,
  lowerPath: string,
): ZipEntry | null => {
  const direct = zip.entry(lowerPath);
  if (direct) {
    return direct;
  }
  for (const [path, file] of zip
    .entries()
    .map((archiveEntry) => [archiveEntry.path, archiveEntry] as const)) {
    if (path.toLowerCase() === lowerPath) {
      return file;
    }
  }
  return null;
};

const commentsExtendedInfoEqual = (
  a: Map<string, CommentExtendedInfo>,
  b: Map<string, CommentExtendedInfo>,
): boolean => {
  if (a.size !== b.size) {
    return false;
  }
  for (const [paraId, infoA] of a) {
    const infoB = b.get(paraId);
    // `w15:done` is optional and defaults to "0"/false, so a source that omits
    // it must compare equal to one that writes `w15:done="0"` — otherwise an
    // unchanged, done-less thread is flagged as changed and needlessly rewritten.
    if (
      !infoB ||
      infoA.parentParaId !== infoB.parentParaId ||
      (infoA.done ?? false) !== (infoB.done ?? false)
    ) {
      return false;
    }
  }
  return true;
};

/**
 * Reconcile commentsExtended.xml on the selective path. Returns `false` to
 * signal the caller must bail to a full repack (which owns removing / rewiring
 * the part + content-type + relationship as a unit); `true` when the part is
 * unchanged or was safely patched into `updates`.
 *
 * - Threading unchanged (compared through the same parser, so attribute-order
 *   noise is ignored): leave the part byte-exact.
 * - Threading removed (no desired part but a baseline exists): bail — removing
 *   the part plus its dangling override/relationship cleanly is the full
 *   repack's job.
 * - Threading changed: write the part and ensure its override + relationship,
 *   bailing if the packaging files needed to wire it are absent.
 */
async function patchCommentsExtended(
  zip: ZipArchive,
  plan: CommentPartPlan,
  updates: Map<string, string>,
): Promise<boolean> {
  const desiredXml = serializeCommentsExtended(plan);
  const existing = findZipEntryCaseInsensitive(
    zip,
    COMMENTS_EXTENDED_PART_LOWER,
  );

  if (!desiredXml) {
    return existing === null;
  }

  const baselineInfo = existing
    ? parseCommentsExtended(
        await existing
          .bytes()
          .then((bytes) => decodeText(bytes, { ignoreBOM: true })),
      )
    : new Map<string, CommentExtendedInfo>();
  if (
    commentsExtendedInfoEqual(parseCommentsExtended(desiredXml), baselineInfo)
  ) {
    return true;
  }

  const path = existing?.path ?? COMMENTS_EXTENDED_PART;
  updates.set(path, desiredXml);
  return registerCommentPart(
    { kind: "commentsExtended", path },
    { zip, updates },
  );
}

/**
 * Add the content type and the document's relationship for a comment part if
 * absent, composing over any pending `updates`. Returns `false` when a packaging
 * file needed to wire the part is missing (the caller then bails to full repack
 * rather than write a part nothing references).
 */
async function registerCommentPart(
  part: CommentPart,
  { zip, updates }: { zip: ZipArchive; updates: Map<string, string> },
): Promise<boolean> {
  const ctPath = "[Content_Types].xml";
  const ctXml =
    updates.get(ctPath) ??
    (await zip
      .entry(ctPath)
      ?.bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true })));
  if (ctXml === undefined) {
    return false;
  }
  const nextCt = withCommentPartContentType(ctXml, part);
  if (nextCt !== ctXml) {
    updates.set(ctPath, nextCt);
  }

  const relsXml =
    updates.get(COMMENTS_RELS_PART) ??
    (await readRelsOrStub(zip, COMMENTS_RELS_PART));
  const nextRels = withCommentPartRelationship(relsXml, part);
  if (nextRels !== relsXml) {
    updates.set(COMMENTS_RELS_PART, nextRels);
  }
  return true;
}

/**
 * Splice edited numbering definitions into word/numbering.xml when the model's
 * numbering differs from the original part.
 *
 * Numbering definitions carry no `paraId`, so this is NOT keyed off
 * `changedParaIds` — it always runs (like the comments/header updates) and uses
 * a re-parse+re-serialize baseline to detect which `w:abstractNum` / `w:num`
 * definitions changed or were minted. The model omits parts of numbering.xml
 * (`w:nsid`/`w:tmpl`, custom formats, level sub-elements), so only the changed
 * definitions are spliced by id; every other definition stays byte-exact.
 *
 * Unchanged numbering leaves the original part untouched. Numbering the
 * splice cannot write (a package without a numbering part, or an edit it
 * cannot split) answers `false`: the paragraphs may reference those
 * definitions, so the caller falls back to a full repack rather than save a
 * package whose `w:numPr` names an instance it does not define.
 */
async function patchNumberingPart(
  zip: ZipArchive,
  doc: Document,
  updates: Map<string, string>,
): Promise<boolean> {
  const numbering = doc.package.numbering;
  if (
    !numbering ||
    (numbering.abstractNums.length === 0 && numbering.nums.length === 0)
  ) {
    return true;
  }

  const conventionalLowerPath = "word/numbering.xml";
  let file = zip.entry(conventionalLowerPath);
  if (!file) {
    for (const [path, entry] of zip
      .entries()
      .map((archiveEntry) => [archiveEntry.path, archiveEntry] as const)) {
      if (path.toLowerCase() === conventionalLowerPath) {
        file = entry;
        break;
      }
    }
  }
  if (!file) {
    return false;
  }

  const originalXml = await file
    .bytes()
    .then((bytes) => decodeText(bytes, { ignoreBOM: true }));
  const baselineXml = serializeNumberingXml(
    parseNumbering(originalXml).definitions,
  );
  const currentXml = serializeNumberingXml(numbering);
  if (currentXml === baselineXml) {
    return true;
  }
  const patched = patchNumberingDefinitions({
    originalXml,
    baselineXml,
    currentXml,
  });
  if (patched === null) {
    return false;
  }
  if (patched !== originalXml) {
    updates.set(file.path, patched);
  }
  return true;
}

export type SelectiveSaveOptions = SaveDiagnosticOptions &
  DocumentBodyAuthorityOptions & {
    /** Changed paragraph IDs to selectively patch */
    changedParaIds: Set<string>;
    /** Whether paragraph membership, order, or block structure changed. */
    structuralChange: boolean;
    /** Whether any changes affected paragraphs without paraId */
    hasUntrackedChanges: boolean;
    /**
     * Maximum allowed `originalBuffer.byteLength` for the selective path. Above
     * this size the function returns null and the caller falls back to full
     * repack. Defaults to {@link DEFAULT_SELECTIVE_SAVE_MAX_BYTES}.
     */
    maxBytes?: number;
  };

/**
 * Attempt a selective save — patch only changed paragraphs in document.xml.
 * Also updates comments, headers/footers, and core properties so that
 * all document parts stay in sync even when only paragraphs are patched.
 *
 * Returns the saved ArrayBuffer, or null if selective save is not possible
 * (caller should fall back to full repack).
 */
/**
 * Queue the filtered `word/settings.xml` and `word/_rels/settings.xml.rels`
 * when the source package carries an attached-template reference. Shares
 * `withoutAttachedTemplate` with the full-repack path so both saves emit the
 * same package for the same source.
 */
const queueSettingsUpdates = async (
  zip: ZipArchive,
  updates: Map<string, string>,
): Promise<void> => {
  const settingsFile = zip.entry("word/settings.xml");
  if (!settingsFile) {
    return;
  }
  const relsFile = zip.entry("word/_rels/settings.xml.rels");
  const filtered = withoutAttachedTemplate(
    await settingsFile
      .bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true })),
    await relsFile
      ?.bytes()
      .then((bytes) => decodeText(bytes, { ignoreBOM: true })),
  );

  if (filtered.settingsXml !== undefined) {
    updates.set("word/settings.xml", filtered.settingsXml);
  }
  if (filtered.relsXml !== undefined) {
    updates.set("word/_rels/settings.xml.rels", filtered.relsXml);
  }
};

export async function attemptSelectiveSave(
  doc: Document,
  originalBuffer: ArrayBuffer,
  options: SelectiveSaveOptions,
): Promise<ArrayBuffer | null> {
  const { onDiagnostic, onSelectiveDecline, ...writeOptions } = options;
  const diagnostics: SaveDiagnostic[] = [];
  const result = await writeChangedParts({
    doc,
    originalBuffer,
    options: writeOptions,
    collectDiagnostic: (diagnostic) => diagnostics.push(diagnostic),
  });
  recordSelectiveSaveAttempt(
    result.type === "written"
      ? { written: true, structural: options.structuralChange }
      : {
          written: false,
          structural: options.structuralChange,
          decline: result.decline,
        },
  );
  // A host callback is outside package fallback handling: its exception must
  // propagate rather than turn into a packageError and trigger another write.
  for (const diagnostic of diagnostics) onDiagnostic?.(diagnostic);
  switch (result.type) {
    case "written":
      return result.buffer;
    case "declined":
      onSelectiveDecline?.(result.decline);
      return null;
    default: {
      const unreachable: never = result;
      return unreachable;
    }
  }
}

type SelectiveWriteResult =
  | { type: "written"; buffer: ArrayBuffer }
  | { type: "declined"; decline: SelectiveSaveDecline };

type WriteChangedPartsOptions = {
  doc: Document;
  originalBuffer: ArrayBuffer;
  options: Omit<SelectiveSaveOptions, keyof SaveDiagnosticOptions>;
  collectDiagnostic: NonNullable<SaveDiagnosticOptions["onDiagnostic"]>;
};

async function writeChangedParts({
  doc,
  originalBuffer,
  options,
  collectDiagnostic,
}: WriteChangedPartsOptions): Promise<SelectiveWriteResult> {
  const decline = (details: SelectiveSaveDecline): SelectiveWriteResult => ({
    type: "declined",
    decline: details,
  });
  doc = withoutExhaustedComments(doc);
  const { changedParaIds, structuralChange, hasUntrackedChanges } = options;
  const maxBytes = options.maxBytes ?? DEFAULT_SELECTIVE_SAVE_MAX_BYTES;

  // Unresolved paragraph identities cannot be anchored in the source package.
  if (hasUntrackedChanges) {
    return decline({ scope: "package", reason: "untrackedChanges" });
  }
  // Refuse very large inputs: the ZipArchive overhead on top of the original buffer
  // dominates memory cost, and full repack is the safer path at that scale.
  if (originalBuffer.byteLength > maxBytes) {
    return decline({ scope: "package", reason: "tooLarge" });
  }
  // Check for new images/hyperlinks that need relationship management; a
  // header, footer, or note part mints them into its own rels, which only the
  // full repack path writes.
  const content = doc.package.document.content;
  if (hasUnmaterializedInlineResources(content)) {
    return decline({
      scope: "part",
      part: "word/document.xml",
      reason: "unmaterializedBodyResource",
    });
  }
  for (const { kind, parts, relationshipType } of [
    {
      kind: "header",
      parts: doc.package.headers,
      relationshipType: RELATIONSHIP_TYPES.header,
    },
    {
      kind: "footer",
      parts: doc.package.footers,
      relationshipType: RELATIONSHIP_TYPES.footer,
    },
  ] as const) {
    for (const [rId, part] of parts ?? []) {
      if (!hasUnmaterializedInlineResources(part.content)) continue;
      const relationship = doc.package.relationships?.get(rId);
      if (
        relationship?.type === relationshipType &&
        relationship.targetMode !== "External" &&
        relationship.target.length > 0
      )
        return decline({
          scope: "part",
          part: resolveRelativePath(
            "word/_rels/document.xml.rels",
            relationship.target,
          ),
          reason: "unmaterializedStoryResource",
        });
      return decline({
        scope: "story",
        story: { kind, rId },
        reason: "unmaterializedStoryResource",
      });
    }
  }
  for (const { notes, part } of [
    { notes: doc.package.footnotes, part: "word/footnotes.xml" },
    { notes: doc.package.endnotes, part: "word/endnotes.xml" },
    { notes: doc.package.document.comments, part: "word/comments.xml" },
  ]) {
    if (notes?.some((note) => hasUnmaterializedInlineResources(note.content)))
      return decline({
        scope: "part",
        part,
        reason: "unmaterializedStoryResource",
      });
  }
  // A header/footer created in memory needs a new part + relationship +
  // [Content_Types] Override, which only the full repack path writes.
  if (hasUnmaterializedHeaderFooter(doc)) {
    return decline({ scope: "package", reason: "unmaterializedHeaderFooter" });
  }
  // A picture watermark spanning multiple headers needs per-header image
  // relationship rebinding, which only the full repack path performs.
  if (hasModelDrivenPictureWatermark(doc)) {
    return decline({ scope: "package", reason: "pictureWatermark" });
  }
  // Orphan comment markers can live in paragraphs outside `changedParaIds`,
  // or in note parts the splice never re-reads, so a cleanup here would not
  // ship through the selective overlay. Hand off to the full repack, which
  // sanitizes and re-serializes every part.
  if (withoutOrphanCommentRanges(doc) !== doc) {
    return decline({ scope: "package", reason: "orphanCommentRanges" });
  }
  // A reply with no anchor of its own must get its parent's commentRange
  // markers, which means editing the parent's paragraph — not necessarily one of
  // `changedParaIds`. The full repack owns that synthesis, so hand off to it.
  if (hasUnsynthesizedReplyRanges(doc)) {
    return decline({ scope: "package", reason: "unsynthesizedReplyRanges" });
  }
  if (!validateFolioDocumentModel(doc).valid) {
    return decline({ scope: "package", reason: "invalidModel" });
  }

  const comments = doc.package.document.comments ?? [];
  const hasComments = comments.length > 0;
  const ownsCommentsPart = hasOwnedCommentsPart(doc);
  // One plan, both parts: the order they are written in and the paraId each
  // comment is threaded by are decided once, keyed by `w:id`. Planned here
  // rather than beside `word/comments.xml` because `commentsExtended.xml` is
  // patched on its own path and has to see the same decisions.
  const commentPlan = planCommentParts(comments);

  try {
    const zip = await readPackageForSave(originalBuffer);
    if (await hasUnmaterializedHyperlinkBindings(doc, zip))
      return decline({ scope: "package", reason: "unmaterializedHyperlink" });

    // The selective path overlays a handful of parts on top of the ORIGINAL
    // zip and re-emits everything else verbatim, which is what the document's
    // own content deserves. An entry whose PATH would escape the package is
    // the one thing it cannot re-emit: the full repack drops such an entry and
    // reconciles the references to it, so bail there. Both paths read one
    // predicate, so neither can drift into passing what the other blocks.
    for (const path of zip.paths()) {
      if (isUnsafePackagePath(path)) {
        return decline({ scope: "package", reason: "unsafePackagePath" });
      }
    }

    // Callers may retain the pre-import bytes while the parser repairs numeric
    // identities in doc.originalBuffer. Normalize that supplied baseline before
    // splicing so untouched parts and serialized edits use the same id spaces.
    if (originalBuffer !== doc.originalBuffer) {
      const sourceParts = new Map<string, string>();
      for (const [path, file] of zip
        .entries()
        .map((archiveEntry) => [archiveEntry.path, archiveEntry] as const)) {
        const lowerPath = path.toLowerCase();
        if (!lowerPath.startsWith("word/") || !lowerPath.endsWith(".xml"))
          continue;
        // oxlint-disable-next-line no-await-in-loop -- reserve the complete baseline id spaces before remapping
        sourceParts.set(
          path,
          await file
            .bytes()
            .then((bytes) => decodeText(bytes, { ignoreBOM: true })),
        );
      }
      for (const [path, xml] of normalizeImportedNumericIds(sourceParts)) {
        if (xml !== sourceParts.get(path)) zip.set(path, xml);
      }
    }

    await publishCopiedPackageParts({
      document: doc,
      zip,
      compressionLevel: 6,
    });
    if (options.bodyAuthority === "canonical") {
      // The patched parts keep the model's picture ids, so a picture its part
      // must rebind goes through the full repack.
      const rebinding = await publishCanonicalImageResources({
        document: doc,
        zip,
        compressionLevel: 6,
        rebind: false,
      });
      const part = rebinding.at(0);
      if (part !== undefined)
        return decline({
          scope: "part",
          part,
          reason: "unmaterializedStoryResource",
        });
    }

    const updates = new Map<string, string>();

    // Patch document.xml and the note parts (footnotes.xml / endnotes.xml). A
    // changed paraId lives in exactly one part, so partition against the body's
    // own paraIds: body ids patch document.xml, the rest are routed to the note
    // parts. A plain body edit has no note candidates, so the note parts are
    // never read or rewritten and stay verbatim.
    if (changedParaIds.size > 0 || structuralChange) {
      const docXmlFile = zip.entry("word/document.xml");
      if (!docXmlFile) {
        return decline({
          scope: "part",
          part: "word/document.xml",
          reason: "missingDocumentPart",
        });
      }
      const originalDocXml = await docXmlFile
        .bytes()
        .then((bytes) => decodeText(bytes, { ignoreBOM: true }));
      // The body's id space is the model's own serialization, not the source
      // part. A producer that writes no `w14:paraId` (LibreOffice, Google Docs,
      // python-docx, docx4j) makes every changed id look like a note paragraph
      // when the source part is asked, and the save bails to a full repack on
      // every edit. What a changed id names is a body paragraph exactly when
      // the body serializes it.
      const fragmentValidation =
        structuralChange && options.bodyAuthority === "canonical"
          ? createReplayFragmentValidation()
          : undefined;
      const serializedDocument = serializeDocumentPart(
        doc,
        readRootNamespaceBindings(originalDocXml),
        {
          xml: originalDocXml,
          bodyAuthority: options.bodyAuthority,
          onDiagnostic: collectDiagnostic,
          fragmentValidation,
          structuralReplay: structuralChange ? "empty-source" : undefined,
        },
      );
      const serializedDocXml = serializedDocument.xml;
      const bodyParaIds = collectParaIds(serializedDocXml);
      const originalBodyParaIds = structuralChange
        ? collectParaIds(originalDocXml)
        : undefined;

      // Adding numbering definitions requires packaging and relationship work.
      // Keep that outside the structural paragraph splice contract.
      if (structuralChange && doc.package.numbering) {
        const numberingFile = findZipEntryCaseInsensitive(
          zip,
          "word/numbering.xml",
        );
        const baselineNumbering = numberingFile
          ? serializeNumberingXml(
              parseNumbering(
                await numberingFile
                  .bytes()
                  .then((bytes) => decodeText(bytes, { ignoreBOM: true })),
              ).definitions,
            )
          : "";
        const added = collectAddedNumberingDefs(
          baselineNumbering,
          serializeNumberingXml(doc.package.numbering),
        );
        if (added.abstractNums.size > 0 || added.nums.size > 0)
          return decline({
            scope: "part",
            part: "word/numbering.xml",
            reason: "addedNumbering",
          });
      }

      // Header and footer parts are written whole below, so a changed
      // paragraph of one needs no splice.
      const headerFooterParaIds = new Set<string>();
      visitDocxParagraphs(
        {
          documentBody: { content: [] },
          headers: doc.package.headers,
          footers: doc.package.footers,
        },
        ({ paraId }) => {
          if (paraId !== undefined) headerFooterParaIds.add(paraId);
        },
      );
      const bodyChangedIds = new Set<string>();
      const noteCandidateIds = new Set<string>();
      for (const id of changedParaIds) {
        if (bodyParaIds.has(id) || originalBodyParaIds?.has(id)) {
          bodyChangedIds.add(id);
        } else if (!headerFooterParaIds.has(id)) {
          noteCandidateIds.add(id);
        }
      }

      if (noteCandidateIds.size > 0) {
        // A structural change may have changed a note's tables or rows, which
        // a paragraph splice cannot carry.
        const unrouted = await patchNoteParts({
          zip,
          doc,
          candidateIds: noteCandidateIds,
          updates,
          splice: structuralChange ? "notes" : "paragraphs",
        });
        // A splice failure, or a changed id that is neither a body nor a note
        // paragraph, falls back to full repack — matching the prior safety when
        // buildPatchedDocumentXml met a paraId it could not resolve.
        if (unrouted === null || unrouted.size > 0) {
          return decline({ scope: "package", reason: "unroutedParagraphs" });
        }
      }

      if (bodyChangedIds.size > 0 || structuralChange) {
        let patchedDocXml: string | null;
        if (structuralChange) {
          const structural =
            serializedDocument.structuralPatch ??
            buildStructuralDocumentPatch({
              originalXml: originalDocXml,
              serializedXml: serializedDocXml,
              changedIds: bodyChangedIds,
              fragmentValidation,
            });
          if (structural.type === "declined")
            return decline({
              scope: "part",
              part: "word/document.xml",
              reason: structural.reason,
            });
          patchedDocXml = structural.xml;
        } else {
          patchedDocXml = buildPatchedDocumentXml(
            originalDocXml,
            serializedDocument,
            bodyChangedIds,
          );
        }
        if (!patchedDocXml) {
          return decline({
            scope: "part",
            part: "word/document.xml",
            reason: "paragraphPatch",
          });
        }
        updates.set("word/document.xml", patchedDocXml);
      }
    }

    // Overwrite `word/comments.xml` whenever the source already had one,
    // even if the editor now has zero comments — otherwise the stale
    // entries linger in the saved file (the rezip baseline copies the
    // previous part as-is) and round-trip back as phantom threads.
    const sourceCommentsFile = findZipEntryCaseInsensitive(
      zip,
      "word/comments.xml",
    );
    const commentsPartPath = sourceCommentsFile?.path ?? "word/comments.xml";
    const sourceCommentsXml = sourceCommentsFile
      ? await sourceCommentsFile
          .bytes()
          .then((bytes) => decodeText(bytes, { ignoreBOM: true }))
      : undefined;
    const commentsUnchanged =
      sourceCommentsXml !== undefined &&
      canReplayCommentsPart(doc, sourceCommentsXml);
    if (
      !commentsUnchanged &&
      (hasComments || ownsCommentsPart || sourceCommentsFile)
    ) {
      const commentsXml = serializeComments(
        commentPlan,
        sourceCommentsXml === undefined
          ? undefined
          : readRootNamespaceBindings(sourceCommentsXml),
      );
      if (commentsXml !== sourceCommentsXml) {
        updates.set(commentsPartPath, commentsXml);
      }
    }
    if (
      (hasComments || ownsCommentsPart) &&
      !(await registerCommentPart(
        { kind: "comments", path: commentsPartPath },
        { zip, updates },
      ))
    ) {
      return decline({ scope: "package", reason: "packageError" });
    }

    // Reply threading / resolved state lives in commentsExtended.xml. Rewrite it
    // only when the model's threading differs from what the file already
    // encodes, so an unrelated body edit leaves the part byte-exact. Bail to
    // full repack when the part cannot be reconciled safely (e.g. a removal).
    if (
      !commentsUnchanged &&
      !(await patchCommentsExtended(zip, commentPlan, updates))
    ) {
      return decline({
        scope: "part",
        part: COMMENTS_EXTENDED_PART,
        reason: "commentsExtended",
      });
    }

    // Splice edited numbering definitions into word/numbering.xml. Numbering
    // carries no paraId, so this always runs and self-detects changes (like the
    // comments/header updates above); a no-op when numbering is unchanged.
    if (!(await patchNumberingPart(zip, doc, updates))) {
      return decline({
        scope: "part",
        part: "word/numbering.xml",
        reason: "numberingPart",
      });
    }

    // Package resource operations may add or replace styles without touching
    // any body block. Share the full writer's plan, so both write the same part.
    const styles = await planStyles(doc, zip, options.bodyAuthority);
    switch (styles.type) {
      case "unchanged":
        break;
      case "patch":
        updates.set(styles.path, styles.xml);
        break;
      case "materialize":
        collectDiagnostic({
          type: "selectiveSaveRefused",
          part: "word/styles.xml",
        });
        return decline({
          scope: "part",
          reason: "styleMaterialization",
          part: "word/styles.xml",
        });
      default: {
        const exhaustive: never = styles;
        return exhaustive;
      }
    }

    // Serialize modified headers/footers
    for (const [path, xml] of await collectHeaderFooterUpdates(doc, {
      sourceZip: zip,
      onDiagnostic: collectDiagnostic,
    })) {
      updates.set(path, xml);
    }

    // Same settings filtering the full-repack path applies, so both saves emit
    // the same package for a source carrying an attached-template reference.
    await queueSettingsUpdates(zip, updates);

    // Update modification date in docProps/core.xml when readable and valid XML;
    // leave malformed or DTD-bearing core properties untouched as opaque bytes.
    const corePropsFile = zip.entry("docProps/core.xml");
    if (corePropsFile) {
      const read = await Result.tryPromise({
        try: async () => await corePropsFile.bytes(),
        catch: (cause) => cause,
      });
      if (Result.isOk(read)) {
        const corePropsXml = decodeText(read.value, { ignoreBOM: true });
        const preflight = Result.try({
          try: () =>
            assertXmlResourceLimits({
              xml: corePropsXml,
              partPath: "docProps/core.xml",
            }),
          catch: (cause) => cause,
        });
        if (Result.isOk(preflight)) {
          const updatedCoreProps = updateCoreProperties(corePropsXml, {
            updateModifiedDate: true,
          });
          if (updatedCoreProps !== corePropsXml) {
            updates.set("docProps/core.xml", updatedCoreProps);
          }
        } else if (!(
          preflight.error instanceof XmlResourceLimitError &&
          preflight.error.limit === "syntax"
        )) {
          throw preflight.error;
        }
      } else if (!(
        read.error instanceof ZipError && read.error.reason === "corrupt-entry"
      )) {
        throw read.error;
      }
    }

    // Selective patches splice Transitional serializer output under the source
    // part's root. A Strict root would give those elements and numeric values
    // the wrong vocabulary; the full repack owns conformance conversion.
    if (
      [...updates.keys()].some((path) => {
        const lowerPath = path.toLowerCase();
        return (
          lowerPath.startsWith("word/") &&
          (lowerPath.endsWith(".xml") || lowerPath.endsWith(".rels"))
        );
      })
    ) {
      const sourceDocumentXml = await findZipEntryCaseInsensitive(
        zip,
        "word/document.xml",
      )?.text();
      if (
        detectDocxConformanceClass(sourceDocumentXml ?? null) ===
        DOCX_CONFORMANCE_CLASSES.STRICT
      ) {
        return decline({
          scope: "part",
          part: "word/document.xml",
          reason: "strictConformance",
        });
      }
    }

    // Use the already-loaded zip to avoid a redundant decompression pass
    return { type: "written", buffer: await applyUpdatesToZip(zip, updates) };
  } catch {
    // Any error — fall back to full repack
    return decline({ scope: "package", reason: "packageError" });
  }
}
