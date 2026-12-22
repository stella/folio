/** Canonical snapshots own explicit section references; the PM projection does not. */

import { OOXML_NS } from "@stll/docx-core/xml/namespaces";

import { withTrackedSectionEndpointRemoval } from "../internal/sectionEndpointResolution";
import type { RemovedSectionReference } from "../internal/sectionEndpointResolution";
import { withSectionReferenceResolution } from "../internal/sectionReferenceResolution";
import type { Document } from "../types/document";
import { encodeUtf8 } from "../utils/textEncoding";
import {
  type DocumentSectionFacts,
  type HeaderFooterReference,
  readDocumentSectionFacts,
} from "./documentSectionFacts";
import { readPackageForSave } from "./mainDocumentPart";
import { parseDocx } from "./parser";
import {
  assertSectionCarriersMatchModel,
  originalDocumentPart,
  sectionCarrierParagraphs,
} from "./rezip";
import { serializeDocument } from "./serializer/documentSerializer";
import { serializeSectionProperties } from "./serializer/sectionPropertiesSerializer";

const referenceKey = ({ element, type, rId }: HeaderFooterReference): string =>
  `${element}:${type}:${rId}`;

const xmlFingerprint = async (xml: string): Promise<string> => {
  const digest = await crypto.subtle.digest("SHA-256", encodeUtf8(xml));
  let fingerprint = "";
  for (const byte of new Uint8Array(digest))
    fingerprint += byte.toString(16).padStart(2, "0");
  return fingerprint;
};

type CanonicalStoryRepackOptions<T> = {
  document: Document;
  repack: () => Promise<T>;
};

type SectionComparison = {
  before: DocumentSectionFacts;
  after: DocumentSectionFacts;
};
const missingReferences = ({ before, after }: SectionComparison) => {
  const remaining = new Map<string, number>();
  for (const reference of after.headerFooterReferences) {
    const key = referenceKey(reference);
    remaining.set(key, (remaining.get(key) ?? 0) + 1);
  }
  const removedReferences: RemovedSectionReference[] = [];
  for (const reference of before.headerFooterReferences) {
    const key = referenceKey(reference);
    const count = remaining.get(key) ?? 0;
    if (count > 0) {
      remaining.set(key, count - 1);
      continue;
    }
    removedReferences.push({
      part: reference.element === "headerReference" ? "header" : "footer",
      type: reference.type,
      relationshipId: reference.rId,
    });
  }
  return removedReferences;
};

// Fragments can prove that no authorization is needed. Only the complete
// story can authorize a loss. The final check still reads the exported XML.
const keepsSections = (document: Document, before: DocumentSectionFacts) => {
  if (!before.sectionCount && !before.headerFooterReferences.length)
    return true;
  const sections = sectionCarrierParagraphs(document).map(
    (p) => p.sectionProperties,
  );
  sections.push(document.package.document.finalSectionProperties);
  const fragments: string[] = [];
  for (const section of sections) {
    if (!section) continue;
    if ((section.propertyChanges?.length ?? 0) > 0 || section.preserved)
      return false;
    const fragment = serializeSectionProperties(section);
    if (!fragment) return false;
    fragments.push(fragment);
  }
  if (fragments.length < before.sectionCount) return false;
  const after = readDocumentSectionFacts(
    `<w:document xmlns:w="${OOXML_NS.w}" xmlns:r="${OOXML_NS.r}">${fragments.join("")}</w:document>`,
  );
  return (
    after.sectionCount >= before.sectionCount &&
    missingReferences({ before, after }).length === 0
  );
};

/** Authorize exact canonical section removals and references missing from the committed snapshot. */
export const repackWithCanonicalStoryRemovals = async <T>({
  document,
  repack,
}: CanonicalStoryRepackOptions<T>): Promise<T> => {
  const originalBuffer = document.originalBuffer;
  if (!originalBuffer) return repack();
  const zip = await readPackageForSave(originalBuffer);
  const source = originalDocumentPart(
    originalBuffer,
    await zip.entry("word/document.xml")?.text(),
  );
  if (!source?.xml) return repack();
  const before = source.sectionFacts();
  if (keepsSections(document, before))
    return withSectionReferenceResolution({
      document,
      removedReferences: [],
      repack,
    });
  const serializedXml = serializeDocument(document);
  const after = readDocumentSectionFacts(serializedXml);
  const removedReferences = missingReferences({ before, after });
  return withSectionReferenceResolution({
    document,
    removedReferences,
    repack: async () => {
      if (after.sectionCount >= before.sectionCount) return repack();
      const baseline = await parseDocx(originalBuffer, { preloadFonts: false });
      const baselineXml = serializeDocument(baseline);
      const baselineFacts = readDocumentSectionFacts(baselineXml);
      if (baselineFacts.sectionCount !== before.sectionCount) return repack();
      assertSectionCarriersMatchModel({
        doc: baseline,
        serializedSectionCount: baselineFacts.sectionCount,
      });
      return withTrackedSectionEndpointRemoval({
        document,
        resolution: {
          type: "tracked-section-endpoint-removal",
          sourceParagraphEndpointCount: before.sectionCount,
          expectedParagraphEndpointCount: after.sectionCount,
          sourceEndpointFingerprint: await xmlFingerprint(baselineXml),
          expectedEndpointFingerprint: await xmlFingerprint(serializedXml),
          removedReferences,
        },
        repack,
      });
    },
  });
};
