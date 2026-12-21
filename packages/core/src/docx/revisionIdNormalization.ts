// PARSE-WARNING-EXEMPT: renumbers revision save ids, which carry no authored
// meaning and are regenerated on every save.

import { panic, TaggedError, type TaggedErrorClass } from "better-result";

import {
  rewriteStreamingXmlDecimalAttributes,
  scanStreamingXmlElements,
} from "@stll/docx-core/xml";
import {
  assertXmlResourceLimits,
  XmlResourceLimitError,
} from "@stll/docx-core/xml/limits";

import {
  parseParagraphMarkResolutionJoin,
  remintedDeferredCutEdits,
  revisionCutAttributes,
  type RevisionCutRecord,
} from "./reviewResolutionProvenance";
import { spliceXml, type XmlSplice } from "./selectiveXmlPatch";
import {
  findAttributeByNamespaceUri,
  getLocalName,
  getNamespaceUri,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";

const RevisionIdCollisionErrorBase: TaggedErrorClass<"RevisionIdCollisionError"> =
  TaggedError("RevisionIdCollisionError");

/**
 * Two revision elements in one package claimed the same `w:id`.
 *
 * `w:id` on a revision element is unique across the package, so a collision is
 * a package a consumer may reject rather than a cosmetic detail. The
 * normalization below hands every id it emits to one choke point, which throws
 * this rather than letting the duplicate reach the ZIP.
 */
export class RevisionIdCollisionError extends RevisionIdCollisionErrorBase<{
  message: string;
  revisionId: number;
  part: string;
}> {}

export const REVISION_ELEMENT_NAMES: Set<string> = new Set([
  "cellDel",
  "cellIns",
  "cellMerge",
  "del",
  "ins",
  "moveFrom",
  "moveTo",
  "numberingChange",
  "pPrChange",
  "rPrChange",
  "sectPrChange",
  "tblGridChange",
  "tblPrChange",
  "tblPrExChange",
  "tcPrChange",
  "trPrChange",
]);

const REVISION_ELEMENT_CANDIDATE = new RegExp(
  `<(?:[^\\s<>/:]+:)?(?:${[...REVISION_ELEMENT_NAMES].join("|")})(?:[\\s/>])`,
  "u",
);

/**
 * The rest of the annotation id space.
 *
 * A comment, a bookmark, a protected range and a tracked change all draw their
 * `w:id` from one space: Word allocates from a single counter, which is why a
 * package carrying several kinds almost never repeats a value across them. So
 * an id this pass mints must avoid these as well, or a renumbered `w:ins`
 * lands on a live comment.
 *
 * They are only ever reserved, never claimed. A comment id legitimately
 * appears four times (`w:comment`, both range markers and the reference) and a
 * bookmark id twice, so feeding them to the uniqueness machinery would reject
 * a package Word wrote. Their pairing is also why they are not revision
 * elements: renumbering one end of a range would unpair it.
 */
export const ANNOTATION_ELEMENT_NAMES: ReadonlySet<string> = new Set([
  "bookmarkEnd",
  "bookmarkStart",
  "comment",
  "commentRangeEnd",
  "commentRangeStart",
  "commentReference",
  "customXmlDelRangeEnd",
  "customXmlDelRangeStart",
  "customXmlInsRangeEnd",
  "customXmlInsRangeStart",
  "customXmlMoveFromRangeEnd",
  "customXmlMoveFromRangeStart",
  "customXmlMoveToRangeEnd",
  "customXmlMoveToRangeStart",
  "moveFromRangeEnd",
  "moveFromRangeStart",
  "moveToRangeEnd",
  "moveToRangeStart",
  "permEnd",
  "permStart",
]);

/**
 * The annotations that record a tracked change: the start of a custom XML
 * range a change marks (ECMA-376 Part 1, §17.13.5.4 to §17.13.5.7). Their
 * id is an annotation id, never a revision id.
 */
export const CHANGE_RANGE_START_NAMES: ReadonlySet<string> = new Set([
  "customXmlInsRangeStart",
  "customXmlDelRangeStart",
  "customXmlMoveFromRangeStart",
  "customXmlMoveToRangeStart",
]);

const ANNOTATION_ELEMENT_CANDIDATE = new RegExp(
  `<(?:[^\\s<>/:]+:)?(?:${[...ANNOTATION_ELEMENT_NAMES].join("|")})(?:[\\s/>])`,
  "u",
);

const ID_KINDS = { revision: "revision", annotation: "annotation" } as const;

type IdKind = (typeof ID_KINDS)[keyof typeof ID_KINDS];

/** One lookup for both halves of the space, so an element is classified once. */
const ID_KIND_BY_ELEMENT_NAME: ReadonlyMap<string, IdKind> = new Map([
  ...[...REVISION_ELEMENT_NAMES].map((name): [string, IdKind] => [
    name,
    ID_KINDS.revision,
  ]),
  ...[...ANNOTATION_ELEMENT_NAMES].map((name): [string, IdKind] => [
    name,
    ID_KINDS.annotation,
  ]),
]);

type IdentifiedElement = { kind: IdKind; name: string; id: number };

/**
 * An element's `w:id` and which half of the annotation space it belongs to.
 *
 * One classifier rather than two, because it runs on every element of every
 * scanned part: resolving the namespace and the local name twice to ask two
 * questions measured 18% on a 17.6 MiB package.
 *
 * `w:permStart` types its id as a string, so a protected range named
 * `everyone` yields nothing. That is correct: a value the allocator can never
 * mint is not one it has to avoid.
 */
const identifiedElement = (element: XmlElement): IdentifiedElement | null => {
  if (
    !element.name ||
    !WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(element) ?? "")
  ) {
    return null;
  }
  const localName = getLocalName(element.name);
  const kind = ID_KIND_BY_ELEMENT_NAME.get(localName);
  if (kind === undefined) {
    return null;
  }
  const attribute = findAttributeByNamespaceUri(
    element,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "id",
  );
  if (!attribute) {
    return null;
  }
  const id = Number(attribute.value);
  return Number.isSafeInteger(id) && id >= 0
    ? { kind, name: attribute.name, id }
    : null;
};

const revisionAttribute = (element: XmlElement): IdentifiedElement | null => {
  const identified = identifiedElement(element);
  return identified?.kind === ID_KINDS.revision ? identified : null;
};

/**
 * Keep physical tracked-change element ids unique across a package.
 *
 * Live editor marks and operation receipts keep their logical revision IDs.
 * Saving assigns fresh IDs only where one logical change was split into
 * multiple physical OOXML wrappers; reopening therefore exposes the physical
 * wrapper IDs that the file format requires.
 */
export const normalizeRevisionIdsInXmlParts = (
  parts: ReadonlyMap<string, string>,
): Map<string, string> => {
  const candidates = [...parts].filter(([, xml]) =>
    REVISION_ELEMENT_CANDIDATE.test(xml),
  );
  const occurrencesByPath = new Map<string, number[]>();
  // Keep a paragraph mark's id if a split also wrote it on an inline
  // wrapper. Folio review provenance refers to the mark, even when its
  // physical element comes after another occurrence of the same id.
  const paragraphMarks = new Map<number, { path: string; ordinal: number }>();
  const takenOverMarks = new Set<number>();
  const reserved = new Set<number>();
  for (const [path, xml] of candidates) {
    assertXmlResourceLimits({ xml, partPath: path });
    const ids: number[] = [];
    // One walk collects both: the revision ids this pass owns, and the rest of
    // the annotation space it must not mint into.
    const paragraphMarkProperties = new WeakSet<XmlElement>();
    const scanned = scanStreamingXmlElements(xml, ({ element, parent }) => {
      if (
        parent?.name !== undefined &&
        element.name !== undefined &&
        getLocalName(parent.name) === "pPr" &&
        getLocalName(element.name) === "rPr" &&
        WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(parent) ?? "") &&
        WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(element) ?? "")
      )
        paragraphMarkProperties.add(element);
      const identified = identifiedElement(element);
      if (identified === null) {
        return null;
      }
      if (identified.kind === ID_KINDS.revision) {
        if (parent !== undefined && paragraphMarkProperties.has(parent)) {
          if (!paragraphMarks.has(identified.id)) {
            paragraphMarks.set(identified.id, { path, ordinal: ids.length });
          }
          const { takenOverMark } = parseParagraphMarkResolutionJoin(element);
          if (takenOverMark !== undefined) takenOverMarks.add(takenOverMark);
        }
        ids.push(identified.id);
      }
      reserved.add(identified.id);
      return null;
    });
    if (scanned.status === "unsupported") {
      throw new XmlResourceLimitError({
        message: `Revision-id normalization could not safely scan ${path}`,
        limit: "syntax",
        observed: 0,
        allowed: 0,
      });
    }
    occurrencesByPath.set(path, ids);
  }

  const repeatedPaths = new Set<string>();
  const firstSeen = new Set<number>();
  const repeated = new Set<number>();
  for (const [path, ids] of occurrencesByPath) {
    for (const id of ids) {
      if (firstSeen.has(id)) {
        repeatedPaths.add(path);
        repeated.add(id);
      } else {
        firstSeen.add(id);
      }
    }
  }

  const hasPreferredDuplicate = (ids: readonly number[]) =>
    ids.some(
      (id) =>
        repeated.has(id) && takenOverMarks.has(id) && paragraphMarks.has(id),
    );

  // The parts with no revision element carry annotation ids too, and
  // `word/comments.xml` is the obvious one. Walking them is a second pass over
  // the package, so it is paid only when an id is actually going to be minted:
  // with no repeated revision id every part takes the fast path below and
  // nothing is allocated.
  if (repeatedPaths.size > 0) {
    for (const [path, xml] of parts) {
      if (
        occurrencesByPath.has(path) ||
        !ANNOTATION_ELEMENT_CANDIDATE.test(xml)
      ) {
        continue;
      }
      assertXmlResourceLimits({ xml, partPath: path });
      const scanned = rewriteStreamingXmlDecimalAttributes(xml, (element) => {
        const identified = identifiedElement(element);
        if (identified !== null) {
          reserved.add(identified.id);
        }
        return null;
      });
      if (scanned.status === "unsupported") {
        throw new XmlResourceLimitError({
          message: `Revision-id normalization could not safely scan ${path}`,
          limit: "syntax",
          observed: 0,
          allowed: 0,
        });
      }
    }
  }

  let nextId = 0;
  const allocate = (): number => {
    while (reserved.has(nextId)) {
      nextId += 1;
    }
    const allocated = nextId;
    reserved.add(allocated);
    nextId += 1;
    return allocated;
  };

  const seen = new Set<number>();
  const normalized = new Map(parts);
  for (const [path, xml] of candidates) {
    const ids = occurrencesByPath.get(path);
    if (!ids) {
      continue;
    }
    // Every id this pass lets stand or mints goes through `claim`, so a shape
    // the branches below did not anticipate surfaces as a typed error instead
    // of a package carrying two revisions under one id.
    const claim = (id: number): void => {
      if (seen.has(id)) {
        throw new RevisionIdCollisionError({
          message: `Revision id ${String(id)} is claimed twice in ${path}`,
          revisionId: id,
          part: path,
        });
      }
      seen.add(id);
    };
    if (
      !repeatedPaths.has(path) &&
      !hasPreferredDuplicate(ids) &&
      ids.every((id) => !seen.has(id))
    ) {
      for (const id of ids) {
        claim(id);
      }
      continue;
    }
    let ordinal = 0;
    const edits: XmlSplice[] = [];
    const revisions: RevisionCutRecord[] = [];
    const scanned = scanStreamingXmlElements(
      xml,
      ({ element, attributeValueSpans }) => {
        const attribute = revisionAttribute(element);
        if (attribute === null) return;
        const preferred = takenOverMarks.has(attribute.id)
          ? paragraphMarks.get(attribute.id)
          : undefined;
        const at = ordinal;
        ordinal += 1;
        const keepsId =
          !seen.has(attribute.id) &&
          (preferred === undefined ||
            (preferred.path === path && preferred.ordinal === at));
        const revisionId = keepsId ? attribute.id : allocate();
        claim(revisionId);
        if (!keepsId) {
          const span =
            attributeValueSpans.get(attribute.name) ??
            panic("A scanned revision id has its source attribute span.");
          edits.push({ ...span, newXml: String(revisionId) });
        }
        const cuts = revisionCutAttributes(element, attributeValueSpans);
        if (cuts.length > 0)
          revisions.push({ cuts, previousId: attribute.id, revisionId });
      },
    );
    const rewritten =
      scanned.status === "scanned"
        ? spliceXml(xml, [...edits, ...remintedDeferredCutEdits(revisions)])
        : null;
    if (rewritten === null) {
      throw new XmlResourceLimitError({
        message: `Revision-id normalization could not safely rewrite ${path}`,
        limit: "syntax",
        observed: 0,
        allowed: 0,
      });
    }
    normalized.set(path, rewritten);
  }
  return normalized;
};
