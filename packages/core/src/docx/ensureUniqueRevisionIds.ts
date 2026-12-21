/**
 * Headless revision `w:id` normalization for a `.docx` buffer.
 *
 * Each tracked change (`w:ins`, `w:del`, a property change, a table cell
 * change) carries a `w:id`, and the package model holds every revision by it.
 * A package can repeat one: a producer that numbered per part, copied a
 * change, or wrote one id across the records of one edit. Each record is
 * still a change of its own. The first record in
 * document order keeps its id; each later record carrying it gets an id the
 * package does not use. Every record is kept, and so is everything else in
 * the part. Range markers (bookmarks, comments, move and custom XML ranges)
 * pair their start and end by id and are left alone.
 *
 * Alternate content (`mc:Fallback`) restates the records of its `mc:Choice`
 * under the same ids for older readers, and the parser reads one of the two,
 * so a fallback's ids are reserved but never counted as a repeat.
 */

import type { SourceIdCensus } from "@stll/docx-core/ops";
import { scanStreamingXmlElements } from "@stll/docx-core/xml";
import { readDocxZip } from "@stll/docx-core/zip";

import {
  remintedDeferredCutEdits,
  revisionCutAttributes,
  type RevisionCutRecord,
} from "./reviewResolutionProvenance";
import {
  ANNOTATION_ELEMENT_NAMES,
  CHANGE_RANGE_START_NAMES,
} from "./revisionIdNormalization";
import { spliceXml } from "./selectiveXmlPatch";
import {
  getLocalName,
  getNamespaceUri,
  resolveAttributeNamespaceUri,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";

const MC_NAMESPACE_URI =
  "http://schemas.openxmlformats.org/markup-compatibility/2006";
const DIGITAL_SIGNATURE_PART_PREFIX = "_xmlsignatures/";
/**
 * The parts the loader can read records from: the body, headers, footers,
 * notes and comments wherever their relationships place them under `word/`,
 * and the styles and numbering their property changes live in.
 */
const STORY_PART_PATTERN = /^word\/.+\.xml$/iu;

/** The elements that are revision records, each with an id of its own. */
const REVISION_RECORDS: ReadonlySet<string> = new Set([
  "ins",
  "del",
  "moveFrom",
  "moveTo",
  "rPrChange",
  "pPrChange",
  "sectPrChange",
  "tblPrChange",
  "tblPrExChange",
  "tblGridChange",
  "trPrChange",
  "tcPrChange",
  "cellIns",
  "cellDel",
  "cellMerge",
  "numberingChange",
]);

type RevisionId = {
  /** The `w:id` attribute value's span in the part. */
  start: number;
  end: number;
  value: number;
  inFallback: boolean;
  cuts: RevisionCutRecord["cuts"];
};

type PartIds = {
  revisions: RevisionId[];
  /** The ids of its annotations, kept apart from `revisions`. */
  annotations: number[];
  /** The annotation ids of its custom XML range starts. */
  rangeStarts: number[];
};

/** Every revision record id and annotation id a part carries, in document order. */
const idsIn = (xml: string): PartIds | undefined => {
  const out: RevisionId[] = [];
  const annotations: number[] = [];
  const rangeStarts: number[] = [];
  const fallbacks = new WeakSet<XmlElement>();
  const scanned = scanStreamingXmlElements(
    xml,
    ({ element, attributeValueSpans, parent }) => {
      const localName = getLocalName(element.name ?? "");
      const inFallback =
        (parent !== undefined && fallbacks.has(parent)) ||
        (localName === "Fallback" &&
          getNamespaceUri(element) === MC_NAMESPACE_URI);
      if (inFallback) fallbacks.add(element);
      const isAnnotation = ANNOTATION_ELEMENT_NAMES.has(localName);
      if (
        (!REVISION_RECORDS.has(localName) && !isAnnotation) ||
        !WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(element) ?? "")
      )
        return;
      for (const [name, span] of attributeValueSpans) {
        if (
          getLocalName(name) !== "id" ||
          !WORDPROCESSINGML_NAMESPACE_URIS.has(
            resolveAttributeNamespaceUri(element, name) ?? "",
          )
        )
          continue;
        const value = Number(element.attributes?.[name]);
        if (!Number.isInteger(value)) continue;
        if (isAnnotation) {
          annotations.push(value);
          if (CHANGE_RANGE_START_NAMES.has(localName)) rangeStarts.push(value);
          break;
        }
        out.push({
          start: span.start,
          end: span.end,
          value,
          inFallback,
          cuts: revisionCutAttributes(element, attributeValueSpans),
        });
        break;
      }
    },
  );
  return scanned.status === "scanned"
    ? { revisions: out, annotations, rangeStarts }
    : undefined;
};

/**
 * A start tag naming a revision record or an annotation under any prefix. A
 * part none matches holds no id of either, so it needs no scan.
 */
const ID_TAG = new RegExp(
  `<(?:[^\\s/>:]+:)?(?:${[...REVISION_RECORDS, ...ANNOTATION_ELEMENT_NAMES].join("|")})[\\s/>]`,
  "u",
);

/** Part texts that renumber repeated ids, and how many they renumber. */
export type PackageRevisionIdUpdates = {
  /** The rewritten text of each part that repeats an id, by path. */
  updates: Map<string, string>;
  reminted: number;
  /**
   * The package's ids: those its revision records claim, and those its
   * annotations reserve, apart.
   */
  census: SourceIdCensus;
};

/** The story parts of `paths`, the body first, then the rest in a fixed order. */
const storyPartsInOrder = (paths: Iterable<string>): string[] =>
  [...paths]
    .filter((path) => STORY_PART_PATTERN.test(path))
    .sort((a, b) => {
      const body = (path: string) =>
        path.toLowerCase() === "word/document.xml" ? 0 : 1;
      return body(a) - body(b) || a.localeCompare(b);
    });

/**
 * The ids of each story part that holds any, the body first; `undefined`
 * when a part does not scan, since it may hold ids a new one would repeat.
 */
const partIdsInOrder = (
  partTexts: ReadonlyMap<string, string>,
): Map<string, PartIds> | undefined => {
  const parts = new Map<string, PartIds>();
  for (const path of storyPartsInOrder(partTexts.keys())) {
    // SAFETY: the path is a key of `partTexts`
    const xml = partTexts.get(path)!;
    if (!ID_TAG.test(xml)) continue;
    const found = idsIn(xml);
    if (found === undefined) return undefined;
    parts.set(path, found);
  }
  return parts;
};

/**
 * Every id a package's revision records and annotations hold, in any story
 * part: what an id minted at opening, of either kind, must avoid. `undefined`
 * when a part does not scan.
 */
export const sharedIdsInParts = (
  partTexts: ReadonlyMap<string, string>,
): Set<number> | undefined => {
  const parts = partIdsInOrder(partTexts);
  if (parts === undefined) return undefined;
  const ids = new Set<number>();
  for (const { revisions, annotations } of parts.values()) {
    for (const { value } of revisions) ids.add(value);
    for (const id of annotations) ids.add(id);
  }
  return ids;
};

/**
 * The part texts that give each revision record after the first carrying an
 * id an id of its own; `undefined` when a part does not scan, since it may
 * hold ids a new one would repeat. The body's records win the
 * first-occurrence rule.
 */
export const uniqueRevisionIdUpdates = (
  partTexts: ReadonlyMap<string, string>,
): PackageRevisionIdUpdates | undefined => {
  const parts = partIdsInOrder(partTexts);
  if (parts === undefined) return undefined;
  const ids = new Map<string, RevisionId[]>();
  const taken = new Set<number>();
  const annotationIds = new Set<number>();
  const changeRangeIds = new Set<number>();
  for (const [path, found] of parts) {
    for (const id of found.annotations) annotationIds.add(id);
    for (const id of found.rangeStarts) changeRangeIds.add(id);
    if (found.revisions.length === 0) continue;
    ids.set(path, found.revisions);
    for (const { value } of found.revisions) taken.add(value);
  }
  let next = 1;
  // An annotation's id is reserved: a renumbered record never takes it.
  const fresh = (): number => {
    while (taken.has(next) || annotationIds.has(next)) next += 1;
    taken.add(next);
    return next;
  };
  const seen = new Set<number>();
  const updates = new Map<string, string>();
  let reminted = 0;
  for (const [path, found] of ids) {
    const edits: { start: number; end: number; newXml: string }[] = [];
    const revisions: RevisionCutRecord[] = [];
    for (const { start, end, value, inFallback, cuts } of found) {
      if (inFallback) continue;
      const revisionId = seen.has(value) ? fresh() : value;
      seen.add(value);
      if (revisionId !== value)
        edits.push({ start, end, newXml: String(revisionId) });
      if (cuts.length > 0)
        revisions.push({ cuts, previousId: value, revisionId });
    }
    const remintedInPart = edits.length;
    if (remintedInPart === 0) continue;
    for (const edit of remintedDeferredCutEdits(revisions)) edits.push(edit);
    // SAFETY: every path in `ids` is a key of `partTexts`
    const patched = spliceXml(partTexts.get(path)!, edits);
    if (patched === null) continue;
    updates.set(path, patched);
    reminted += remintedInPart;
  }
  return {
    updates,
    reminted,
    census: { revisionIds: taken, annotationIds, changeRangeIds },
  };
};

export type EnsureUniqueRevisionIdsResult = {
  /** The normalized `.docx`; the input bytes when nothing repeated. */
  docx: Uint8Array;
  /** Revision records given a new id. */
  reminted: number;
};

/**
 * Give each revision record after the first carrying an id an id of its own.
 * A signed package, or a part that does not scan, is left as it is.
 */
export const ensureUniqueRevisionIds = async (
  docx: Uint8Array,
): Promise<EnsureUniqueRevisionIdsResult> => {
  const zip = await readDocxZip(docx);
  const entries = zip.entries();
  if (
    entries.some(({ path }) =>
      path.toLowerCase().startsWith(DIGITAL_SIGNATURE_PART_PREFIX),
    )
  )
    return { docx, reminted: 0 };
  const texts = new Map<string, string>();
  for (const path of storyPartsInOrder(entries.map((entry) => entry.path))) {
    // oxlint-disable-next-line no-await-in-loop -- parts are read one at a time in a fixed order
    const xml = await zip.entry(path)?.text();
    if (xml !== undefined) texts.set(path, xml);
  }
  const found = uniqueRevisionIdUpdates(texts);
  if (found === undefined || found.reminted === 0) return { docx, reminted: 0 };
  for (const [path, patched] of found.updates) {
    const source = zip.entry(path);
    zip.set(path, patched, source ? { modified: source.modified } : {});
  }
  return { docx: await zip.generate({ level: 6 }), reminted: found.reminted };
};
