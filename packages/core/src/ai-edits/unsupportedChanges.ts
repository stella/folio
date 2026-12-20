/**
 * The tracked changes a document states that folio keeps without modelling:
 * a record inside markup held verbatim (an equation, a field's numbering, a
 * fallback drawing), or in the styles. No decision reaches them, so a reader
 * of the change list has to be told they are there.
 *
 * They are found by what a save writes rather than by naming the places they
 * can stand: a record in the written markup that no model record names. A
 * place nobody thought of is found the same way.
 */

import { Result } from "better-result";

import { sourceIdCensus } from "@stll/docx-core/ops";

import { readPackageForSave } from "../docx/mainDocumentPart";
import { paraIdAttribute } from "../docx/paraIdAttribute";
import { parseSplitResolutionPiece } from "../docx/reviewResolutionProvenance";
import { REVISION_ELEMENT_NAMES } from "../docx/revisionIdNormalization";
import { serializeDocumentBody } from "../docx/serializer/documentSerializer";
import { parseTrackedChangeInfo } from "../docx/trackedChangeInfo";
import {
  getChildElements,
  getLocalName,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "../docx/xmlParser";
import type { Document, DocumentBody } from "../types/document";
import {
  FOLIO_BODY_PART,
  type FolioReviewPart,
  type FolioUnsupportedReviewChange,
  revisionIdsIn,
} from "./read";

/**
 * Every element that records a tracked change (ECMA-376 Part 1, §17.13.5).
 * The bounds of a custom XML range are named by where the range starts; those
 * of a move belong to the move's own records.
 */
const RECORD_NAMES: ReadonlySet<string> = new Set([
  ...REVISION_ELEMENT_NAMES,
  "customXmlInsRangeStart",
  "customXmlDelRangeStart",
  "customXmlMoveFromRangeStart",
  "customXmlMoveToRangeStart",
]);
const RECORD_TAG = new RegExp(
  `<(?:[^\\s<>/:]+:)?(?:${[...RECORD_NAMES].join("|")})[\\s/>]`,
  "u",
);

const STYLES_PART: FolioReviewPart = { type: "styles" };

type RecordsInOptions = {
  part: FolioReviewPart;
  /**
   * A fallback restates the records of the choice beside it for readers that
   * cannot show the choice, so a part's own census leaves it out.
   */
  fallbacks: "read" | "skip";
};

/** The tracked changes `xml` states, in document order. */
const recordsIn = (
  xml: string,
  { part, fallbacks }: RecordsInOptions,
): FolioUnsupportedReviewChange[] => {
  if (!RECORD_TAG.test(xml)) return [];
  const out: FolioUnsupportedReviewChange[] = [];
  // A change written around a lifted link is several elements, the later ones
  // with ids of their own; a reader rebuilds the one change of the first.
  const firstPieceIds = new Map<string, number>();
  const visit = (parent: XmlElement, parentBlockId: string | null): void => {
    for (const element of getChildElements(parent)) {
      const name = getLocalName(element.name);
      if (fallbacks === "skip" && name === "Fallback") continue;
      const isWord = WORDPROCESSINGML_NAMESPACE_URIS.has(
        element.namespaceUri ?? "",
      );
      const blockId =
        isWord && name === "p"
          ? (paraIdAttribute(element) ?? null)
          : parentBlockId;
      if (isWord && RECORD_NAMES.has(name)) {
        const { id, author, date } = parseTrackedChangeInfo(element);
        const piece = parseSplitResolutionPiece(element)?.piece;
        if (piece === 0) firstPieceIds.set(name, id);
        out.push({
          id:
            piece === undefined || piece === 0
              ? id
              : (firstPieceIds.get(name) ?? id),
          type: "unsupported",
          element: `w:${name}`,
          author,
          date: date ?? null,
          text: "",
          blockId,
          part,
        });
      }
      visit(element, blockId);
    }
  };
  visit(parseXml(xml, OOXML_NAMESPACE_SCOPE), null);
  return out;
};

/** The strings of a model value that state a tracked change. */
const recordMarkupIn = (value: unknown, out: string[] = []): string[] => {
  if (typeof value === "string") {
    if (RECORD_TAG.test(value)) out.push(value);
    return out;
  }
  if (typeof value !== "object" || value === null) return out;
  const items = value instanceof Map ? value.values() : Object.values(value);
  for (const item of items) recordMarkupIn(item, out);
  return out;
};

const unnamedBy = (
  ids: ReadonlySet<number>,
  records: readonly FolioUnsupportedReviewChange[],
): FolioUnsupportedReviewChange[] => {
  const seen = new Set<string>();
  return records.filter(({ id, element }) => {
    // A drawing's fallback states the choice's record a second time.
    const key = `${String(id)}:${element}`;
    if (ids.has(id) || seen.has(key)) return false;
    seen.add(key);
    return true;
  });
};

/** One block of the body, or the section it ends with. */
type BodyPiece = Pick<DocumentBody, "content" | "finalSectionProperties">;

// Model values are immutable, so a piece's answer holds for as long as it does.
const unsupportedByPiece = new WeakMap<
  object,
  readonly FolioUnsupportedReviewChange[]
>();

const unsupportedInPiece = (
  key: object,
  piece: BodyPiece,
): readonly FolioUnsupportedReviewChange[] => {
  const known = unsupportedByPiece.get(key);
  if (known !== undefined) return known;
  const markup = recordMarkupIn(key);
  let found: readonly FolioUnsupportedReviewChange[] = [];
  if (markup.length > 0) {
    // Held markup can be a source the model has since moved on from, which a
    // save leaves out; only what is written counts. A block the writer cannot
    // write keeps its source, so its held markup stands for it.
    const written = Result.try(() => serializeDocumentBody(piece));
    found = unnamedBy(
      revisionIdsIn(key),
      (written.isOk() ? [written.value] : markup).flatMap((xml) =>
        recordsIn(xml, { part: FOLIO_BODY_PART, fallbacks: "read" }),
      ),
    );
  }
  unsupportedByPiece.set(key, found);
  return found;
};

/** The tracked changes the body holds only as markup, in document order. */
export const unsupportedChangesInBody = ({
  content,
  finalSectionProperties,
}: DocumentBody): FolioUnsupportedReviewChange[] => [
  ...content.flatMap((block) =>
    unsupportedInPiece(block, { content: [block] }),
  ),
  ...(finalSectionProperties === undefined
    ? []
    : unsupportedInPiece(finalSectionProperties, {
        content: [],
        finalSectionProperties,
      })),
];

/** A tracked change that stands only in the package a document was read from. */
export type SourceOnlyChange = {
  change: FolioUnsupportedReviewChange;
  /**
   * The body block it stands in, and that block in each copy of the document:
   * a save writes it back from the package until an edit replaces it. `null`
   * for a part saved as it was read.
   */
  blocks: readonly object[] | null;
};

/**
 * Source-only changes naming the blocks of the document they are handed over
 * with. Only opening a package and copying its document make them.
 */
export type SourceOnlyChangesOfDocument = {
  changes: readonly SourceOnlyChange[];
};

/** Those of `changes` a save of `body` still writes. */
export const sourceOnlyChangesIn = (
  { content }: DocumentBody,
  changes: readonly SourceOnlyChange[],
): FolioUnsupportedReviewChange[] =>
  changes
    .filter(
      ({ blocks }) =>
        blocks === null || content.some((held) => blocks.includes(held)),
    )
    .map(({ change }) => change);

/** `changes` for a copy of `body` whose blocks are objects of their own. */
export const sourceOnlyChangesOfCopy = (
  changes: readonly SourceOnlyChange[],
  body: DocumentBody,
  copy: DocumentBody,
): SourceOnlyChangesOfDocument => ({
  changes: changes.map(({ change, blocks }) => ({
    change,
    blocks:
      blocks === null
        ? null
        : [
            ...blocks,
            ...body.content.flatMap((held, at) =>
              blocks.includes(held) ? copy.content.slice(at, at + 1) : [],
            ),
          ],
  })),
});

const holdsParagraph = (value: unknown, paraId: string): boolean => {
  if (typeof value !== "object" || value === null) return false;
  if ("paraId" in value && value.paraId === paraId) return true;
  return Object.values(value).some((item) => holdsParagraph(item, paraId));
};

/**
 * The tracked changes of an opened package that `document`, the one its
 * session opened with, holds nowhere: those of the styles, and any the body
 * states that its reader did not keep, such as an insertion of nothing.
 */
export const sourceOnlyChanges = async (
  docx: ArrayBuffer,
  document: Document,
): Promise<SourceOnlyChangesOfDocument> => {
  const body = document.package.document;
  const { content, finalSectionProperties } = body;
  const stated = sourceIdCensus(document)?.revisionIds;
  if (stated?.size === 0) return { changes: [] };
  if (stated !== undefined) {
    const modelled = revisionIdsIn([
      content,
      finalSectionProperties,
      document.package.headers,
      document.package.footers,
      document.package.footnotes,
      document.package.endnotes,
      body.comments,
    ]);
    if ([...stated].every((id) => modelled.has(id))) return { changes: [] };
  }
  const zip = await readPackageForSave(docx);
  const read = async (path: string, part: FolioReviewPart) =>
    recordsIn((await zip.entry(path)?.text()) ?? "", {
      part,
      fallbacks: "skip",
    });
  const held = revisionIdsIn([content, finalSectionProperties]);
  for (const { id } of unsupportedChangesInBody(body)) held.add(id);
  const inBody = unnamedBy(
    held,
    await read("word/document.xml", FOLIO_BODY_PART),
  );
  const inStyles = unnamedBy(
    new Set(),
    await read("word/styles.xml", STYLES_PART),
  );
  return {
    changes: [
      ...inBody.map((change) => {
        const { blockId } = change;
        const block =
          blockId === null
            ? undefined
            : content.find((candidate) => holdsParagraph(candidate, blockId));
        return { change, blocks: block === undefined ? null : [block] };
      }),
      ...inStyles.map((change) => ({ change, blocks: null })),
    ],
  };
};
