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

import { panic, Result } from "better-result";

import { findStoryBody, sourceIdCensus } from "@stll/docx-core/ops";

import {
  isSeparatorEndnote,
  isSeparatorFootnote,
} from "../docx/footnoteParser";
import { readPackageForSave } from "../docx/mainDocumentPart";
import { paraIdAttribute } from "../docx/paraIdAttribute";
import {
  parseRelationships,
  RELATIONSHIP_TYPES,
  resolveRelativePath,
} from "../docx/relsParser";
import { parseSplitResolutionPiece } from "../docx/reviewResolutionProvenance";
import {
  CHANGE_RANGE_START_NAMES,
  REVISION_ELEMENT_NAMES,
} from "../docx/revisionIdNormalization";
import { serializeDocumentBody } from "../docx/serializer/documentSerializer";
import { parseTrackedChangeInfo } from "../docx/trackedChangeInfo";
import {
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "../docx/xmlParser";
import type { BlockContent, Document, DocumentBody } from "../types/document";
import {
  canonicalOpStory,
  changeIdsBySpaceIn,
  type FolioDocumentStoryHandle,
  type FolioReviewPart,
  type FolioUnsupportedReviewChange,
  type ModelChangeIds,
} from "./read";

/**
 * Every element that records a tracked change (ECMA-376 Part 1, §17.13.5).
 * The bounds of a custom XML range are named by where the range starts; those
 * of a move belong to the move's own records.
 */
const RECORD_NAMES: ReadonlySet<string> = new Set([
  ...REVISION_ELEMENT_NAMES,
  ...CHANGE_RANGE_START_NAMES,
]);
/** The range starts as a found record names its element. */
const CHANGE_RANGE_START_ELEMENTS: ReadonlySet<string> = new Set(
  [...CHANGE_RANGE_START_NAMES].map((name) => `w:${name}`),
);
const RECORD_TAG = new RegExp(
  `<(?:[^\\s<>/:]+:)?(?:${[...RECORD_NAMES].join("|")})[\\s/>]`,
  "u",
);

const STYLES_PART: FolioReviewPart = { type: "styles" };
const DOCUMENT_RELATIONSHIPS_PATH = "word/_rels/document.xml.rels";

/** The elements whose children are a story's top-level blocks. */
const STORY_CONTAINERS: ReadonlySet<string> = new Set([
  "body",
  "hdr",
  "ftr",
  "footnote",
  "endnote",
]);

/**
 * A change as its markup states it, with the paragraph that places it: the
 * paragraph it stands in, or else the first one of its top-level block.
 */
type FoundRecord = {
  change: Omit<FolioUnsupportedReviewChange, "part">;
  anchor: string | null;
};

const isWordElement = (element: XmlElement): boolean =>
  WORDPROCESSINGML_NAMESPACE_URIS.has(element.namespaceUri ?? "");

const paragraphIdOf = (element: XmlElement): string | null =>
  isWordElement(element) && getLocalName(element.name) === "p"
    ? (paraIdAttribute(element) ?? null)
    : null;

const firstParagraphIdIn = (element: XmlElement): string | null => {
  const own = paragraphIdOf(element);
  if (own !== null) return own;
  for (const child of getChildElements(element)) {
    const found = firstParagraphIdIn(child);
    if (found !== null) return found;
  }
  return null;
};

type RecordsUnderOptions = {
  /**
   * A fallback restates the records of the choice beside it for readers that
   * cannot show the choice, so a part's own census leaves it out.
   */
  fallbacks: "read" | "skip";
};

/** The tracked changes `root` holds, in document order. */
const recordsUnder = (
  root: XmlElement,
  { fallbacks }: RecordsUnderOptions,
): FoundRecord[] => {
  const out: FoundRecord[] = [];
  // A change written around a lifted link is several elements, the later ones
  // with ids of their own; a reader rebuilds the one change of the first.
  const firstPieceIds = new Map<string, number>();
  const visit = (
    parent: XmlElement,
    parentBlockId: string | null,
    topLevel: XmlElement | null,
  ): void => {
    const holdsBlocks =
      isWordElement(parent) && STORY_CONTAINERS.has(getLocalName(parent.name));
    for (const element of getChildElements(parent)) {
      const name = getLocalName(element.name);
      if (fallbacks === "skip" && name === "Fallback") continue;
      const blockId = paragraphIdOf(element) ?? parentBlockId;
      const block = holdsBlocks ? element : topLevel;
      if (isWordElement(element) && RECORD_NAMES.has(name)) {
        const { id, author, date } = parseTrackedChangeInfo(element);
        const piece = parseSplitResolutionPiece(element)?.piece;
        if (piece === 0) firstPieceIds.set(name, id);
        out.push({
          change: {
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
          },
          anchor:
            blockId ?? (block === null ? null : firstParagraphIdIn(block)),
        });
      }
      visit(element, blockId, block);
    }
  };
  visit(root, null, null);
  return out;
};

const recordsIn = (xml: string, options: RecordsUnderOptions): FoundRecord[] =>
  RECORD_TAG.test(xml)
    ? recordsUnder(parseXml(xml, OOXML_NAMESPACE_SCOPE), options)
    : [];

const placed = (
  records: readonly Omit<FolioUnsupportedReviewChange, "part">[],
  part: FolioReviewPart,
): FolioUnsupportedReviewChange[] =>
  records.map((change) => ({ ...change, part }));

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

/** A record's identity: its id says which change only within its element's space. */
const recordKey = ({ id, element }: { id: number; element: string }): string =>
  `${String(id)}:${element}`;

type UnnamedByOptions = {
  /** The model's changes. A range start is named only by a range start's id. */
  modelled: ModelChangeIds;
  /** Records listed already, by {@link recordKey}. */
  listed?: ReadonlySet<string>;
};

const unnamedBy = (
  { modelled, listed = new Set() }: UnnamedByOptions,
  records: readonly FoundRecord[],
): FoundRecord[] => {
  const seen = new Set<string>();
  return records.filter(({ change }) => {
    // A drawing's fallback states the choice's record a second time.
    const key = recordKey(change);
    const named = CHANGE_RANGE_START_ELEMENTS.has(change.element)
      ? modelled.changeRangeIds
      : modelled.revisionIds;
    if (seen.has(key) || listed.has(key) || named.has(change.id)) return false;
    seen.add(key);
    return true;
  });
};

/** One block of a story, or the section the body ends with. */
type StoryPiece = Pick<DocumentBody, "content" | "finalSectionProperties">;

// Model values are immutable, so a piece's answer holds for as long as it
// does. The part is named by the caller: a value says nothing of its story.
const unsupportedByPiece = new WeakMap<
  object,
  readonly Omit<FolioUnsupportedReviewChange, "part">[]
>();

const unsupportedInPiece = (
  key: object,
  piece: StoryPiece,
): readonly Omit<FolioUnsupportedReviewChange, "part">[] => {
  const known = unsupportedByPiece.get(key);
  if (known !== undefined) return known;
  const markup = recordMarkupIn(key);
  let found: readonly Omit<FolioUnsupportedReviewChange, "part">[] = [];
  if (markup.length > 0) {
    // Held markup can be a source the model has since moved on from, which a
    // save leaves out; only what is written counts. A block the writer cannot
    // write keeps its source, so its held markup stands for it.
    const written = Result.try(() => serializeDocumentBody(piece));
    found = unnamedBy(
      { modelled: changeIdsBySpaceIn(key) },
      (written.isOk() ? [written.value] : markup).flatMap((xml) =>
        recordsIn(xml, { fallbacks: "read" }),
      ),
    ).map(({ change }) => change);
  }
  unsupportedByPiece.set(key, found);
  return found;
};

/** The tracked changes a story holds only as markup, in document order. */
export const unsupportedChangesInStory = (
  { content, finalSectionProperties }: DocumentBody,
  part: FolioReviewPart,
): FolioUnsupportedReviewChange[] =>
  placed(
    [
      ...content.flatMap((block) =>
        unsupportedInPiece(block, { content: [block] }),
      ),
      ...(finalSectionProperties === undefined
        ? []
        : unsupportedInPiece(finalSectionProperties, {
            content: [],
            finalSectionProperties,
          })),
    ],
    part,
  );

/**
 * The stories of `document` a change can stand in, in the order of its
 * parts: the body, the headers, the footers, the footnotes, the endnotes.
 * A note that only separates notes from the body is no story of its own.
 */
export const documentStoryHandles = ({
  package: { headers, footers, footnotes, endnotes },
}: Document): FolioDocumentStoryHandle[] => [
  { type: "main" },
  ...[...(headers?.keys() ?? [])].map((relationshipId) => ({
    type: "header" as const,
    relationshipId,
  })),
  ...[...(footers?.keys() ?? [])].map((relationshipId) => ({
    type: "footer" as const,
    relationshipId,
  })),
  ...(footnotes ?? [])
    .filter((note) => !isSeparatorFootnote(note))
    .map(({ id }) => ({ type: "footnote" as const, noteId: id })),
  ...(endnotes ?? [])
    .filter((note) => !isSeparatorEndnote(note))
    .map(({ id }) => ({ type: "endnote" as const, noteId: id })),
];

const storyContent = (
  document: Document,
  part: FolioReviewPart,
): readonly BlockContent[] =>
  part.type === "story"
    ? (findStoryBody(document, canonicalOpStory(part.story))?.content ?? [])
    : [];

/** A tracked change that stands only in the package a document was read from. */
export type SourceOnlyChange = {
  change: FolioUnsupportedReviewChange;
  /**
   * The top-level block of its story it stands in, and that block in each
   * copy of the document: a save writes it back from the package until an
   * edit replaces the block. `null` for one saved as it was read: one in the
   * styles, or one outside every block of its story.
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

/** Those of `changes` a save of `document` still writes. */
export const sourceOnlyChangesIn = (
  document: Document,
  changes: readonly SourceOnlyChange[],
): FolioUnsupportedReviewChange[] =>
  changes
    .filter(
      ({ change: { part }, blocks }) =>
        blocks === null ||
        storyContent(document, part).some((held) => blocks.includes(held)),
    )
    .map(({ change }) => change);

/** `changes` for a copy of `document` whose blocks are objects of their own. */
export const sourceOnlyChangesOfCopy = (
  changes: readonly SourceOnlyChange[],
  document: Document,
  copy: Document,
): SourceOnlyChangesOfDocument => ({
  changes: changes.map(({ change, blocks }) => {
    if (blocks === null) return { change, blocks };
    const copied = storyContent(copy, change.part);
    return {
      change,
      blocks: [
        ...blocks,
        ...storyContent(document, change.part).flatMap((held, at) =>
          blocks.includes(held) ? copied.slice(at, at + 1) : [],
        ),
      ],
    };
  }),
});

const holdsParagraph = (value: unknown, paraId: string): boolean => {
  if (typeof value !== "object" || value === null) return false;
  if ("paraId" in value && value.paraId === paraId) return true;
  return Object.values(value).some((item) => holdsParagraph(item, paraId));
};

const NOTE_LISTS: ReadonlySet<string> = new Set(["footnotes", "endnotes"]);

/** The notes of a notes part, read from its parsed markup. */
const notesIn = (root: XmlElement): XmlElement[] =>
  (NOTE_LISTS.has(getLocalName(root.name))
    ? [root]
    : getChildElements(root).filter(({ name }) =>
        NOTE_LISTS.has(getLocalName(name)),
      )
  ).flatMap((list) => getChildElements(list));

/** The markup of each story of `document`, read from its package. */
type StoryMarkup = {
  part: FolioReviewPart;
  body: DocumentBody;
  records: readonly FoundRecord[];
};

/**
 * The tracked changes of an opened package that `document`, the one its
 * session opened with, holds nowhere: those of the styles, and any a story
 * states that its reader did not keep, such as an insertion of nothing.
 */
export const sourceOnlyChanges = async (
  docx: ArrayBuffer,
  document: Document,
): Promise<SourceOnlyChangesOfDocument> => {
  // A change a custom XML range start marks is a change too, though its id
  // is an annotation id: each space is matched against its own.
  const census = sourceIdCensus(document);
  if (census?.revisionIds.size === 0 && census.changeRangeIds.size === 0)
    return { changes: [] };
  const handles = documentStoryHandles(document);
  const bodies = handles.flatMap((story) => {
    const body = findStoryBody(document, canonicalOpStory(story));
    return body === undefined
      ? []
      : [{ part: { type: "story" as const, story }, body }];
  });
  if (census !== undefined) {
    const modelled = changeIdsBySpaceIn([
      ...bodies.map(({ body: { content, finalSectionProperties } }) => [
        content,
        finalSectionProperties,
      ]),
      document.package.document.comments,
    ]);
    if (
      [...census.revisionIds].every((id) => modelled.revisionIds.has(id)) &&
      [...census.changeRangeIds].every((id) => modelled.changeRangeIds.has(id))
    )
      return { changes: [] };
  }
  const zip = await readPackageForSave(docx);
  const text = async (path: string) => (await zip.entry(path)?.text()) ?? "";
  const relationships = parseRelationships(
    await text(DOCUMENT_RELATIONSHIPS_PATH),
  );
  const pathOf = (type: string, id?: string): string | undefined => {
    for (const [relationshipId, relationship] of relationships) {
      if (
        relationship.type === type &&
        (id === undefined || relationshipId === id) &&
        relationship.target &&
        relationship.targetMode !== "External"
      )
        return resolveRelativePath(
          DOCUMENT_RELATIONSHIPS_PATH,
          relationship.target,
        );
    }
    return undefined;
  };
  const read = async (path: string | undefined) =>
    path === undefined
      ? []
      : recordsIn(await text(path), { fallbacks: "skip" });
  const notesRead = new Map<string, Promise<Map<number, FoundRecord[]>>>();
  const notes = (path: string | undefined) => {
    if (path === undefined)
      return Promise.resolve(new Map<number, FoundRecord[]>());
    const known = notesRead.get(path);
    if (known !== undefined) return known;
    const reading = (async () => {
      const xml = await text(path);
      const byNote = new Map<number, FoundRecord[]>();
      if (!RECORD_TAG.test(xml)) return byNote;
      for (const note of notesIn(parseXml(xml, OOXML_NAMESPACE_SCOPE))) {
        const id = getAttributeByNamespaceUri(
          note,
          WORDPROCESSINGML_NAMESPACE_URIS,
          "id",
        );
        if (id !== null)
          byNote.set(Number(id), recordsUnder(note, { fallbacks: "skip" }));
      }
      return byNote;
    })();
    notesRead.set(path, reading);
    return reading;
  };
  const markup: StoryMarkup[] = await Promise.all(
    bodies.map(async ({ part, body }): Promise<StoryMarkup> => {
      const { story } = part;
      switch (story.type) {
        case "main":
          return { part, body, records: await read("word/document.xml") };
        case "header":
        case "footer":
          return {
            part,
            body,
            records: await read(
              pathOf(RELATIONSHIP_TYPES[story.type], story.relationshipId),
            ),
          };
        case "footnote":
        case "endnote":
          return {
            part,
            body,
            records:
              (
                await notes(
                  pathOf(
                    RELATIONSHIP_TYPES[
                      story.type === "footnote" ? "footnotes" : "endnotes"
                    ],
                  ),
                )
              ).get(story.noteId) ?? [],
          };
        default:
          story satisfies never;
          return panic("Unknown review story", { story });
      }
    }),
  );
  const inStories = markup.flatMap(({ part, body, records }) => {
    const modelled = changeIdsBySpaceIn([
      body.content,
      body.finalSectionProperties,
    ]);
    const listed = new Set(
      unsupportedChangesInStory(body, part).map(recordKey),
    );
    return unnamedBy({ modelled, listed }, records).map(
      ({ change, anchor }) => {
        const block =
          anchor === null
            ? undefined
            : body.content.find((candidate) =>
                holdsParagraph(candidate, anchor),
              );
        return {
          change: { ...change, part },
          blocks: block === undefined ? null : [block],
        };
      },
    );
  });
  const inStyles = unnamedBy(
    { modelled: { revisionIds: new Set(), changeRangeIds: new Set() } },
    await read("word/styles.xml"),
  ).map(({ change }) => ({
    change: { ...change, part: STYLES_PART },
    blocks: null,
  }));
  return { changes: [...inStories, ...inStyles] };
};
