/**
 * The tracked changes a document states that folio keeps without modelling:
 * a record inside markup held verbatim (an equation, a field's numbering, a
 * grouped drawing), or in the styles. No decision reaches them, so a reader
 * of the change list has to be told they are there.
 *
 * They are found by what a save writes rather than by naming the places they
 * can stand: a record in the written markup that no model record names. A
 * place nobody thought of is found the same way.
 */

import { panic, Result } from "better-result";

import { findStoryBody, sourceIdCensus } from "@stll/docx-core/ops";

import {
  CHANGE_PART_KINDS,
  CHANGE_PART_PATH,
  type ChangePartKind,
} from "../docx/changeParts";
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
  getTextContent,
  NAMESPACES,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "../docx/xmlParser";
import type { BlockContent, Document, DocumentBody } from "../types/document";
import {
  canonicalOpStory,
  changeIdsBySpaceIn,
  FOLIO_BODY_PART,
  type FolioDocumentStoryHandle,
  type FolioReviewPart,
  type FolioUnsupportedReviewChange,
  type ModelChangeIds,
  sameReviewPart,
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
  /** The text the change is about, which tells it from another one. */
  wording: string;
  /** The ids other representations of the same content state it under. */
  restatedIds: readonly number[];
  /** Whether another representation states a different change under its id. */
  idTaken: boolean;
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

const isAlternateBranch = (element: XmlElement): boolean => {
  if (element.namespaceUri !== NAMESPACES.mc) return false;
  const name = getLocalName(element.name);
  return name === "Choice" || name === "Fallback";
};

const statesSameChange = (left: FoundRecord, right: FoundRecord): boolean =>
  left.wording === right.wording &&
  left.change.element === right.change.element &&
  left.change.author === right.change.author &&
  left.change.date === right.change.date;

/**
 * The records of the representations of one content, such as a text box drawn
 * twice. A change several of them state is one change under several ids: a
 * save gives each its own. One only a later representation states is another
 * change, whatever its id: a save that leaves the content alone writes it
 * back, and a reader that shows that representation shows it.
 */
const acrossRepresentations = ([
  first = [],
  ...others
]: readonly (readonly FoundRecord[])[]): FoundRecord[] => {
  const merged = [...first];
  for (const records of others) {
    const open = new Set(merged.keys());
    for (const record of records) {
      const at = [...open].find((index) => {
        const stated = merged.at(index);
        return stated !== undefined && statesSameChange(stated, record);
      });
      const stated = at === undefined ? undefined : merged.at(at);
      if (at === undefined || stated === undefined) {
        merged.push({
          ...record,
          idTaken: merged.some(({ change }) => change.id === record.change.id),
        });
        continue;
      }
      open.delete(at);
      merged[at] = {
        ...stated,
        restatedIds: [
          ...stated.restatedIds,
          record.change.id,
          ...record.restatedIds,
        ],
      };
    }
  }
  return merged;
};

const holdsBlocks = (element: XmlElement): boolean =>
  isWordElement(element) && STORY_CONTAINERS.has(getLocalName(element.name));

/**
 * The tracked changes `elements` are or hold, in document order; `inStory`
 * when they are the blocks of a story.
 */
const recordsAmong = (
  elements: readonly XmlElement[],
  inStory: boolean,
): FoundRecord[] => {
  // A change written around a lifted link is several elements, the later ones
  // with ids of their own; a reader rebuilds the one change of the first.
  const firstPieceIds = new Map<string, number>();
  const visit = (
    children: readonly XmlElement[],
    blocks: boolean,
    parentBlockId: string | null,
    topLevel: XmlElement | null,
  ): FoundRecord[] => {
    const out: FoundRecord[] = [];
    const branches: FoundRecord[][] = [];
    for (const element of children) {
      const name = getLocalName(element.name);
      const blockId = paragraphIdOf(element) ?? parentBlockId;
      const block = blocks ? element : topLevel;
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
          wording: getTextContent(element),
          restatedIds: [],
          idTaken: false,
        });
      }
      const held = visit(
        getChildElements(element),
        holdsBlocks(element),
        blockId,
        block,
      );
      if (isAlternateBranch(element)) branches.push(held);
      else for (const record of held) out.push(record);
    }
    // The branches of an alternate content are its only children.
    return branches.length === 0
      ? out
      : [...out, ...acrossRepresentations(branches)];
  };
  return visit(elements, inStory, null, null);
};

/** The tracked changes `root` holds, in document order. */
const recordsUnder = (root: XmlElement): FoundRecord[] =>
  recordsAmong(getChildElements(root), holdsBlocks(root));

const recordsIn = (xml: string): FoundRecord[] =>
  RECORD_TAG.test(xml)
    ? recordsUnder(parseXml(xml, OOXML_NAMESPACE_SCOPE))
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
  return records.filter(({ change, restatedIds, idTaken }) => {
    const stated = recordKey(change);
    if (listed.has(stated)) return false;
    // A change written in several pieces is one change.
    const key = idTaken ? `${stated}:restated` : stated;
    const named = CHANGE_RANGE_START_ELEMENTS.has(change.element)
      ? modelled.changeRangeIds
      : modelled.revisionIds;
    if (
      seen.has(key) ||
      (!idTaken && [change.id, ...restatedIds].some((id) => named.has(id)))
    )
      return false;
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
      (written.isOk() ? [written.value] : markup).flatMap(recordsIn),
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
 * The stories each kind of part holds in a package. A note that only
 * separates notes from the body is no story of its own, and a part that is
 * not a story holds none.
 */
const STORIES_OF_KIND = {
  main: () => [{ type: "main" }],
  header: ({ headers }) =>
    [...(headers?.keys() ?? [])].map((relationshipId) => ({
      type: "header",
      relationshipId,
    })),
  footer: ({ footers }) =>
    [...(footers?.keys() ?? [])].map((relationshipId) => ({
      type: "footer",
      relationshipId,
    })),
  footnote: ({ footnotes }) =>
    (footnotes ?? [])
      .filter((note) => !isSeparatorFootnote(note))
      .map(({ id }) => ({ type: "footnote", noteId: id })),
  endnote: ({ endnotes }) =>
    (endnotes ?? [])
      .filter((note) => !isSeparatorEndnote(note))
      .map(({ id }) => ({ type: "endnote", noteId: id })),
  comment: () => [],
  numbering: () => [],
  styles: () => [],
} as const satisfies Record<
  ChangePartKind,
  (docxPackage: Document["package"]) => FolioDocumentStoryHandle[]
>;

/** The stories of `document` a change can stand in, in the order of its parts. */
export const documentStoryHandles = ({
  package: docxPackage,
}: Document): FolioDocumentStoryHandle[] =>
  CHANGE_PART_KINDS.flatMap((kind): FolioDocumentStoryHandle[] =>
    STORIES_OF_KIND[kind](docxPackage),
  );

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
   * edit replaces the block. `null` for one saved with its part: one outside
   * every block of its story, or in a part that is no story, which a comment
   * keeps for as long as the document holds that comment.
   */
  blocks: readonly object[] | null;
};

const writtenWith = (
  document: Document,
  { change: { part }, blocks }: SourceOnlyChange,
): boolean => {
  if (blocks !== null)
    return storyContent(document, part).some((held) => blocks.includes(held));
  return (
    part.type !== "comment" ||
    (document.package.document.comments ?? []).some(
      ({ id }) => id === part.commentId,
    )
  );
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
    .filter((change) => writtenWith(document, change))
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

const MAIN_DOCUMENT_PATH = "word/document.xml";

/** The relationship the main document names each kind of part by. */
const RELATIONSHIP_OF_KIND = {
  main: RELATIONSHIP_TYPES.officeDocument,
  header: RELATIONSHIP_TYPES.header,
  footer: RELATIONSHIP_TYPES.footer,
  footnote: RELATIONSHIP_TYPES.footnotes,
  endnote: RELATIONSHIP_TYPES.endnotes,
  comment: RELATIONSHIP_TYPES.comments,
  numbering: RELATIONSHIP_TYPES.numbering,
  styles: RELATIONSHIP_TYPES.styles,
} as const satisfies Record<ChangePartKind, string>;

type RelatedKind = Exclude<ChangePartKind, "main">;

const KIND_OF_RELATIONSHIP: ReadonlyMap<string, RelatedKind> = new Map(
  CHANGE_PART_KINDS.filter((kind) => kind !== "main").map((kind) => [
    RELATIONSHIP_OF_KIND[kind],
    kind,
  ]),
);

/** A part as the main document's relationships name it. */
type PartOfPath =
  { kind: "main" } | { kind: RelatedKind; relationshipId: string };

/** The records of one part of the package. */
type PartRecords = {
  part: FolioReviewPart;
  path: string;
  records: readonly FoundRecord[];
};

/** An integer attribute's value; `null` when it is absent or not an integer. */
const integerAttribute = (element: XmlElement, name: string): number | null => {
  const raw = getAttributeByNamespaceUri(
    element,
    WORDPROCESSINGML_NAMESPACE_URIS,
    name,
  );
  // `Number` reads an absent or blank attribute as 0, a valid id.
  if (raw === null || raw.trim() === "") return null;
  const value = Number(raw);
  return Number.isInteger(value) ? value : null;
};

/**
 * The id of `element` when it is a part's entry named `entryName`, such as a
 * note or a comment, and not some other child of the part's list.
 */
const entryId = (
  element: XmlElement,
  entryName: string,
  idName: string,
): number | null =>
  isWordElement(element) && getLocalName(element.name) === entryName
    ? integerAttribute(element, idName)
    : null;

/** The definition a child of the numbering part is, if it is one. */
const numberingDefinitionOf = (element: XmlElement): FolioReviewPart | null => {
  switch (getLocalName(element.name)) {
    case "abstractNum": {
      const abstractNumId = entryId(element, "abstractNum", "abstractNumId");
      return abstractNumId === null
        ? null
        : {
            type: "numbering",
            definition: { type: "abstract", abstractNumId },
          };
    }
    case "num": {
      const numId = entryId(element, "num", "numId");
      return numId === null
        ? null
        : { type: "numbering", definition: { type: "instance", numId } };
    }
    default:
      return null;
  }
};

/**
 * The records of each child of a part's list element, under the part
 * `partOf` names the child, or else under the part's own path.
 */
const recordsByChild = (
  root: XmlElement,
  path: string,
  listName: string,
  partOf: (child: XmlElement) => FolioReviewPart | null,
): PartRecords[] => {
  const list =
    getLocalName(root.name) === listName
      ? root
      : getChildElements(root).find(
          (child) => getLocalName(child.name) === listName,
        );
  if (list === undefined)
    return [
      {
        part: { type: "package", path },
        path,
        records: recordsUnder(root),
      },
    ];
  // A child is itself a record when the list holds one between its entries.
  return getChildElements(list).map((child) => ({
    part: partOf(child) ?? { type: "package", path },
    path,
    records: recordsAmong([child], false),
  }));
};

/** The records of a part, under the part of the document each stands in. */
const recordsByPart = (
  root: XmlElement,
  path: string,
  partOfPath: PartOfPath,
): PartRecords[] => {
  const whole = (part: FolioReviewPart): PartRecords[] => [
    { part, path, records: recordsUnder(root) },
  ];
  switch (partOfPath.kind) {
    case "main":
      return whole(FOLIO_BODY_PART);
    case "header":
    case "footer":
      return whole({
        type: "story",
        story: {
          type: partOfPath.kind,
          relationshipId: partOfPath.relationshipId,
        },
      });
    case "footnote":
    case "endnote": {
      const { kind } = partOfPath;
      return recordsByChild(root, path, `${kind}s`, (note) => {
        const noteId = entryId(note, kind, "id");
        return noteId === null
          ? null
          : { type: "story", story: { type: kind, noteId } };
      });
    }
    case "comment":
      return recordsByChild(root, path, "comments", (comment) => {
        const commentId = entryId(comment, "comment", "id");
        return commentId === null ? null : { type: "comment", commentId };
      });
    case "numbering":
      return recordsByChild(root, path, "numbering", numberingDefinitionOf);
    case "styles":
      return whole(STYLES_PART);
    default:
      partOfPath satisfies never;
      return panic("Unknown change part", { partOfPath });
  }
};

/** Where a part that is no story stands in the list: in kind order, a part named by its path last. */
const partRank = (part: FolioReviewPart): number => {
  switch (part.type) {
    case "story":
      return CHANGE_PART_KINDS.indexOf("main");
    case "comment":
    case "numbering":
    case "styles":
      return CHANGE_PART_KINDS.indexOf(part.type);
    case "package":
      return CHANGE_PART_KINDS.length;
    default:
      part satisfies never;
      return panic("Unknown review part", { part });
  }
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
    // Only the stories are listed from the model; a comment's change is
    // listed from the package.
    const modelled = changeIdsBySpaceIn(
      bodies.map(({ body: { content, finalSectionProperties } }) => [
        content,
        finalSectionProperties,
      ]),
    );
    // Opening remints a revision id two parts hold, never a range start's
    // annotation id, so a modelled range id may stand in another part too.
    if (
      census.changeRangeIds.size === 0 &&
      [...census.revisionIds].every((id) => modelled.revisionIds.has(id))
    )
      return { changes: [] };
  }
  const zip = await readPackageForSave(docx);
  // Part names compare without case, as the package reader's do.
  const relationshipsPath = zip
    .paths()
    .find((path) => path.toLowerCase() === DOCUMENT_RELATIONSHIPS_PATH);
  const relationships = parseRelationships(
    (relationshipsPath === undefined
      ? undefined
      : await zip.entry(relationshipsPath)?.text()) ?? "",
  );
  const kindsOfPath = new Map<string, PartOfPath[]>([
    [MAIN_DOCUMENT_PATH, [{ kind: "main" }]],
  ]);
  for (const [relationshipId, { type, target, targetMode }] of relationships) {
    const kind = KIND_OF_RELATIONSHIP.get(type);
    if (kind === undefined || !target || targetMode === "External") continue;
    const path = resolveRelativePath(
      DOCUMENT_RELATIONSHIPS_PATH,
      target,
    ).toLowerCase();
    const known = kindsOfPath.get(path) ?? [];
    // Only a header or footer is named by its relationship: a part of
    // another kind is one part however many relationships name it.
    if (
      kind !== "header" &&
      kind !== "footer" &&
      known.some((entry) => entry.kind === kind)
    )
      continue;
    kindsOfPath.set(path, [...known, { kind, relationshipId }]);
  }
  const groups: PartRecords[] = [];
  for (const path of zip
    .paths()
    .filter((name) => CHANGE_PART_PATH.test(name))) {
    const xml = (await zip.entry(path)?.text()) ?? "";
    if (!RECORD_TAG.test(xml)) continue;
    const root = parseXml(xml, OOXML_NAMESPACE_SCOPE);
    const kinds = kindsOfPath.get(path.toLowerCase());
    if (kinds === undefined)
      groups.push({
        part: { type: "package", path },
        path,
        records: recordsUnder(root),
      });
    else
      for (const partOfPath of kinds)
        groups.push(...recordsByPart(root, path, partOfPath));
  }
  const inStories = bodies.flatMap(({ part, body }) => {
    const modelled = changeIdsBySpaceIn([
      body.content,
      body.finalSectionProperties,
    ]);
    const listed = new Set(
      unsupportedChangesInStory(body, part).map(recordKey),
    );
    const records = groups
      .filter((group) => sameReviewPart(group.part, part))
      .flatMap((group) => group.records);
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
  // A story the model holds no body for, such as a separating note, is listed
  // as the part it stands in, with every other part no story names.
  const inOtherParts = groups
    .filter(
      ({ part }) => !bodies.some((story) => sameReviewPart(story.part, part)),
    )
    .map(({ part, path, records }) => ({
      part: part.type === "story" ? { type: "package" as const, path } : part,
      records,
    }))
    .toSorted((left, right) => partRank(left.part) - partRank(right.part))
    .flatMap(({ part, records }) =>
      unnamedBy(
        { modelled: { revisionIds: new Set(), changeRangeIds: new Set() } },
        records,
      ).map(({ change }) => ({ change: { ...change, part }, blocks: null })),
    );
  return { changes: [...inStories, ...inOtherParts] };
};
