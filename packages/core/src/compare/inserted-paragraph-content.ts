/**
 * Write each paragraph a comparison inserts whole as the revised document
 * holds it: its own runs, with their run properties, hyphen elements, hidden
 * text and the inline content the clean text a comparison operation carries
 * has no character for.
 *
 * A comparison operation inserts a paragraph as clean text, and later passes
 * restore what that text leaves out by aligning the story with the revised
 * one. A paragraph the comparison inserts whole needs no alignment: nothing of
 * the base document stands in it, so its content can be the revised
 * paragraph's own. Range boundaries are left out, as text insertion leaves
 * them out, and a paragraph holding what belongs to the package (note and
 * comment references, pictures, content controls, relationship-bound markup)
 * is left to the passes that bring those in.
 *
 * Nothing here edits a document: the batch applies as one commit, in order.
 */

import {
  applyDocumentOp,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type NewIds,
  type ReplaceInlineOp,
  revisionIdDemand,
  type SetParagraphPropsOp,
} from "@stll/docx-core/ops";

import type { FolioRevisionStamp } from "../ai-edits/applyTypes";
import type { FolioAIEditSnapshot } from "../ai-edits/types";
import type {
  ParagraphContent,
  TextFormatting,
  TrackedRunContent,
} from "../types/document";
import {
  type DeepReadonly,
  readModel,
  writableCopy,
} from "../types/documentModel";
import { canonicalJson } from "../utils/canonicalJson";
import {
  type InlineAtomStory,
  RANGE_BOUNDARY_TYPES,
  readStoryOf,
  RELATIONSHIP_ATTRIBUTE,
  type StoryParagraph,
} from "./inline-atoms-model";

/**
 * How the revision's styles are named once imported into the base package:
 * a revised style whose id the base uses for another style takes a new one,
 * and a cleared one is no longer referenced.
 */
export type TargetStyleReferences = {
  styleIdMap: ReadonlyMap<string, string>;
  clearedStyleIds?: ReadonlySet<string>;
};

type InsertedParagraphContentOptions = InlineAtomStory & {
  /** The revised story, accepted, and the snapshot the comparison planned against. */
  target: InlineAtomStory & { snapshot: FolioAIEditSnapshot };
  revisionStamp: FolioRevisionStamp;
  /** First id reserved for this comparison, before planned operations allocated ids. */
  originalRevisionIdSeed: number;
  author: string;
  styleReferences?: TargetStyleReferences;
};

/**
 * The batch, in order, for `document`. It writes no range of its own: each
 * copy rewrites what one counted operation of the comparison inserted.
 */
export type InsertedParagraphContentResult = {
  operations: readonly DocumentOp[];
  nextRevisionId: number;
};

/**
 * Content a paragraph copy cannot carry: it names a part, a note, a comment
 * or a content control of the revised package, or a revision of its own.
 */
const PACKAGE_BOUND_TYPES: ReadonlySet<string> = new Set([
  "footnoteRef",
  "endnoteRef",
  "noteMarker",
  "drawing",
  "shape",
  "inlineSdt",
  "commentReference",
  "insertion",
  "deletion",
  "moveFrom",
  "moveTo",
]);

/** Whether verbatim or nested content carries nothing package-bound. */
const isSelfContained = (value: unknown, topLevel: boolean): boolean => {
  if (Array.isArray(value))
    return value.every((item) => isSelfContained(item, false));
  if (typeof value !== "object" || value === null) return true;
  const record = value as Record<string, unknown>;
  const type = record["type"];
  if (typeof type === "string") {
    if (PACKAGE_BOUND_TYPES.has(type)) return false;
    // A range boundary inside a field or link would be cut from its partner.
    if (!topLevel && RANGE_BOUNDARY_TYPES.has(type)) return false;
    if ("propertyChanges" in record && record["propertyChanges"] !== undefined)
      return false;
    if (
      "foldedListNumber" in record &&
      record["foldedListNumber"] !== undefined
    )
      return false;
    // A link the package resolves by relationship is written again by its
    // destination; one with no destination of its own cannot be.
    if (type === "hyperlink" && record["rId"] !== undefined) {
      if (typeof record["href"] !== "string") return false;
    }
  } else if (record["rId"] !== undefined) {
    return false;
  }
  for (const [key, child] of Object.entries(record)) {
    if (typeof child === "string") {
      if (key === "xml" && RELATIONSHIP_ATTRIBUTE.test(child)) return false;
      continue;
    }
    if (!isSelfContained(child, false)) return false;
  }
  return true;
};

/** A link copied by destination, without the revised package's relationship. */
const withoutRelationships = (
  item: DeepReadonly<ParagraphContent>,
): ParagraphContent => {
  const copy = writableCopy(item);
  const strip = (node: ParagraphContent): void => {
    if (node.type === "hyperlink") {
      delete node.rId;
      node.children.forEach(strip);
      return;
    }
    if (node.type === "inlineWrapper") node.content.forEach(strip);
  };
  strip(copy);
  return copy;
};

/**
 * Name each character style the copy refers to as the base package names the
 * imported style, or `false` when one of them is cleared on import: such a
 * paragraph is left to the passes that read the rebound revision.
 */
const restyled = (
  value: unknown,
  references: TargetStyleReferences | undefined,
): boolean => {
  if (Array.isArray(value))
    return value.every((item) => restyled(item, references));
  if (typeof value !== "object" || value === null) return true;
  const record = value as Record<string, unknown>;
  if (record["type"] === "run") {
    const formatting = record["formatting"] as TextFormatting | undefined;
    const styleId = formatting?.styleId;
    if (formatting !== undefined && styleId !== undefined) {
      if (references?.clearedStyleIds?.has(styleId) === true) return false;
      formatting.styleId = references?.styleIdMap.get(styleId) ?? styleId;
    }
  }
  return Object.values(record).every((child) => restyled(child, references));
};

/** Content a tracked insertion can hold: anything but a revision of its own. */
const isTrackedRunContent = (
  item: ParagraphContent,
): item is TrackedRunContent =>
  item.type !== "insertion" &&
  item.type !== "deletion" &&
  item.type !== "moveFrom" &&
  item.type !== "moveTo";

/**
 * The revised paragraph's content as a copy writes it, or `null` when the
 * paragraph holds what a copy cannot carry.
 */
const copiedContentOf = (
  paragraph: StoryParagraph,
  styleReferences: TargetStyleReferences | undefined,
): TrackedRunContent[] | null => {
  const content: TrackedRunContent[] = [];
  for (const item of paragraph.paragraph.content) {
    if (RANGE_BOUNDARY_TYPES.has(item.type)) continue;
    if (!isSelfContained(item, true)) return null;
    const copy = withoutRelationships(item);
    if (!isTrackedRunContent(copy) || !restyled(copy, styleReferences))
      return null;
    content.push(copy);
  }
  return content.length > 0 ? content : null;
};

/**
 * Whether every content child of the paragraph is this comparison's own
 * insertion: nothing of the base document stands in it. Its mark may be the
 * one it took over, as a paragraph added at the end of a cell takes the
 * cell's last mark. Moves are left alone, as their text answers to the text
 * they take away.
 */
const contentInsertedWhole = (
  { paragraph }: StoryParagraph,
  originalRevisionIdSeed: number,
): boolean =>
  paragraph.content.length > 0 &&
  paragraph.content.every(
    (item) =>
      item.type === "insertion" && item.info.id >= originalRevisionIdSeed,
  );

/** Whether the paragraph's mark is this comparison's own insertion. */
const markInserted = (
  { paragraph }: StoryParagraph,
  originalRevisionIdSeed: number,
): boolean =>
  paragraph.pPrMark?.kind === "ins" &&
  paragraph.pPrMark.info.id >= originalRevisionIdSeed;

/** The text a paragraph's leaves hold, as the comparison's operation wrote it. */
const writtenText = ({ leaves }: StoryParagraph): string =>
  leaves
    .map(({ node }) => {
      switch (node.type) {
        case "text":
          return node.text;
        case "tab":
          return "\t";
        case "break":
          return node.breakType === "page" ? "" : "\n";
        default:
          return "";
      }
    })
    .join("");

/**
 * The batch that writes each wholly inserted paragraph of the story as its
 * revised paragraph: the comparison's own text replaced outright by the
 * revised content, under one new revision, and the mark given the revised
 * mark's run properties.
 */
export const insertedParagraphContentOperations = ({
  document,
  story,
  target,
  revisionStamp,
  originalRevisionIdSeed,
  author,
  styleReferences,
}: InsertedParagraphContentOptions): InsertedParagraphContentResult => {
  const unchanged = {
    operations: [],
    nextRevisionId: revisionStamp.idSeed,
  } as const;
  const live = readStoryOf({ document, story });
  const revised = readStoryOf(target);
  // Accepting every change lines the story up with the revised one block for
  // block; a story that does not is left to the passes that report it.
  if (live.chains.length !== revised.chains.length) return unchanged;

  const copies: {
    paragraph: StoryParagraph;
    targetParagraph: StoryParagraph;
    /** `null` when the paragraph holds what a copy cannot carry. */
    content: TrackedRunContent[] | null;
  }[] = [];
  for (const [index, chain] of live.chains.entries()) {
    const targetChain = revised.chains[index];
    const paragraph = chain.length === 1 ? chain[0] : undefined;
    const targetParagraph =
      targetChain?.length === 1 ? targetChain[0] : undefined;
    if (paragraph === undefined || targetParagraph === undefined) continue;
    if (!contentInsertedWhole(paragraph, originalRevisionIdSeed)) continue;
    const targetBlock = target.snapshot.blocks.find(
      ({ id }) => id === targetParagraph.paraId,
    );
    if (targetBlock?.text !== writtenText(paragraph)) continue;
    copies.push({
      paragraph,
      targetParagraph,
      content: copiedContentOf(targetParagraph, styleReferences),
    });
  }
  if (copies.length === 0) return unchanged;

  const operations: DocumentOp[] = [];
  let current = readModel(document);
  let nextRevisionId = revisionStamp.idSeed;
  /** Apply one edit to the copy and keep it; a refused one is left out. */
  const emit = (op: ReplaceInlineOp | SetParagraphPropsOp): void => {
    const demand = revisionIdDemand(current, op);
    if (demand.isErr()) return;
    const newIds: NewIds | undefined =
      demand.value === 0
        ? undefined
        : {
            revision: Array.from(
              { length: demand.value },
              (_, offset) => nextRevisionId + offset,
            ),
          };
    const written = newIds === undefined ? op : { ...op, newIds };
    const applied = applyDocumentOp(current, written);
    if (applied.isErr()) return;
    current = applied.value.document;
    operations.push(written);
    nextRevisionId += demand.value;
  };
  for (const { paragraph, targetParagraph, content } of copies) {
    const blockId = paragraph.paraId;
    // The mark's own run properties, which the list number shows in: a mark
    // the comparison inserted is its own to state.
    const revisedMark = targetParagraph.paragraph.formatting?.runProperties;
    const markProperties =
      revisedMark === undefined
        ? null
        : writableCopy<TextFormatting>(revisedMark);
    if (
      markInserted(paragraph, originalRevisionIdSeed) &&
      restyled({ type: "run", formatting: markProperties }, styleReferences) &&
      canonicalJson(markProperties) !==
        canonicalJson(paragraph.paragraph.formatting?.runProperties ?? null)
    )
      emit({
        type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_PROPS,
        story,
        blockId,
        patch: { runProperties: markProperties },
      });
    if (content === null) continue;
    // The comparison's own text gives way to the revised content as one new
    // insertion; a paragraph the operation refuses keeps its text.
    const insertionId = nextRevisionId++;
    const before = operations.length;
    emit({
      type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
      story,
      blockId,
      expected: writableCopy<ParagraphContent[]>(paragraph.paragraph.content),
      content: [
        {
          type: "insertion",
          info: { id: insertionId, author, date: revisionStamp.date },
          content,
        },
      ],
    });
    if (operations.length === before) nextRevisionId = insertionId;
  }
  return { operations, nextRevisionId };
};
