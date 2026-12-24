/** Semantic comment definitions and anchors, with narrow exact-state inverses. */
import { panic, Result } from "better-result";

import { locksContent } from "../model/contentControlLock";
import {
  type BlockContent,
  type Comment,
  COMMENT_PART_RELATIONSHIPS,
  type Document,
  type DocumentBody,
  MAX_REVISION_ID,
  type Paragraph,
  type ParagraphContent,
  type PreservedChild,
  preservedChildGap,
  setDocumentBodyComments,
  type Table,
  type TrackedChangeInfo,
} from "../model/document";
import { maxOf } from "../model/extremes";
import { paragraphMarkRecords } from "../model/paragraphMarkRecords";
import {
  type PreservedCommentRangeMarker,
  preservedCommentRangeMarker,
} from "../xml/preservedCommentRangeMarkers";
import {
  blockListAt,
  descendBlockList,
  type ParagraphLocation,
  replaceParagraphs,
  sameBlockList,
  storyParagraphs,
} from "./blocks";
import {
  captureCommentBoundaries,
  restoreCommentBoundaries,
  withoutCommentBoundaries,
} from "./commentBoundaries";
import { contractViolation } from "./contract";
import { sharedSpaceIds } from "./editorIntentCensus";
import type { DocumentEdit } from "./edits";
import { structurallyEqual } from "./equality";
import { gapBeforeAll, gapOf, ZERO_WIDTH_DEFAULTS } from "./gaps";
import { canonicalDeferredGroups } from "./identity";
import { freshLeasedIds, ID_LEASE_KINDS, type IdLease } from "./idLease";
import {
  IDENTITY_SPACES,
  identityKeysIn,
  idKey,
  isParaId,
  packageIdentityKeys,
} from "./ids";
import {
  alikeDepth,
  asParagraphContent,
  childNodes,
  type CommentAnchorCarrier,
  compareGaps,
  coversContent,
  type Gap,
  type InlineNode,
  isCommentAnchor,
  isEmptyContainer,
  isEmptyRecord,
  isParagraphContent,
  type LeafSpan,
  leafSpans,
  mergeAlike,
  nestedRecords,
  rebuildNode,
  spanningRecords,
} from "./leaves";
import { cloneModel } from "./modelClone";
import { isInlineContainer, isRangeBoundary, paragraphLength } from "./offsets";
import { findStoryParagraph } from "./paragraphLocator";
import { applyFormattingPatch } from "./patch";
import { blockFollower } from "./rangeBoundaries";
import {
  DOCUMENT_OP_REFUSAL_REASONS,
  DocumentOpRefusal,
  type DocumentOpRefusalReason,
} from "./refusal";
import type { ApplyOps } from "./resolve";
import {
  isAddedRevision,
  isRemovedRevisionNode,
  isTrackedWrapper,
} from "./review";
import {
  contentOutsideTextBoxes,
  documentStories,
  findStoryBody,
  sameStory,
  storyBody,
} from "./stories";
import {
  locateThroughTextBoxes,
  paragraphsThroughTextBoxes,
} from "./textBoxRouting";
import {
  type CommentOp,
  type CommentState,
  type CreateCommentOp,
  type DeleteCommentOp,
  type DeleteRangeOp,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type InlineSlice,
  type NewIds,
  OP_STORIES,
  type OpStory,
  type RestoreCommentStateOp,
  type TextPosition,
} from "./types";

const fail = (
  op: CommentOp,
  message: string,
  reason: DocumentOpRefusalReason = DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
) => Result.err(new DocumentOpRefusal({ opType: op.type, reason, message }));
const validId = (id: number): boolean =>
  Number.isInteger(id) && id >= 0 && id <= MAX_REVISION_ID;
const anchorId = (node: InlineNode): number | undefined => {
  switch (node.type) {
    case "commentRangeStart":
    case "commentRangeEnd":
    case "commentReference":
      return node.id;
    default:
      return undefined;
  }
};
type StoryBodyContent = Pick<Document["package"]["document"], "content">;

/**
 * What a paragraph adds to its story's comment anchors, read off its own
 * content: its anchors, where its text starts and ends, and the bodies of
 * its text boxes, each in leaf order.
 */
export type ParagraphAnchorFacts = {
  anchors: readonly LeafSpan[];
  start: Gap;
  end: Gap;
  textBoxes: readonly BlockContent[][];
};

/** How the anchor walks read a paragraph's facts. */
export type ParagraphAnchorReader = (
  paragraph: Paragraph,
) => ParagraphAnchorFacts;

/** A paragraph's facts, read from every leaf of it. */
export const freshParagraphAnchorFacts: ParagraphAnchorReader = (paragraph) => {
  const spans = leafSpans(paragraph.content);
  const anchors: LeafSpan[] = [];
  const textBoxes: BlockContent[][] = [];
  for (const span of spans) {
    if (isCommentAnchor(span.node)) anchors.push(span);
    if (span.node.type === "shape" && span.node.shape.textBody !== undefined)
      textBoxes.push(span.node.shape.textBody.content);
  }
  return {
    anchors,
    start: spans.at(0)?.before ?? { offset: 0, zeroWidthBefore: 0 },
    end: spans.at(-1)?.after ?? { offset: 0, zeroWidthBefore: 0 },
    textBoxes,
  };
};

/**
 * A paragraph's facts, read once per paragraph object. A package's
 * paragraphs are never changed in place: an edit replaces the paragraphs it
 * changes and keeps the rest, so a kept paragraph's facts still hold.
 */
const keptParagraphAnchorFacts: ParagraphAnchorReader = (() => {
  const known = new WeakMap<Paragraph, ParagraphAnchorFacts>();
  return (paragraph) => {
    const cached = known.get(paragraph);
    if (cached !== undefined) return cached;
    const facts = freshParagraphAnchorFacts(paragraph);
    known.set(paragraph, facts);
    return facts;
  };
})();

/** A story's body, then the bodies of the text boxes in it, depth first in document order. */
const storyBodiesIncludingTextBoxes = (
  body: StoryBodyContent,
  facts: ParagraphAnchorReader,
): StoryBodyContent[] => {
  const bodies = [body];
  const visit = (blocks: readonly BlockContent[]): void => {
    for (const block of blocks) {
      switch (block.type) {
        case "paragraph":
          for (const content of facts(block).textBoxes)
            bodies.push(...storyBodiesIncludingTextBoxes({ content }, facts));
          break;
        case "table":
          for (const row of block.rows)
            for (const cell of row.cells) visit(cell.content);
          break;
        case "blockSdt":
        case "blockCustomXml":
          visit(block.content);
          break;
        case "preservedBlock":
        case "bookmarkStart":
        case "bookmarkEnd":
        case "commentRangeStart":
        case "commentRangeEnd":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          break;
        default: {
          const unhandled: never = block;
          return unhandled;
        }
      }
    }
  };
  visit(body.content);
  return bodies;
};
export type StoryAnchorSpan = LeafSpan & {
  story: OpStory;
  blockId: string;
  /** A range marker that stands between blocks rather than in a paragraph. */
  betweenBlocks?: true;
};
type BlockCommentBoundary = Extract<
  BlockContent,
  { type: "commentRangeStart" } | { type: "commentRangeEnd" }
>;

/**
 * Markers between blocks placed at the end of the paragraph before them,
 * rather than at the start of the one after.
 */
const trailingBoundaries = new WeakSet<StoryAnchorSpan>();

/** Where a reply's marker goes: a gap, and the thread's marker beside it. */
type ThreadGap = {
  gap: Gap;
  leaf: StoryAnchorSpan;
  side: "after" | "before";
};

/** `content` inside copies of `records`, outermost first. */
const contentWithin = (
  records: readonly InlineNode[],
  content: ParagraphContent[],
): ParagraphContent[] => {
  let nested: InlineNode[] = content;
  for (const record of records.toReversed())
    nested = [rebuildNode(record, nested)];
  return asParagraphContent(nested);
};

/**
 * A comment's marker as a slice that lands inside the hyperlinks, content
 * controls and wrappers running across its position: a control cut in two is
 * two controls, each showing the whole value it is bound to. A tracked change
 * is cut, and its second piece named by a new id, unless one of these stands
 * in it: a review decision made at the same time sees the cut by that id.
 */
const sliceWithinContainers = (
  document: Document,
  at: TextPosition,
  content: ParagraphContent[],
): InlineSlice => {
  const items = findStoryParagraph(storyBody(document, at.story), at.blockId)
    ?.paragraph.content;
  const across =
    items === undefined
      ? []
      : spanningRecords(
          items,
          [gapOf(items, at, ZERO_WIDTH_DEFAULTS.INSERTION)],
          0,
          1,
        );
  const kept = across.findLastIndex(
    (node) =>
      isParagraphContent(node) &&
      isInlineContainer(node) &&
      !isTrackedWrapper(node),
  );
  const containers = across.slice(0, kept + 1);
  return {
    content: contentWithin(containers, content),
    openStart: containers.length,
    openEnd: containers.length,
  };
};

type SliceBesideMarkerOptions = {
  document: Document;
  at: TextPosition;
  content: ParagraphContent[];
  /** The thread's marker at the gap, as the document read before any insertion. */
  leaf: LeafSpan;
  side: "after" | "before";
};

/**
 * A reply's marker as a slice that lands beside the thread's marker at the
 * gap, inside the records holding that marker: a reply cuts no hyperlink,
 * content control or wrapper its thread's marker stands in. Its open end on
 * the marker's side continues every record holding the marker; the other
 * continues those that run across the gap.
 */
const sliceBesideMarker = ({
  document,
  at,
  content,
  leaf,
  side,
}: SliceBesideMarkerOptions): InlineSlice => {
  const paragraph = storyParagraphs(storyBody(document, at.story)).find(
    ({ paragraph: candidate }) =>
      idKey(candidate.paraId ?? "") === idKey(at.blockId),
  )?.paragraph;
  const gap = gapBeforeAll(at);
  const across =
    paragraph === undefined
      ? 0
      : spanningRecords(paragraph.content, [gap], 0, 1).length;
  const holding = leaf.ancestors;
  return {
    content: contentWithin(holding, content),
    openStart: side === "after" ? holding.length : across,
    openEnd: side === "after" ? across : holding.length,
  };
};

type StoryAnchorWalk = {
  anchors: StoryAnchorSpan[];
  /**
   * How many of the first anchors are range markers between blocks that
   * waited for the first paragraph, or undefined when there is none.
   */
  heldForFirstParagraph: number | undefined;
  /** How many of the last anchors are markers held past the last paragraph. */
  heldToEnd: number;
};

const positionedCommentRanges = (
  children: readonly PreservedChild[] | undefined,
  childCount: number,
) => {
  if (children === undefined || children.length === 0) return undefined;
  const positions = new Map<number, PreservedCommentRangeMarker[]>();
  for (const child of children) {
    const marker = preservedCommentRangeMarker(child);
    if (marker === undefined) continue;
    const index = preservedChildGap(child, childCount);
    const at = positions.get(index);
    if (at === undefined) positions.set(index, [marker]);
    else at.push(marker);
  }
  return positions;
};

/** Read table and row boundaries at their source gaps, then the adjacent cell content. */
const walkTableCommentContent = (
  table: Table,
  walk: (blocks: readonly BlockContent[], row?: Table["rows"][number]) => void,
): void => {
  const tableRanges = positionedCommentRanges(
    table.preserved?.children,
    table.rows.length,
  );
  for (const [rowIndex, row] of table.rows.entries()) {
    const beforeRow = tableRanges?.get(rowIndex);
    if (beforeRow !== undefined) walk(beforeRow);
    const rowRanges = positionedCommentRanges(
      row.preserved?.children,
      row.cells.length,
    );
    for (const [cellIndex, cell] of row.cells.entries()) {
      const beforeCell = rowRanges?.get(cellIndex);
      if (beforeCell !== undefined) walk(beforeCell);
      walk(cell.content, row);
    }
    const afterCells = rowRanges?.get(row.cells.length);
    if (afterCells !== undefined) walk(afterCells);
  }
  const afterRows = tableRanges?.get(table.rows.length);
  if (afterRows !== undefined) walk(afterRows);
};

/**
 * A story's comment anchors in document order. A range marker between blocks
 * is one of them, placed at the edge of the text beside it: a start at the
 * front of the next paragraph, an end at the back of the one before.
 */
const storyAnchors = (
  story: OpStory,
  body: StoryBodyContent,
  facts: ParagraphAnchorReader,
): StoryAnchorWalk => {
  const anchors: StoryAnchorSpan[] = [];
  let heldForFirstParagraph: number | undefined;
  let waiting: BlockCommentBoundary[] = [];
  let previous: { blockId: string; end: Gap } | undefined;
  const boundary = (
    node: BlockCommentBoundary,
    blockId: string,
    gap: Gap,
  ): StoryAnchorSpan => ({
    node,
    ancestors: [],
    before: gap,
    after: gap,
    story,
    blockId,
    betweenBlocks: true,
  });
  const walk = (blocks: readonly BlockContent[]): void => {
    for (const block of blocks) {
      switch (block.type) {
        case "paragraph": {
          const blockId = block.paraId ?? "";
          const { anchors: own, start, end } = facts(block);
          heldForFirstParagraph ??= waiting.length;
          for (const node of waiting)
            anchors.push(boundary(node, blockId, start));
          waiting = [];
          for (const span of own) anchors.push({ story, blockId, ...span });
          previous = { blockId, end };
          break;
        }
        case "table":
          walkTableCommentContent(block, walk);
          break;
        case "blockSdt":
        case "blockCustomXml":
          walk(block.content);
          break;
        case "commentRangeStart":
          waiting.push(block);
          break;
        case "commentRangeEnd":
          if (previous === undefined) waiting.push(block);
          else {
            const span = boundary(block, previous.blockId, previous.end);
            trailingBoundaries.add(span);
            anchors.push(span);
          }
          break;
        case "preservedBlock":
        case "bookmarkStart":
        case "bookmarkEnd":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          break;
        default: {
          const unhandled: never = block;
          return unhandled;
        }
      }
    }
  };
  walk(body.content);
  // Markers after the story's last paragraph close on its end.
  for (const node of waiting) {
    const span = boundary(
      node,
      previous?.blockId ?? "",
      previous?.end ?? { offset: 0, zeroWidthBefore: 0 },
    );
    if (previous !== undefined) trailingBoundaries.add(span);
    anchors.push(span);
  }
  return { anchors, heldForFirstParagraph, heldToEnd: waiting.length };
};

/**
 * Every comment anchor of a document, story by story, each story's text
 * boxes after its body. `facts` is for comparing the kept reading with a
 * fresh one.
 */
export const commentAnchorsIn = (
  document: Document,
  facts: ParagraphAnchorReader = keptParagraphAnchorFacts,
): StoryAnchorSpan[] => {
  const anchors: StoryAnchorSpan[] = [];
  for (const story of documentStories(document)) {
    for (const body of storyBodiesIncludingTextBoxes(
      storyBody(document, story),
      facts,
    ))
      anchors.push(...storyAnchors(story, body, facts).anchors);
  }
  return anchors;
};

const anchorsIn = (document: Document): StoryAnchorSpan[] =>
  commentAnchorsIn(document);

/** Stands between a block list's own anchors and those of its text boxes. */
const TEXT_BOXES_FOLLOW = "textBoxes";
/** A block list with no paragraph: its markers attach to the blocks around it. */
const NO_PARAGRAPH = "noParagraph";
/** Ends the markers that wait for a block list's first paragraph. */
const FIRST_PARAGRAPH = "firstParagraph";
/** Starts the markers held past a block list's last paragraph. */
const HELD_PAST_LAST_PARAGRAPH = "heldPastLastParagraph";

/**
 * What a run of a story's blocks adds to the document's comment anchors, as
 * {@link commentDocumentIssue} reads them: each anchor's kind and id in
 * document order, those of the run's own blocks, then those of the text
 * boxes inside them. A range marker between blocks attaches to a paragraph
 * beside it, which may lie outside the run, so the sequence also marks which
 * markers wait for the run's first paragraph and which are held past its
 * last, or that it has no paragraph. Two runs alike here leave the issue as
 * it was when one replaces the other in the same story, whatever blocks
 * surround it.
 */
export const commentAnchorSequence = (
  blocks: readonly BlockContent[],
): string[] => {
  const facts = keptParagraphAnchorFacts;
  const [own, ...textBoxes] = storyBodiesIncludingTextBoxes(
    { content: [...blocks] },
    facts,
  );
  const sequenceOf = (body: StoryBodyContent | undefined): string[] => {
    if (body === undefined) return [];
    const { anchors, heldForFirstParagraph, heldToEnd } = storyAnchors(
      OP_STORIES.MAIN,
      body,
      facts,
    );
    const entries = anchors.map(
      ({ node }) => `${node.type}:${String(anchorId(node))}`,
    );
    if (heldForFirstParagraph === undefined) return [NO_PARAGRAPH, ...entries];
    const held = entries.length - heldToEnd;
    return [
      ...entries.slice(0, heldForFirstParagraph),
      FIRST_PARAGRAPH,
      ...entries.slice(heldForFirstParagraph, held),
      HELD_PAST_LAST_PARAGRAPH,
      ...entries.slice(held),
    ];
  };
  return [
    ...sequenceOf(own),
    TEXT_BOXES_FOLLOW,
    ...textBoxes.flatMap(sequenceOf),
  ];
};

/** A comment, the comments it replies to and the replies under it. */
const threadIds = (document: Document, id: number): number[] => {
  const comments = document.package.document.comments ?? [];
  const parentOf = new Map(
    comments.map((comment) => [comment.id, comment.parentId]),
  );
  let root = id;
  const seen = new Set<number>();
  while (!seen.has(root)) {
    seen.add(root);
    const parent = parentOf.get(root);
    if (parent === undefined || !parentOf.has(parent)) break;
    root = parent;
  }
  const thread = [root];
  for (let index = 0; index < thread.length; index += 1) {
    for (const comment of comments)
      if (comment.parentId === thread[index] && !thread.includes(comment.id))
        thread.push(comment.id);
  }
  return thread;
};

/**
 * Whether some marker between blocks of the comments `ids` owns has no
 * address an inverse could put it back by: one in a text box, or one whose
 * block list holds no paragraph.
 */
const hasUnaddressedBoundary = (
  document: Document,
  ids: ReadonlySet<number>,
): boolean => {
  const between = anchorsIn(document).filter(
    ({ betweenBlocks, node }) =>
      betweenBlocks === true && ids.has(anchorId(node) ?? -1),
  ).length;
  return (
    between > 0 && captureCommentBoundaries(document, ids)?.length !== between
  );
};

/** The paragraphs that address a state's markers between blocks. */
const boundaryNeighbours = (
  document: Document,
  ids: ReadonlySet<number>,
): CommentState["anchors"] =>
  (captureCommentBoundaries(document, ids) ?? []).flatMap(
    ({ story, blockId }) => {
      const paragraph = storyParagraphs(storyBody(document, story)).find(
        ({ paragraph: value }) => idKey(value.paraId ?? "") === idKey(blockId),
      )?.paragraph;
      return paragraph === undefined
        ? []
        : [{ story, blockId, content: paragraph.content }];
    },
  );

/**
 * Every leaf of a story with its comment range markers between blocks, in
 * order. `standing` keeps only the markers of inserted rows, `original`
 * none of their content.
 */
const storyCoverageNodes = (
  body: Pick<Document["package"]["document"], "content">,
  replacement?: { paragraph: Paragraph; spans: readonly LeafSpan[] },
  rows: "source" | "standing" | "original" = "source",
): { node: InlineNode; ancestors?: readonly InlineNode[] }[] => {
  const out: { node: InlineNode; ancestors?: readonly InlineNode[] }[] = [];
  const walk = (
    blocks: readonly BlockContent[],
    scope: "all" | "markers" | "none" = "all",
  ): void => {
    if (scope === "none") return;
    for (const block of blocks) {
      switch (block.type) {
        case "paragraph":
          for (const leaf of block === replacement?.paragraph
            ? replacement.spans
            : leafSpans(block.content))
            if (scope === "all" || isCommentAnchor(leaf.node)) out.push(leaf);
          break;
        case "table":
          walkTableCommentContent(block, (content, row) => {
            if (row?.structuralChange?.type !== "tableRowInsertion")
              return walk(content, scope);
            switch (rows) {
              case "source":
                return walk(content, scope);
              case "standing":
                return walk(content, "markers");
              case "original":
                return walk(content, "none");
              default:
                rows satisfies never;
                return panic("Unknown row view.");
            }
          });
          break;
        case "blockSdt":
        case "blockCustomXml":
          walk(block.content, scope);
          break;
        case "commentRangeStart":
        case "commentRangeEnd":
          out.push({ node: block });
          break;
        case "preservedBlock":
        case "bookmarkStart":
        case "bookmarkEnd":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          break;
        default: {
          const unhandled: never = block;
          return unhandled;
        }
      }
    }
  };
  walk(body.content);
  return out;
};

/** Source occurrences, including atomic field results and reused record objects. */
export const sourceCommentAnchorsIn = (
  document: Document,
): readonly CommentAnchorCarrier[] =>
  documentStories(document).flatMap((story) =>
    storyCommentAnchors(document, story),
  );

type StoryCommentAnchor = {
  anchor: CommentAnchorCarrier;
  /** Whether it stands in a pending insertion or move destination. */
  added: boolean;
};

/**
 * The comment anchors one story holds, text boxes drawn there and field
 * results included; `rows` as `storyCoverageNodes` reads inserted rows.
 */
const storyCommentAnchorEntries = (
  document: Document,
  story: OpStory,
  rows: "source" | "original",
): StoryCommentAnchor[] => {
  const anchors: StoryCommentAnchor[] = [];
  const visit = (node: InlineNode, added: boolean): void => {
    const inside = added || isAddedRevision(node);
    if (isCommentAnchor(node)) anchors.push({ anchor: node, added: inside });
    for (const child of nestedRecords(node) ?? []) visit(child, inside);
    if (node.type === "shape" && node.shape.textBody !== undefined)
      for (const entry of storyCoverageNodes(
        node.shape.textBody,
        undefined,
        rows,
      ))
        visit(
          entry.node,
          inside || (entry.ancestors ?? []).some(isAddedRevision),
        );
  };
  for (const { node, ancestors } of storyCoverageNodes(
    storyBody(document, story),
    undefined,
    rows,
  ))
    visit(node, (ancestors ?? []).some(isAddedRevision));
  return anchors;
};

/** The comment anchors one story holds, text boxes drawn there included. */
export const storyCommentAnchors = (
  document: Document,
  story: OpStory,
): CommentAnchorCarrier[] =>
  storyCommentAnchorEntries(document, story, "source").map(
    ({ anchor }) => anchor,
  );

/** Opening markers with no matching end in the same paragraph. */
const openSplitCommentIds = (paragraph: Paragraph): Set<number> => {
  const starts = new Set<number>();
  const ends = new Set<number>();
  for (const { node } of leafSpans(paragraph.content)) {
    if (node.type === "commentRangeStart") starts.add(node.id);
    if (node.type === "commentRangeEnd") ends.add(node.id);
  }
  for (const id of ends) starts.delete(id);
  return starts;
};

/**
 * An insertion in accepted text goes before a comment that opens there. If
 * struck content separates that opening from the source caret, put the new
 * text before the marker while leaving the original range intact for review.
 */
export const commentOpeningAtAcceptedCaret = (
  paragraph: Paragraph,
  caret: Gap,
): Gap | undefined => {
  const spans = leafSpans(paragraph.content);
  const beforeCaret = spans.findLastIndex(
    ({ before }) => compareGaps(before, caret) < 0,
  );
  const ended = new Set<number>();
  let crossedRemoval = false;
  let opening: Gap | undefined;
  for (let index = beforeCaret; index >= 0; index -= 1) {
    const span = spans[index];
    if (span === undefined) break;
    const { node, before, after, ancestors } = span;
    if (node.type === "commentRangeEnd") ended.add(node.id);
    else if (node.type === "commentRangeStart") {
      if (crossedRemoval && !ended.has(node.id)) opening = before;
    } else if (before.offset !== after.offset) {
      if (!ancestors.some(isRemovedRevisionNode)) break;
      crossedRemoval = true;
    }
  }
  return opening;
};

type BlockCommentRetirement = {
  commentIds: number[];
  /** The block's whole source range, reaching around its markers. */
  from: TextPosition;
  to: TextPosition;
};

/**
 * Range threads opened in `blockId` whose covered content continues
 * elsewhere and whose reference mark the block holds, with the range a
 * replacement retiring them takes: the block whole, so it takes each mark
 * (`commentsKeepingReferences`). Undefined when none.
 */
export const blockCommentRetirement = (
  document: Document,
  story: OpStory,
  blockId: string,
): BlockCommentRetirement | undefined => {
  const located = locateThroughTextBoxes(document, story, blockId);
  if (located === undefined) return undefined;
  const { location } = located;
  const starts = openSplitCommentIds(location.paragraph);
  const list = blockListAt(
    storyBody(document, located.story).content,
    location.list,
  );
  const follower = blockFollower(list, location.index);
  if (follower.block?.type === "paragraph")
    for (const { node } of leafSpans(follower.block.content)) {
      if (node.type === "commentRangeEnd") {
        starts.delete(node.id);
        continue;
      }
      if (
        isEmptyRecord(node) ||
        (isParagraphContent(node) && isRangeBoundary(node))
      )
        continue;
      break;
    }
  if (starts.size === 0) return undefined;
  const { paragraph } = location;
  const from = { story, blockId, offset: 0, zeroWidthBefore: 0 };
  const to = {
    story,
    blockId,
    ...gapOf(
      paragraph.content,
      { offset: paragraphLength(paragraph) },
      ZERO_WIDTH_DEFAULTS.AFTER_ALL,
    ),
  };
  const check = keepingReferences({
    paragraphs: [{ paragraph }],
    from,
    to,
    ids: [...starts],
  });
  if (check.type === "unresolved")
    return panic("A located block resolves as a range of its own.");
  const kept = new Set(check.kept);
  const commentIds = [...starts].filter((id) => !kept.has(id));
  return commentIds.length === 0 ? undefined : { commentIds, from, to };
};

type OwnedAnchor = {
  node: CommentAnchorCarrier;
  /** Whether the replaced range takes the anchor. */
  selected: boolean;
  /** Whether a pending deletion holds it: no edit, nor accepting, takes it. */
  struck: boolean;
};

type LeafAnchor = {
  anchor: CommentAnchorCarrier;
  struck: boolean;
  /** Whether a field result holds it: it stands and goes with the field. */
  nested: boolean;
};

/** The comment anchors a leaf is or, as a field, holds in its result. */
const leafAnchors = (node: InlineNode, struck: boolean): LeafAnchor[] => {
  if (isCommentAnchor(node)) return [{ anchor: node, struck, nested: false }];
  const nested: LeafAnchor[] = [];
  const visit = (record: InlineNode, inside: boolean): void => {
    const removed = inside || isRemovedRevisionNode(record);
    if (isCommentAnchor(record))
      nested.push({ anchor: record, struck: removed, nested: true });
    for (const child of nestedRecords(record) ?? []) visit(child, removed);
  };
  for (const child of nestedRecords(node) ?? []) visit(child, struck);
  return nested;
};

type BlockEnd = Pick<TextPosition, "blockId" | "offset" | "zeroWidthBefore">;

type OwnedAnchorsOptions = {
  /** The story's paragraphs, in order. */
  paragraphs: readonly { paragraph: Paragraph }[];
  from: BlockEnd;
  to: BlockEnd;
  ids: readonly number[];
};

/**
 * The anchors of comments `ids` names, in story order; undefined when an
 * end's block is not in `paragraphs`. A reversed range takes none.
 */
const ownedAnchors = ({
  paragraphs,
  from,
  to,
  ids,
}: OwnedAnchorsOptions): OwnedAnchor[] | undefined => {
  const owned = new Set(ids);
  const first = paragraphs.findIndex(
    ({ paragraph }) => idKey(paragraph.paraId ?? "") === idKey(from.blockId),
  );
  const last = paragraphs.findIndex(
    ({ paragraph }) => idKey(paragraph.paraId ?? "") === idKey(to.blockId),
  );
  const firstParagraph = first < 0 ? undefined : paragraphs[first]?.paragraph;
  if (firstParagraph === undefined || last < 0) return undefined;
  // The range's own ends: an unnamed start stands after the zero-width
  // leaves at its offset, as the deletion's does.
  const fromGap = gapOf(
    firstParagraph.content,
    from,
    ZERO_WIDTH_DEFAULTS.AFTER_ALL,
  );
  const toGap = gapBeforeAll(to);
  return paragraphs.flatMap(({ paragraph }, index) =>
    leafSpans(paragraph.content).flatMap(({ node, before, after, ancestors }) =>
      leafAnchors(node, ancestors.some(isRemovedRevisionNode)).flatMap(
        ({ anchor, struck }) =>
          owned.has(anchor.id)
            ? [
                {
                  node: anchor,
                  struck,
                  selected:
                    index >= first &&
                    index <= last &&
                    (index !== first || compareGaps(fromGap, before) <= 0) &&
                    (index !== last || compareGaps(after, toGap) <= 0),
                },
              ]
            : [],
      ),
    ),
  );
};

type ReferenceCheck =
  { type: "unresolved" } | { type: "resolved"; kept: number[] };

/**
 * The comments of `ids` whose reference mark the replaced range does not
 * take: a replacement retires a comment whole only with the mark it shows
 * at, so naming any other is a caller error. A mark a pending deletion
 * holds stays with it; one a field result holds goes with the field. A
 * range that does not resolve is left for the compile to refuse for that
 * reason.
 */
export const commentsKeepingReferences = (
  document: Document,
  from: TextPosition,
  to: TextPosition,
  ids: readonly number[],
): ReferenceCheck => {
  const body = findStoryBody(document, from.story);
  return body === undefined || !sameStory(from.story, to.story)
    ? { type: "unresolved" }
    : keepingReferences({ paragraphs: storyParagraphs(body), from, to, ids });
};

const keepingReferences = (options: OwnedAnchorsOptions): ReferenceCheck => {
  const anchors = ownedAnchors(options);
  if (anchors === undefined) return { type: "unresolved" };
  const taken = new Set(
    anchors.flatMap(({ node, selected, struck }) =>
      selected && !struck && node.type === "commentReference" ? [node.id] : [],
    ),
  );
  return {
    type: "resolved",
    kept: [...new Set(options.ids)].filter((id) => !taken.has(id)),
  };
};

/**
 * Tracked deletions of the anchors of comments `ids` that still stand in
 * `story`, newest first: once a replacement's deletion holds what it took,
 * these are the ones outside it. An anchor a pending deletion holds already
 * shows deleted; one in a field result goes only with the field.
 */
export const standingAnchorDeletions = (
  document: Document,
  story: OpStory,
  ids: readonly number[],
): DeleteRangeOp[] => {
  // A replacement naming no comment is the common case: no story walk.
  if (ids.length === 0) return [];
  const owned = new Set(ids);
  return storyParagraphs(storyBody(document, story))
    .flatMap(({ paragraph }) =>
      leafSpans(paragraph.content).flatMap(
        ({ node, before, after, ancestors }): DeleteRangeOp[] =>
          leafAnchors(node, ancestors.some(isRemovedRevisionNode)).flatMap(
            ({ anchor, struck, nested }): DeleteRangeOp[] =>
              !owned.has(anchor.id) || struck || nested
                ? []
                : [
                    {
                      type: DOCUMENT_OP_TYPES.DELETE_RANGE,
                      from: {
                        story,
                        blockId: paragraph.paraId ?? "",
                        ...before,
                      },
                      to: { story, blockId: paragraph.paraId ?? "", ...after },
                      deletesCommentAnchors: [anchor.id],
                    },
                  ],
          ),
      ),
    )
    .toReversed();
};

/**
 * The comments whose range markers are all a deletion holds, bare or in
 * transparent wrappers; undefined when it holds anything that shows.
 */
const onlyRangeMarkersIn = (
  nodes: readonly InlineNode[],
): number[] | undefined => {
  const ids: number[] = [];
  for (const node of nodes) {
    if (node.type === "commentRangeStart" || node.type === "commentRangeEnd") {
      ids.push(node.id);
      continue;
    }
    const held =
      node.type === "inlineWrapper"
        ? onlyRangeMarkersIn(node.content)
        : undefined;
    if (held === undefined) return undefined;
    ids.push(...held);
  }
  return ids.length === 0 ? undefined : ids;
};

type MarkerDeletionsDecidedWithOptions = {
  document: Document;
  story: OpStory;
  body: DocumentBody;
  paragraphs: readonly ParagraphLocation[];
  ids: ReadonlySet<number>;
};

/**
 * The deletions holding only range markers of comments whose reference marks
 * the deletions `ids` names hold. Retiring a comment strikes its markers
 * outside the replaced range on their own; such a record shows nothing, so
 * no reader lists it, and it is decided with the mark. The comments both
 * records name link them, in an opened file too.
 *
 * A record marking two comments waits until no pending deletion holds either
 * mark, and for a comment that stands, until one of its range ends does, so
 * accepting takes no range whole. One another suggestion holds stays, as does
 * one in a content-locked control: the lock would refuse the whole decision.
 */
export const markerDeletionsDecidedWith = ({
  document,
  story,
  body,
  paragraphs,
  ids,
}: MarkerDeletionsDecidedWithOptions): number[] => {
  if ((document.package.document.comments ?? []).length === 0) return [];
  // The suggestions deciding each comment's mark; undefined is none.
  const decided = new Map<number, Set<string | undefined>>();
  // The comments whose marks a pending deletion or move source still holds.
  const pending = new Set<number>();
  const standingRanges = new Set<number>();
  const markers: { info: TrackedChangeInfo; comments: number[] }[] = [];
  // `owners` names what decides the deletions around a node, and is
  // undefined once a deletion or a move's source around it stays pending:
  // that keeps what it holds struck.
  const visit = (
    nodes: readonly InlineNode[],
    owners: readonly (string | undefined)[] | undefined,
    locked: boolean,
  ): void => {
    for (const node of nodes) {
      if (node.type === "run") continue;
      if (node.type === "commentReference") {
        if (owners === undefined) pending.add(node.id);
        if (owners === undefined || owners.length === 0) continue;
        const known = decided.get(node.id) ?? new Set();
        for (const owner of owners) known.add(owner);
        decided.set(node.id, known);
        continue;
      }
      if (
        node.type === "commentRangeStart" ||
        node.type === "commentRangeEnd"
      ) {
        if (owners?.length === 0) standingRanges.add(node.id);
        continue;
      }
      if (node.type !== "deletion") {
        const struck = node.type === "moveFrom" && !ids.has(node.info.id);
        visit(
          nestedRecords(node) ?? [],
          struck ? undefined : owners,
          locked ||
            (node.type === "inlineSdt" && locksContent(node.properties.lock)),
        );
        continue;
      }
      const comments = onlyRangeMarkersIn(node.content);
      if (comments !== undefined) {
        if (!locked && !ids.has(node.info.id))
          markers.push({ info: node.info, comments });
        continue;
      }
      visit(
        node.content,
        owners !== undefined && ids.has(node.info.id)
          ? [...owners, node.info.suggestionId]
          : undefined,
        locked,
      );
    }
  };
  for (const { paragraph, list } of paragraphs)
    visit(
      paragraph.content,
      [],
      descendBlockList(body.content, list).controls.some(({ lock }) =>
        locksContent(lock),
      ),
    );
  if (markers.length === 0) return [];
  // No deletion holds a range marker between blocks, so it stands.
  for (const { node, betweenBlocks } of storyAnchors(
    story,
    body,
    keptParagraphAnchorFacts,
  ).anchors)
    if (betweenBlocks === true && isCommentAnchor(node))
      standingRanges.add(node.id);
  return markers.flatMap(({ info, comments }) => {
    const isDecidedHere = (comment: number): boolean =>
      decided.get(comment)?.has(info.suggestionId) === true;
    return comments.some(isDecidedHere) &&
      comments.every(
        (comment) =>
          !pending.has(comment) &&
          (isDecidedHere(comment) ||
            (!decided.has(comment) && standingRanges.has(comment))),
      )
      ? [info.id]
      : [];
  });
};

/** Source anchor presence also sees records inside atomic field results. */
const sourceCommentAnchorIds = (document: Document): Set<number> =>
  new Set(sourceCommentAnchorsIn(document).map(({ id }) => id));

const referencedCommentIds = (document: Document): Set<number> =>
  new Set(
    sourceCommentAnchorsIn(document).flatMap((anchor) =>
      anchor.type === "commentReference" ? [anchor.id] : [],
    ),
  );

/**
 * What took the reference marks an edit or a resolution removed. An edit or
 * a rejection retracting added content takes back only what it added: a mark
 * in it goes without its comment unless `named` holds the comment. Accepting
 * removes only what pending deletions hold, so any mark it takes goes with
 * its comment.
 */
export type ReferenceLoss =
  { type: "takeBack"; named: ReadonlySet<number> } | { type: "acceptance" };

/** An edit or rejection naming no comment to retire. */
export const TAKE_BACK: ReferenceLoss = { type: "takeBack", named: new Set() };

/**
 * Comments whose reference mark is the document's own content: outside every
 * pending insertion, move destination and inserted row.
 */
const originallyReferencedCommentIds = (document: Document): Set<number> =>
  new Set(
    documentStories(document).flatMap((story) =>
      storyCommentAnchorEntries(document, story, "original").flatMap(
        ({ anchor, added }) =>
          anchor.type === "commentReference" && !added ? [anchor.id] : [],
      ),
    ),
  );

/** Range coverage in source order; comment anchors and range boundaries are only carriers. */
const coveredRangeIdsIn = (
  leaves: readonly { node: InlineNode; ancestors?: readonly InlineNode[] }[],
  view: "source" | "unstruck",
  isStruck: (node: InlineNode) => boolean = isRemovedRevisionNode,
): Set<number> => {
  const covered = new Set<number>();
  const open = new Set<number>();
  for (const { node, ancestors } of leaves) {
    // Resolving struck content keeps the range markers inside it in place.
    if (node.type === "commentRangeStart") {
      open.add(node.id);
      continue;
    }
    if (node.type === "commentRangeEnd") {
      open.delete(node.id);
      continue;
    }
    if (view === "unstruck" && ancestors?.some(isStruck)) continue;
    if (!coversContent(node)) continue;
    for (const id of open) covered.add(id);
  }
  return covered;
};

type CoverageOptions =
  | { view: "source" | "standing" }
  | { view: "unstruck"; isStruck?: (node: InlineNode) => boolean };

const coveredCommentIds = (
  document: Document,
  options: CoverageOptions = { view: "source" },
): Set<number> => {
  const covered = new Set<number>();
  const standing = options.view === "standing";
  const visit = (body: StoryBodyContent): void => {
    const leaves = storyCoverageNodes(
      body,
      undefined,
      standing ? "standing" : "source",
    );
    for (const id of coveredRangeIdsIn(
      leaves,
      options.view === "source" ? "source" : "unstruck",
      options.view === "unstruck" ? options.isStruck : isAddedRevision,
    ))
      covered.add(id);
    // A text box starts a separate range scope, but goes with its carrier.
    for (const { node, ancestors } of leaves) {
      if (node.type !== "shape" || node.shape.textBody === undefined) continue;
      if (standing && ancestors?.some(isAddedRevision)) continue;
      visit(node.shape.textBody);
    }
  };
  for (const story of documentStories(document))
    visit(storyBody(document, story));
  return covered;
};

/**
 * The ranged comments accepting the deletions `isGone` counts retires: ranges
 * that cover words, none of which stand once those deletions go.
 */
const commentsRetiredOnceAccepted = (
  document: Document,
  isGone: (info: TrackedChangeInfo) => boolean,
): Set<number> => {
  const standing = coveredCommentIds(document, {
    view: "unstruck",
    isStruck: (node) => isRemovedRevisionNode(node) && isGone(node.info),
  });
  return new Set(
    [...coveredCommentIds(document)].filter((id) => !standing.has(id)),
  );
};

type Taken = { from: Gap; to: Gap };

const outsideTaken = (span: LeafSpan, taken: Taken) =>
  isCommentAnchor(span.node) ||
  compareGaps(span.before, taken.from) < 0 ||
  compareGaps(span.after, taken.to) > 0;

/**
 * A paragraph as accepting its author's edits leaves it: their deletions
 * (`isGone`) and the markers of the comments that retires (`isRetired`) gone.
 */
export type AcceptedView = {
  taken?: Taken;
  isGone: (info: TrackedChangeInfo) => boolean;
  isRetired: (commentId: number) => boolean;
};

/** `before` with the deletions `isGone` names accepted. */
export const acceptedViewOf = (
  before: Document,
  isGone: (info: TrackedChangeInfo) => boolean,
): AcceptedView => {
  // Read once, and only for a paragraph with comment markers to pass.
  let retired: ReadonlySet<number> | undefined;
  return {
    isGone,
    isRetired: (commentId) => {
      retired ??= commentsRetiredOnceAccepted(before, isGone);
      return retired.has(commentId);
    },
  };
};

/**
 * A paragraph's leaves as an accepted view reads them (`AcceptedView`): the
 * deletions it accepts and the markers of the comments that retires are
 * absent; other markers stand where they are, inside those deletions too,
 * as accepting them leaves the markers in place. The leaves keep their gaps in the paragraph itself, so a gap read
 * in the view is one in the paragraph; a tracked edit and the same edit made
 * on the accepted document see the same leaves in the same order.
 */
export class ParagraphView {
  /** The leaves standing in the view, in order. */
  readonly spans: readonly LeafSpan[];
  private readonly all: readonly LeafSpan[];
  private readonly isRetired: (commentId: number) => boolean;
  private readonly openAtStart: () => ReadonlySet<number>;

  private constructor(
    spans: readonly LeafSpan[],
    all: readonly LeafSpan[],
    isRetired: (commentId: number) => boolean,
    openAtStart: () => ReadonlySet<number>,
  ) {
    this.spans = spans;
    this.all = all;
    this.isRetired = isRetired;
    this.openAtStart = openAtStart;
  }

  /**
   * `openAtStart` names the ranges an earlier paragraph opens and leaves
   * open, which enclose the paragraph's gaps up to their end in it.
   */
  static of(
    content: readonly InlineNode[],
    view?: AcceptedView,
    openAtStart: () => ReadonlySet<number> = () => new Set(),
  ): ParagraphView {
    const all = leafSpans(content);
    if (view === undefined)
      return new ParagraphView(all, all, () => false, openAtStart);
    return new ParagraphView(
      all.filter((span) => {
        if (view.taken && !outsideTaken(span, view.taken)) return false;
        const { node, ancestors } = span;
        return isCommentAnchor(node)
          ? !view.isRetired(node.id)
          : !ancestors.some(
              (record) =>
                isRemovedRevisionNode(record) && view.isGone(record.info),
            );
      }),
      all,
      view.isRetired,
      openAtStart,
    );
  }

  /**
   * The paragraph gap `gap` stands for, outside the ranges of the comments
   * the view retires: the nearest gap after `gap`, else before it, between
   * the same content and inside the same ranges the view keeps, so the
   * words read and anchor alike once those comments go. None when every
   * such gap is inside a retired range, unless the caller can track the
   * retirement of those anchors with the inserted words.
   */
  standingGap(gap: Gap, retireBlocked?: (id: number) => void): Gap | undefined {
    const starts = new Map<number, Gap>();
    const ends = new Map<number, Gap>();
    for (const { node, before } of this.all) {
      if (node.type === "commentRangeStart") starts.set(node.id, before);
      if (node.type === "commentRangeEnd") ends.set(node.id, before);
    }
    const open = this.openAtStart();
    const ids = [...new Set([...starts.keys(), ...ends.keys(), ...open])];
    const enclosing = (at: Gap) =>
      ids.filter((id) => {
        const start = starts.get(id);
        const end = ends.get(id);
        return (
          (start === undefined ? open.has(id) : compareGaps(start, at) < 0) &&
          (end === undefined || compareGaps(end, at) >= 0)
        );
      });
    const around = enclosing(gap);
    if (!around.some(this.isRetired)) return gap;
    const kept = around.filter((id) => !this.isRetired(id)).join();
    const content = this.spans.filter(({ node }) => coversContent(node));
    const low = content.findLast(({ after }) => compareGaps(after, gap) <= 0)
      ?.after ?? { offset: 0, zeroWidthBefore: 0 };
    const high = content.find(
      ({ before }) => compareGaps(before, gap) >= 0,
    )?.before;
    const among = this.all
      .flatMap(({ before, after }) => [before, after])
      .filter((at) => {
        if (
          compareGaps(at, low) < 0 ||
          (high !== undefined && compareGaps(at, high) > 0)
        )
          return false;
        const inside = enclosing(at);
        return (
          !inside.some(this.isRetired) &&
          inside.filter((id) => !this.isRetired(id)).join() === kept
        );
      });
    let next: Gap | undefined;
    let previous: Gap | undefined;
    for (const at of among) {
      if (
        compareGaps(at, gap) > 0 &&
        (next === undefined || compareGaps(at, next) < 0)
      )
        next = at;
      if (
        compareGaps(at, gap) < 0 &&
        (previous === undefined || compareGaps(at, previous) > 0)
      )
        previous = at;
    }
    // With no equivalent gap outside a retiring range, the replacement
    // must own its anchors. Moving the text instead would change which
    // surviving comments cover it and affect the next edit to those words.
    if (!next && !previous && retireBlocked) {
      for (const id of around.filter(this.isRetired)) retireBlocked(id);
      return gap;
    }
    return next ?? previous;
  }
}

/**
 * What placing text in a paragraph reads, all in one accepted view
 * (`authorViewOf`): its leaves and the comments' coverage around them. The
 * placement reads nothing else, so it decides alike for every document
 * with the same view.
 */
export type AuthorView = {
  paragraph: ParagraphView;
  /** Comments whose range covered content before the edit, in the view. */
  covered: (commentId: number) => boolean;
  /** Comments whose range keeps a standing word in the story, in the view. */
  survives: (commentId: number) => boolean;
  /**
   * Comments whose markers enclosed no content before the edit, struck
   * content included, whatever anchor kind they carry: a load reads such a
   * range as a point (as the parser reads it), and one holding words after the
   * edit as a range again, which resolving retires once left empty.
   */
  heldNothing: (commentId: number) => boolean;
  /** Comments whose range an earlier paragraph opens and leaves open. */
  openAtStart: () => ReadonlySet<number>;
};

type AuthorViewOfOptions = {
  taken?: Taken | undefined;
  before: Document;
  /** The document `paragraph` stands in, once edited. */
  after: Document;
  story: OpStory;
  /** A paragraph of the story, or of a text box drawn in it. */
  paragraph: Paragraph;
  /** Whether the view accepts the deletion with that info. */
  isGone: (info: TrackedChangeInfo) => boolean;
};

/** The view `isGone` accepts, around `paragraph` (`AuthorView`). */
export const authorViewOf = ({
  taken,
  before,
  after,
  story,
  paragraph,
  isGone,
}: AuthorViewOfOptions): AuthorView => {
  const isStruck = (node: InlineNode) =>
    isRemovedRevisionNode(node) && isGone(node.info);
  let covered: ReadonlySet<number> | undefined;
  let survives: ReadonlySet<number> | undefined;
  let held: ReadonlySet<number> | undefined;
  // Valid anchors always have a definition. Keep edits in a comment-free
  // document on the paragraph index without walking the rest of the story.
  let open: ReadonlySet<number> | undefined =
    (before.package.document.comments?.length ?? 0) === 0
      ? new Set()
      : undefined;
  let body: { found: DocumentBody | undefined } | undefined;
  const bodyOf = () => {
    body ??= {
      found: storyBodiesIncludingTextBoxes(
        storyBody(after, story),
        keptParagraphAnchorFacts,
      ).find((candidate) =>
        storyParagraphs(candidate).some(
          (location) => location.paragraph === paragraph,
        ),
      ),
    };
    return body.found;
  };
  const openAtStart = () => {
    if (open === undefined) {
      const opened = new Set<number>();
      const found = bodyOf();
      for (const location of found === undefined
        ? []
        : storyParagraphs(found)) {
        if (location.paragraph === paragraph) break;
        for (const { node } of leafSpans(location.paragraph.content)) {
          if (node.type === "commentRangeStart") opened.add(node.id);
          if (node.type === "commentRangeEnd") opened.delete(node.id);
        }
      }
      open = opened;
    }
    return open;
  };
  return {
    paragraph: ParagraphView.of(
      paragraph.content,
      { ...acceptedViewOf(before, isGone), ...(taken && { taken }) },
      openAtStart,
    ),
    covered: (commentId) => {
      covered ??= coveredCommentIds(before, { view: "unstruck", isStruck });
      return covered.has(commentId);
    },
    survives: (commentId) => {
      if (survives === undefined) {
        const found = bodyOf();
        const remaining =
          taken &&
          leafSpans(paragraph.content).filter((span) =>
            outsideTaken(span, taken),
          );
        survives = coveredRangeIdsIn(
          found === undefined
            ? (remaining ?? leafSpans(paragraph.content))
            : storyCoverageNodes(
                found,
                remaining && { paragraph, spans: remaining },
              ),
          "unstruck",
          isStruck,
        );
      }
      return survives.has(commentId);
    },
    openAtStart,
    heldNothing: (commentId) => {
      held ??= coveredCommentIds(before);
      return !held.has(commentId);
    },
  };
};

type GapExitsOptions = {
  gap: Gap;
  /** Where the replaced words started, when the text replaces any. */
  from: Gap;
  /** Comments whose range the text leaves once no word stands in it. */
  empties: (commentId: number) => boolean;
};

/**
 * Where text added at `gap` may go, in order of preference, outside any
 * range around the gap none of whose words survive acceptance: a direct edit
 * retired that comment with its last word, so a tracked one adds no word to
 * its range. Only struck content stands between the gaps, so the accepted
 * text reads the same. A range crossing one that keeps words still goes: the
 * text then joins the other range, which its comment outlives either way.
 *
 * The text goes before the ranges' opening, or past their end where words
 * stand only between that opening and `from`. With words on both sides it
 * goes before the opening. A range an earlier paragraph opens is left past
 * its end alone. Everything is read in `view`.
 */
export const gapExits = (
  view: AuthorView,
  { gap, from, empties }: GapExitsOptions,
): Gap[] => {
  const { spans } = view.paragraph;
  /**
   * The ranges around `at` that keep no words in this paragraph with their
   * opening: outermost first, then those an earlier paragraph opens.
   */
  const emptiedAround = (at: Gap): Map<number, Gap | undefined> => {
    const around = new Map<number, Gap | undefined>();
    const opened = new Set<number>();
    for (const { node, before: opening, after, ancestors } of spans) {
      const isPast = compareGaps(after, at) > 0;
      if (node.type === "commentRangeStart") opened.add(node.id);
      if (node.type === "commentRangeEnd" && !isPast) around.delete(node.id);
      // A marker inside struck content goes with it, whatever it covers.
      if (ancestors.some(isRemovedRevisionNode)) continue;
      if (node.type === "commentRangeStart" && !isPast)
        around.set(node.id, opening);
      if (node.type === "commentRangeEnd" && isPast && !opened.has(node.id))
        around.set(node.id, undefined);
    }
    return around;
  };
  const exhaustedAround = (at: Gap) =>
    [...emptiedAround(at)].filter(([id]) => empties(id) && !view.survives(id));
  // The opening of one such range can stand inside another that ends before
  // the gap, which the text then leaves too.
  let opening = gap;
  let around = exhaustedAround(opening);
  if (around.length === 0) return [gap];
  for (;;) {
    const outermost = around.find(([, at]) => at !== undefined)?.[1];
    if (outermost === undefined) break;
    opening = outermost;
    around = exhaustedAround(opening);
  }
  // What is left around the outermost opening opens in an earlier paragraph.
  const opensEarlier = around.length > 0;
  const holdsWords = (start: Gap, end: Gap) =>
    compareGaps(start, end) < 0 &&
    spans.some(
      ({ node, before: at, after }) =>
        compareGaps(at, end) < 0 &&
        compareGaps(after, start) > 0 &&
        coversContent(node),
    );
  if (!opensEarlier && !holdsWords(opening, from)) return [opening];
  let end: Gap | undefined = gap;
  while (end !== undefined) {
    const at: Gap = end;
    const open = exhaustedAround(at);
    if (open.length === 0)
      return opensEarlier || !holdsWords(gap, at) ? [at, opening] : [opening];
    end = spans.findLast(
      ({ node, after, ancestors }) =>
        node.type === "commentRangeEnd" &&
        open.some(([id]) => id === node.id) &&
        compareGaps(after, at) > 0 &&
        !ancestors.some(isRemovedRevisionNode),
    )?.after;
  }
  return [opening];
};

/**
 * Where text added at `gap` goes, outside any range around the gap all of
 * whose words are pending deletion (`gapExits`, in the view accepting every
 * deletion): such a comment takes none of the text.
 */
export const gapOutsideExhaustedComments = ({
  document,
  story,
  paragraph,
  gap,
  from = gap,
  before = document,
  taken,
  isGone = () => true,
}: {
  document: Document;
  story: OpStory;
  /** A paragraph of the story, or of a text box drawn in it. */
  paragraph: Paragraph;
  gap: Gap;
  /** Where the words this edit struck right before `gap` start. */
  from?: Gap;
  before?: Document;
  taken?: { from: Gap; to: Gap };
  /** Whether words struck by the deletion with that info count as gone. */
  isGone?: (info: TrackedChangeInfo) => boolean;
}): Gap => {
  const view = authorViewOf({
    before,
    after: document,
    story,
    paragraph,
    isGone,
    taken,
  });
  for (const exit of gapExits(view, {
    gap,
    from: taken?.from ?? from,
    empties: view.covered,
  })) {
    const standing = view.paragraph.standingGap(exit);
    if (standing !== undefined) return standing;
  }
  return gap;
};

export type CommentExhaustionInput =
  | { type: "document"; document: Document; id: number }
  | {
      type: "coverage";
      anchorKind: Comment["anchorKind"];
      survivingNonCarrierContent: boolean;
    };

/** Read coverage once per anchor kind for the requested roots in a document. */
const commentExhaustionIn = (document: Document) => {
  let covered: ReadonlySet<number> | undefined;
  let anchored: ReadonlySet<number> | undefined;
  return ({ anchorKind, id, parentId }: Comment): boolean => {
    if (parentId !== undefined) return false;
    switch (anchorKind) {
      case "range":
        covered ??= coveredCommentIds(document);
        return !covered.has(id);
      case "point":
        anchored ??= sourceCommentAnchorIds(document);
        return !anchored.has(id);
      default:
        return false;
    }
  };
};

/**
 * Exhaustion of the comments of one unchanged document by id, reading its
 * coverage at most once per anchor kind however many ids are asked.
 */
export const commentExhaustionCheck = (
  document: Document,
): ((id: number) => boolean) => {
  const comments = new Map<number, Comment>();
  for (const comment of document.package.document.comments ?? [])
    if (!comments.has(comment.id)) comments.set(comment.id, comment);
  const exhausted = commentExhaustionIn(document);
  return (id) => {
    const comment = comments.get(id);
    return comment !== undefined && exhausted(comment);
  };
};

/** Whether a known range lost its content or a known point lost its anchor. */
export const isCommentExhausted = (input: CommentExhaustionInput): boolean => {
  if (input.type === "coverage")
    return input.anchorKind === "range" && !input.survivingNonCarrierContent;
  return commentExhaustionCheck(input.document)(input.id);
};

/**
 * Whether an edit from `before` to `after` retires a root comment it keeps:
 * it was not exhausted and now is (`commentExhaustionCheck`), or it is a
 * point whose range markers held content that rejecting every pending change
 * keeps and hold none after. A load reads a range covering content as a
 * range, so a point that gained words and loses them retires as it would
 * after a reload. A comment whose reference mark the edit takes retires too,
 * as `loss` reads the mark ({@link ReferenceLoss}).
 */
export const commentRetirementCheck = (
  before: Document,
  after: Document,
  loss: ReferenceLoss,
): ((id: number) => boolean) => {
  const previous = new Map<number, Comment>();
  for (const comment of before.package.document.comments ?? [])
    if (comment.parentId === undefined && !previous.has(comment.id))
      previous.set(comment.id, comment);
  const current = new Map<number, Comment>();
  for (const comment of after.package.document.comments ?? [])
    if (!current.has(comment.id)) current.set(comment.id, comment);
  const wasExhausted = commentExhaustionIn(before);
  const isExhausted = commentExhaustionIn(after);
  let referenced: ReadonlySet<number> | undefined;
  let stillReferenced: ReadonlySet<number> | undefined;
  // A comment shows at its reference mark: an edit that takes the mark
  // takes the comment whole, whatever words its range keeps.
  const lostReference = (id: number) => {
    switch (loss.type) {
      case "takeBack":
        referenced ??= originallyReferencedCommentIds(before);
        if (!loss.named.has(id) && !referenced.has(id)) return false;
        break;
      case "acceptance":
        referenced ??= referencedCommentIds(before);
        if (!referenced.has(id)) return false;
        break;
      default:
        loss satisfies never;
        return panic("Every reference loss names its cause.");
    }
    stillReferenced ??= referencedCommentIds(after);
    return !stillReferenced.has(id);
  };
  let held: ReadonlySet<number> | undefined;
  let covered: ReadonlySet<number> | undefined;
  const emptied = (id: number) => {
    held ??= coveredCommentIds(before, { view: "standing" });
    if (!held.has(id)) return false;
    covered ??= coveredCommentIds(after);
    return !covered.has(id);
  };
  return (id) => {
    const source = previous.get(id);
    const target = current.get(id);
    if (source === undefined || target === undefined) return false;
    // A definition read without anchors stays read-only (`anchorKind`).
    if (source.anchorKind !== undefined && lostReference(id)) return true;
    if (wasExhausted(source)) return false;
    return (
      isExhausted(target) || (source.anchorKind === "point" && emptied(id))
    );
  };
};

/** Root comment threads an edit retires (`commentRetirementCheck`). */
export const newlyExhaustedCommentIds = (
  before: Document,
  after: Document,
  loss: ReferenceLoss,
): number[] => {
  const previous = before.package.document.comments ?? [];
  if (previous.length === 0) return [];
  const retires = commentRetirementCheck(before, after, loss);
  return previous
    .filter(({ id, parentId }) => parentId === undefined && retires(id))
    .map(({ id }) => id);
};

type RetireThreadsOptions<Edit extends DocumentEdit> = {
  document: Document;
  /** The threads to retire, by root or reply id; ids no longer listed are skipped. */
  ids: Iterable<number>;
  applyOps: (
    document: Document,
    ops: readonly DocumentOp[],
  ) => Result<Edit, DocumentOpRefusal>;
};

/** What retiring threads did: its operations in order, and each step's edit. */
type ThreadRetirement<Edit extends DocumentEdit> = {
  ops: readonly DocumentOp[];
  edits: readonly Edit[];
  document: Document;
};

/**
 * The one way an edit retires comment threads: each goes with its replies,
 * every anchor and its comments-part entries, and a record left holding
 * nothing goes with the markers (`withoutAnchors`). A reply named without
 * its thread goes alone.
 */
export const retireThreads = <Edit extends DocumentEdit>({
  document,
  ids,
  applyOps,
}: RetireThreadsOptions<Edit>): Result<
  ThreadRetirement<Edit>,
  DocumentOpRefusal
> => {
  const parents = new Map(
    (document.package.document.comments ?? []).map(({ id, parentId }) => [
      id,
      parentId,
    ]),
  );
  const wanted = new Set([...ids].filter((id) => parents.has(id)));
  // A reply goes with a thread retired with it, so only the outermost id
  // of each retired thread is named.
  const named = (id: number) => {
    const seen = new Set<number>();
    for (
      let parent = parents.get(id);
      parent !== undefined && !seen.has(parent);
      parent = parents.get(parent)
    ) {
      if (wanted.has(parent)) return false;
      seen.add(parent);
    }
    return true;
  };
  const ops = [...wanted].filter(named).map((id): DeleteCommentOp => {
    const parent = parents.get(id);
    return {
      type: DOCUMENT_OP_TYPES.DELETE_COMMENT,
      id,
      scope: parent !== undefined && parents.has(parent) ? "reply" : "thread",
    };
  });
  if (ops.length === 0) return Result.ok({ ops, edits: [], document });
  const applied = applyOps(document, ops);
  if (applied.isErr()) return Result.err(applied.error);
  return Result.ok({
    ops,
    edits: [applied.value],
    document: applied.value.document,
  });
};

/** Comment definitions whose root remains covered or projected, with replies. */
export const survivingComments = (
  document: Document,
  projectedRootIds: ReadonlySet<number> = new Set(),
): Comment[] => {
  const comments = document.package.document.comments ?? [];
  const exhausted = commentExhaustionCheck(document);
  const exhaustedRootIds = new Set(
    comments
      .filter(
        ({ id, parentId }) =>
          parentId === undefined && !projectedRootIds.has(id) && exhausted(id),
      )
      .map(({ id }) => id),
  );
  return withoutCommentThreads(comments, exhaustedRootIds);
};

/** Remove each supplied root and its recursive replies, preserving input order. */
export const withoutCommentThreads = (
  comments: readonly Comment[],
  removedRootIds: ReadonlySet<number>,
): Comment[] => {
  if (removedRootIds.size === 0) return [...comments];

  const repliesByParent = new Map<number, number[]>();
  for (const comment of comments) {
    if (comment.parentId === undefined) continue;
    const replies = repliesByParent.get(comment.parentId) ?? [];
    replies.push(comment.id);
    repliesByParent.set(comment.parentId, replies);
  }

  const removedIds = new Set(removedRootIds);
  const queue = [...removedRootIds];
  for (const parentId of queue) {
    for (const replyId of repliesByParent.get(parentId) ?? []) {
      if (removedIds.has(replyId)) continue;
      removedIds.add(replyId);
      queue.push(replyId);
    }
  }

  return comments.filter(({ id }) => !removedIds.has(id));
};

/**
 * Root comments without any owned source anchor. Loaded packages may carry
 * them; they stay preserved as read-only entries rather than refusing the
 * document, and no comment operation may create or target one.
 */
export const orphanRootCommentIds = (document: Document): Set<number> => {
  const comments = document.package.document.comments ?? [];
  const ids = new Set(comments.map(({ id }) => id));
  const anchored = sourceCommentAnchorIds(document);
  return new Set(
    comments
      .filter(
        ({ id, parentId }) =>
          (parentId === undefined || !ids.has(parentId)) && !anchored.has(id),
      )
      .map(({ id }) => id),
  );
};

/**
 * Shared loaded-comment activation contract; legacy parentId revision associations stay explicit.
 * `allowedOrphans` names unanchored root comments the caller accepts ("all" for a loaded package).
 */
export const commentDocumentIssue = (
  document: Document,
  allowedOrphans: ReadonlySet<number> | "all" = new Set(),
): string | undefined => {
  const comments = document.package.document.comments ?? [];
  const byId = new Map(comments.map((comment) => [comment.id, comment]));
  if (comments.some(({ id }) => !validId(id)) || byId.size !== comments.length)
    return "Comment identities must be unique bounded integers.";
  const anchors = anchorsIn(document);
  if (anchors.some(({ node }) => !byId.has(anchorId(node) ?? -1)))
    return "A comment anchor has no definition.";
  // Each comment's anchors in document order, with their place in it: one
  // pass over the anchors rather than one per comment.
  const ownById = new Map<number, { anchor: StoryAnchorSpan; at: number }[]>();
  for (const [at, anchor] of anchors.entries()) {
    const id = anchorId(anchor.node) ?? -1;
    const own = ownById.get(id);
    if (own === undefined) ownById.set(id, [{ anchor, at }]);
    else own.push({ anchor, at });
  }
  for (const comment of comments) {
    const own = ownById.get(comment.id) ?? [];
    const starts = own.filter(
      ({ anchor }) => anchor.node.type === "commentRangeStart",
    );
    const ends = own.filter(
      ({ anchor }) => anchor.node.type === "commentRangeEnd",
    );
    const references = own.filter(
      ({ anchor }) => anchor.node.type === "commentReference",
    );
    const start = starts.at(0);
    const end = ends.at(0);
    if (
      starts.length !== ends.length ||
      starts.length > 1 ||
      references.length > 1
    )
      return "Comment anchors are unbalanced or duplicated.";
    if (
      start &&
      end &&
      (!sameStory(start.anchor.story, end.anchor.story) || start.at > end.at)
    )
      return "Comment range boundaries must be ordered in one story.";
    const parent =
      comment.parentId === undefined ? undefined : byId.get(comment.parentId);
    if (
      !parent &&
      own.length === 0 &&
      allowedOrphans !== "all" &&
      !allowedOrphans.has(comment.id)
    )
      return "A root or revision-associated comment needs an owned source anchor.";
    if (comment.parentId !== undefined && !validId(comment.parentId))
      return "A comment parent identity is invalid.";
    const visited = new Set([comment.id]);
    let current = parent;
    while (current) {
      if (visited.has(current.id))
        return "Comment parent relations cannot cycle.";
      visited.add(current.id);
      current =
        current.parentId === undefined ? undefined : byId.get(current.parentId);
    }
  }
  return undefined;
};

/**
 * Allocate from the package's annotation domains without a hidden mutable
 * counter: one past every annotation id, the lowest free one once the
 * highest id is taken, or, for an author holding a lease, the lowest leased
 * comment id no annotation carries.
 */
export const freshCommentId = (
  document: Document,
  lease?: IdLease,
): Result<number, DocumentOpRefusal> => {
  let maximum = -1;
  const taken = new Set<number>();
  for (const comment of document.package.document.comments ?? []) {
    maximum = Math.max(maximum, comment.id, comment.parentId ?? -1);
    taken.add(comment.id);
    if (comment.parentId !== undefined) taken.add(comment.parentId);
  }
  for (const { node } of anchorsIn(document)) {
    const id = anchorId(node);
    maximum = Math.max(maximum, id ?? -1);
    if (id !== undefined) taken.add(id);
  }
  for (const key of packageIdentityKeys(document.package)) {
    if (
      !Object.values(IDENTITY_SPACES).some((space) =>
        key.startsWith(`${space}:`),
      )
    )
      continue;
    const id = Number(key.slice(key.lastIndexOf(":") + 1));
    maximum = Math.max(maximum, id);
    taken.add(id);
  }
  // Bookmarks, move ranges and pending cut references share the space, and
  // so do the opened package's records and annotations, whether or not the
  // model kept them.
  for (const id of sharedSpaceIds(document)) {
    maximum = Math.max(maximum, id);
    taken.add(id);
  }
  if (lease !== undefined) {
    const leased = freshLeasedIds({
      lease,
      kind: ID_LEASE_KINDS.COMMENT,
      count: 1,
      taken: (id) => taken.has(id),
    }).at(0);
    return leased === undefined
      ? Result.err(
          new DocumentOpRefusal({
            opType: DOCUMENT_OP_TYPES.CREATE_COMMENT,
            reason: DOCUMENT_OP_REFUSAL_REASONS.INVALID_NEW_ID,
            message: "The comment id lease is exhausted.",
          }),
        )
      : Result.ok(leased);
  }
  if (Number.isInteger(maximum) && maximum < MAX_REVISION_ID)
    return Result.ok(maximum + 1);
  // The highest id is taken: wrap to the lowest one nothing carries.
  for (let id = 0; id <= MAX_REVISION_ID; id += 1) {
    if (!taken.has(id)) return Result.ok(id);
  }
  return Result.err(
    new DocumentOpRefusal({
      opType: DOCUMENT_OP_TYPES.CREATE_COMMENT,
      reason: DOCUMENT_OP_REFUSAL_REASONS.INVALID_NEW_ID,
      message: "The package annotation id space is exhausted.",
    }),
  );
};

const propertyPresence = (
  record: object,
  key: string,
): CommentState["listPresence"] => {
  if (!Object.hasOwn(record, key)) return "absent";
  return Reflect.get(record, key) === undefined ? "undefined" : "present";
};

const capture = (
  document: Document,
  ids: ReadonlySet<number>,
  addressed: CommentState["anchors"],
): CommentState => {
  const body = document.package.document;
  const relationships: CommentState["relationships"][number][] = [];
  let relationshipIndex = 0;
  for (const [key, relationship] of document.package.relationships ?? []) {
    if (isCommentRelationship(relationship.type))
      relationships.push({ index: relationshipIndex, key, relationship });
    relationshipIndex += 1;
  }
  const records: CommentState["records"][number][] = [];
  for (const [index, comment] of (body.comments ?? []).entries()) {
    if (ids.has(comment.id)) records.push({ index, comment });
  }
  const anchors: CommentState["anchors"][number][] = [];
  for (const { story, blockId } of addressed) {
    const paragraph = locateThroughTextBoxes(document, story, blockId)?.location
      .paragraph;
    if (paragraph) anchors.push({ story, blockId, content: paragraph.content });
  }
  const boundaries = captureCommentBoundaries(document, ids) ?? [];
  return {
    relationshipPresence: propertyPresence(document.package, "relationships"),
    relationships,
    listPresence: propertyPresence(body, "comments"),
    records,
    anchors,
    ...(boundaries.length > 0 ? { boundaries } : {}),
  };
};

type UnchangedAnchorDifference = Pick<
  CommentState["anchors"][number],
  "blockId" | "content"
>;

// Repeated paragraph keys can report many differences even on one list.
const MAX_CACHED_ANCHOR_DIFFERENCES = 8;
const unchangedAnchorDifferences = new WeakMap<
  readonly BlockContent[],
  readonly UnchangedAnchorDifference[]
>();

const changedAnchors = (
  before: Document,
  after: Document,
): CommentState["anchors"] => {
  const anchors: CommentState["anchors"][number][] = [];
  for (const story of documentStories(before)) {
    const content = findStoryBody(before, story)?.content;
    const unchanged =
      content !== undefined && content === findStoryBody(after, story)?.content;
    const known = unchanged
      ? unchangedAnchorDifferences.get(content)
      : undefined;
    if (known !== undefined) {
      for (const entry of known) anchors.push({ story, ...entry });
      continue;
    }
    const previous = unchanged
      ? paragraphsThroughTextBoxes(before, story)
      : undefined;
    const next = new Map(
      (previous ?? paragraphsThroughTextBoxes(after, story)).map(
        ({ paragraph }) => [idKey(paragraph.paraId ?? ""), paragraph],
      ),
    );
    // Identical lists can still report a difference when two unnamed
    // paragraphs share the same key. Keep that exact self-comparison.
    const sameListDifferences: UnchangedAnchorDifference[] | undefined =
      unchanged ? [] : undefined;
    for (const { paragraph } of previous ??
      paragraphsThroughTextBoxes(before, story)) {
      const now = next.get(idKey(paragraph.paraId ?? ""));
      // A paragraph changed only inside its text boxes keeps its own anchors;
      // the boxes' paragraphs are listed on their own.
      if (
        paragraph.content !== now?.content &&
        (now === undefined ||
          !structurallyEqual(
            contentOutsideTextBoxes(paragraph),
            contentOutsideTextBoxes(now),
          ))
      ) {
        const blockId = paragraph.paraId ?? "";
        anchors.push({ story, blockId, content: paragraph.content });
        if (
          sameListDifferences !== undefined &&
          sameListDifferences.length <= MAX_CACHED_ANCHOR_DIFFERENCES
        )
          sameListDifferences.push({ blockId, content: paragraph.content });
      }
    }
    if (
      unchanged &&
      sameListDifferences !== undefined &&
      sameListDifferences.length <= MAX_CACHED_ANCHOR_DIFFERENCES
    )
      unchangedAnchorDifferences.set(content, sameListDifferences);
  }
  return anchors;
};

const scaffoldDelta = (before: CommentState, after: CommentState): NewIds => {
  const old = new Set(identityKeysIn(before.anchors));
  const next = new Set(identityKeysIn(after.anchors));
  const changed = [...old]
    .filter((id) => !next.has(id))
    .concat([...next].filter((id) => !old.has(id)));
  const values = (space: string) =>
    changed
      .filter((key) => key.startsWith(`${space}:`))
      .map((key) => Number(key.slice(key.indexOf(":") + 1)));
  return {
    revision: values(IDENTITY_SPACES.REVISION),
    control: values(IDENTITY_SPACES.CONTROL),
  };
};

/** Remove only owned anchors, then merge scaffolding with the shared exact field predicate. */
const ownedSeams = (
  content: readonly InlineNode[],
  ids: ReadonlySet<number>,
): number[] => {
  let references = 0;
  return leafSpans(content).flatMap(({ node, before }) => {
    const id = anchorId(node);
    if (id === undefined || !ids.has(id)) return [];
    const position = before.offset - references;
    if (node.type === "commentReference") references++;
    return [position];
  });
};
type NormalizeAnchorCutsOptions = {
  content: readonly InlineNode[];
  ids: ReadonlySet<number>;
  seams: ReadonlySet<number>;
};
const normalizedWithoutAnchors = ({
  content,
  ids,
  seams,
}: NormalizeAnchorCutsOptions): InlineNode[] => {
  const retired = new Map<number, number>();
  const recordMerge = (left: InlineNode, right: InlineNode): void => {
    if (
      isAddedRevision(left) &&
      isAddedRevision(right) &&
      left.info.id !== right.info.id
    )
      retired.set(right.info.id, left.info.id);
  };
  const normalize = (
    nodes: readonly InlineNode[],
    start: number,
  ): InlineNode[] => {
    let normalized: InlineNode[] = [];
    let position = start;
    for (const node of withoutAnchors(nodes, ids)) {
      const children = childNodes(node);
      const normalizedNode =
        children === undefined
          ? node
          : rebuildNode(node, normalize(children, position));
      if (seams.has(position))
        normalized = mergeAlike(normalized, [normalizedNode], recordMerge);
      else normalized.push(normalizedNode);
      position += leafSpans([normalizedNode]).at(-1)?.after.offset ?? 0;
    }
    return withSeamsAcrossInsertions({ normalized, seams, start });
  };
  const normalized = normalize(content, 0);
  if (retired.size === 0) return normalized;
  // Deferred seams refer to both fragments after an anchor splits an
  // insertion. Rejoining those fragments folds their blocker ids together.
  for (const [id, survivor] of [...retired].reverse())
    retired.set(id, retired.get(survivor) ?? survivor);
  const rebind = (node: InlineNode): InlineNode => {
    const children = childNodes(node);
    const current =
      children === undefined ? node : rebuildNode(node, children.map(rebind));
    if (
      !isTrackedWrapper(current) ||
      current.resolutionJoins?.deferredRemove === undefined
    )
      return current;
    const deferredRemove = canonicalDeferredGroups(
      current.resolutionJoins.deferredRemove.map((group) => ({
        ...group,
        blockers: [
          ...new Set(group.blockers.map((id) => retired.get(id) ?? id)),
        ],
      })),
    );
    return {
      ...current,
      resolutionJoins: { ...current.resolutionJoins, deferredRemove },
    };
  };
  return normalized.map(rebind);
};

type SeamsAcrossInsertionsOptions = {
  normalized: InlineNode[];
  seams: ReadonlySet<number>;
  start: number;
};

/**
 * A pending insertion standing at a seam the removed anchors opened keeps
 * apart the records that seam would have merged. Removing it later joins
 * them as far as they are alike, as removing it before the anchors went
 * would have let the seam merge them: resolution stays order-free.
 */
const withSeamsAcrossInsertions = ({
  normalized,
  seams,
  start,
}: SeamsAcrossInsertionsOptions): InlineNode[] => {
  let position = start;
  for (const [index, node] of normalized.entries()) {
    const from = position;
    position += leafSpans([node]).at(-1)?.after.offset ?? 0;
    if (
      node.type !== "insertion" ||
      node.resolutionJoins === undefined ||
      !(seams.has(from) || seams.has(position))
    )
      continue;
    const left = normalized[index - 1];
    const right = normalized[index + 1];
    if (
      left === undefined ||
      right === undefined ||
      isTrackedWrapper(left) ||
      isTrackedWrapper(right)
    )
      continue;
    const depth = alikeDepth(left, right);
    if (depth <= node.resolutionJoins.remove) continue;
    normalized[index] = {
      ...node,
      resolutionJoins: { ...node.resolutionJoins, remove: depth },
    };
  }
  return normalized;
};

const isCommentRelationship = (type: string): boolean =>
  Object.values(COMMENT_PART_RELATIONSHIPS).some((part) => part.type === type);

type CommentPart = keyof typeof COMMENT_PART_RELATIONSHIPS;
const COMMENT_PARTS = [
  "comments",
  "commentsExtended",
] as const satisfies readonly CommentPart[];

/** The comment parts a document's comments are written in. */
const neededCommentParts = (document: Document): Set<CommentPart> => {
  const comments = document.package.document.comments ?? [];
  const needed = new Set<CommentPart>();
  if (comments.length > 0) needed.add("comments");
  if (
    comments.some(
      (comment) => comment.parentId !== undefined || comment.done !== undefined,
    )
  )
    needed.add("commentsExtended");
  return needed;
};

/** The comment parts a package has no relationship to. */
const unrelatedCommentParts = (document: Document): Set<CommentPart> => {
  const types = new Set(
    [...(document.package.relationships?.values() ?? [])].map(
      ({ type }) => type,
    ),
  );
  return new Set(
    COMMENT_PARTS.filter(
      (part) => !types.has(COMMENT_PART_RELATIONSHIPS[part].type),
    ),
  );
};

type ReconcilePartRelationshipsOptions = {
  document: Document;
  scope: "comments" | "document";
  /** The comment parts not to add a relationship to. */
  without?: ReadonlySet<CommentPart>;
  /** Leave a comment part relationship nothing needs where it is. */
  keepUnneeded?: boolean;
};

/** Keep the same part ids as the packager: numeric rId maximum plus one. */
const reconcilePartRelationships = ({
  document,
  scope,
  without,
  keepUnneeded = false,
}: ReconcilePartRelationshipsOptions): Document => {
  const neededParts = neededCommentParts(document);
  const relationships = new Map(document.package.relationships ?? []);
  let next =
    maxOf(
      [...relationships.keys()].map((id) =>
        Number(/^rId(\d+)$/u.exec(id)?.at(1) ?? 0),
      ),
      0,
    ) + 1;
  const numbering = document.package.numbering;
  const parts = {
    numbering: {
      type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
      target: "numbering.xml",
      needed:
        scope === "document" &&
        ((numbering?.abstractNums.length ?? 0) > 0 ||
          (numbering?.nums.length ?? 0) > 0),
      adds: true,
    },
    comments: {
      ...COMMENT_PART_RELATIONSHIPS.comments,
      needed: neededParts.has("comments"),
      adds: without?.has("comments") !== true,
    },
    commentsExtended: {
      ...COMMENT_PART_RELATIONSHIPS.commentsExtended,
      needed: neededParts.has("commentsExtended"),
      adds: without?.has("commentsExtended") !== true,
    },
  };
  for (const [kind, part] of Object.entries(parts)) {
    const { needed, adds } = part;
    const matching = [...relationships].filter(
      ([, relationship]) => relationship.type === part.type,
    );
    if (needed && adds && matching.length === 0) {
      const id = `rId${next++}`;
      relationships.set(id, { id, type: part.type, target: part.target });
    }
    if (kind === "commentsExtended" && !needed && !keepUnneeded)
      for (const [id] of matching) relationships.delete(id);
  }
  if (
    structurallyEqual(
      [...relationships],
      [...(document.package.relationships ?? [])],
    )
  )
    return document;
  return { ...document, package: { ...document.package, relationships } };
};

/** Reconcile modeled comment and numbering parts with their document relationships. */
export const reconcileDocumentPartRelationships = (
  document: Document,
): Document => reconcilePartRelationships({ document, scope: "document" });

/**
 * `after` with the comment parts an edit of `before` made needed: a part the
 * comments there needed already is left as the package had it, so taking the
 * edit back finds its relationships as they were.
 */
const withNewlyNeededParts = (before: Document, after: Document): Document =>
  reconcilePartRelationships({
    document: after,
    scope: "comments",
    without: neededCommentParts(before),
  });

/**
 * `document` with comment records added, each before the first comment with
 * a greater id as a creation places it, and the restoration taking them out
 * again. The records' anchors are the caller's: the restoration applies once
 * they are gone.
 */
export const withAddedCommentRecords = (
  document: Document,
  records: readonly Comment[],
): { document: Document; inverse: RestoreCommentStateOp } => {
  const ids = new Set(records.map(({ id }) => id));
  let comments = [...(document.package.document.comments ?? [])];
  for (const record of records) {
    const following = comments.findIndex(({ id }) => id > record.id);
    comments =
      following < 0
        ? [...comments, record]
        : comments.toSpliced(following, 0, record);
  }
  const after = withNewlyNeededParts(
    document,
    withComments(document, comments),
  );
  const prior = capture(document, ids, []);
  const next = capture(after, ids, []);
  return {
    document: after,
    inverse: {
      type: DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE,
      ids: [...ids],
      scaffoldIds: scaffoldDelta(prior, next),
      expected: cloneModel(next),
      state: cloneModel(prior),
    },
  };
};

/** Replies restore with their exhausted root, never as unrelated orphan threads. */
const restoresExhaustedThreads = (
  document: Document,
  ids: ReadonlySet<number>,
): boolean => {
  const restoredComments = (document.package.document.comments ?? []).filter(
    ({ id }) => ids.has(id),
  );
  const exhausted = commentExhaustionCheck(document);
  const exhaustedRoots = new Set(
    restoredComments
      .filter(({ id, parentId }) => parentId === undefined && exhausted(id))
      .map(({ id }) => id),
  );
  return (
    restoredComments.length > 0 &&
    withoutCommentThreads(restoredComments, exhaustedRoots).length === 0
  );
};

const edited = (
  before: Document,
  after: Document,
  op: CommentOp,
  ids: ReadonlySet<number>,
): Result<DocumentEdit, DocumentOpRefusal> => {
  if (op.type !== DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE)
    after = withNewlyNeededParts(before, after);
  const restoresExhaustedState =
    op.type === DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE &&
    restoresExhaustedThreads(after, ids);
  const invalid = contractViolation(after);
  if (invalid && !restoresExhaustedState)
    return fail(op, invalid.message, invalid.reason);
  // An edit may keep a loaded orphan, never strand another comment.
  const issue = commentDocumentIssue(after, orphanRootCommentIds(before));
  if (issue && !restoresExhaustedState) return fail(op, issue);
  // A paragraph addressing a marker between blocks is part of the state, so
  // a concurrent edit to it conflicts with the inverse as an anchor's does.
  const anchors: CommentState["anchors"][number][] = [];
  for (const entry of [
    ...changedAnchors(before, after),
    ...boundaryNeighbours(before, ids),
    ...boundaryNeighbours(after, ids),
  ])
    if (
      !anchors.some(
        ({ story, blockId }) =>
          sameStory(story, entry.story) &&
          idKey(blockId) === idKey(entry.blockId),
      )
    )
      anchors.push(entry);
  const prior = capture(before, ids, anchors);
  const next = capture(after, ids, anchors);
  if (structurallyEqual(prior, next))
    return Result.ok({
      document: before,
      inverse: [],
      touched: { modified: [], inserted: [], removed: [] },
    });
  return Result.ok({
    document: after,
    inverse: [
      {
        type: DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE,
        ids: [...ids],
        scaffoldIds: scaffoldDelta(prior, next),
        expected: cloneModel(next),
        state: cloneModel(prior),
      },
    ],
    touched: {
      modified: anchors.map(({ blockId }) => blockId),
      inserted: [],
      removed: [],
    },
  });
};

const withComments = (
  document: Document,
  comments: Comment[],
  presence: CommentState["listPresence"] = "present",
): Document => {
  const body = { ...document.package.document };
  switch (presence) {
    case "present":
      setDocumentBodyComments(body, comments);
      break;
    case "undefined":
      Reflect.set(body, "comments", undefined);
      break;
    case "absent":
      delete body.comments;
      break;
    default: {
      const unreachable: never = presence;
      return unreachable;
    }
  }
  return { ...document, package: { ...document.package, document: body } };
};

/**
 * The nodes with every anchor of the comments `ids` removed, and the
 * revision records left holding nothing dropped with them.
 */
const withoutAnchors = (
  nodes: readonly InlineNode[],
  ids: ReadonlySet<number>,
): readonly InlineNode[] => {
  let changed = false;
  const kept: InlineNode[] = [];
  for (const node of nodes) {
    const id = anchorId(node);
    if (id !== undefined && ids.has(id)) {
      changed = true;
      continue;
    }
    const children = childNodes(node);
    const filtered =
      children === undefined ? undefined : withoutAnchors(children, ids);
    if (filtered === children || filtered === undefined) {
      kept.push(node);
      continue;
    }
    changed = true;
    const next = rebuildNode(node, filtered);
    // A record, link, control or wrapper left holding nothing goes with the
    // anchors, as one whose content a deletion takes; one already empty
    // stays.
    if (!isEmptyRecord(next) && !isEmptyContainer(next)) kept.push(next);
  }
  return changed ? kept : nodes;
};

type RestoreAnchorsOptions = {
  document: Document;
  anchors: CommentState["anchors"];
  op: CommentOp;
};
const restoreAnchors = ({
  document,
  anchors,
  op,
}: RestoreAnchorsOptions): Result<Document, DocumentOpRefusal> => {
  let current = document;
  for (const { story, blockId, content } of anchors) {
    const located = locateThroughTextBoxes(current, story, blockId);
    if (!located)
      return fail(
        op,
        "An owned comment paragraph is missing.",
        DOCUMENT_OP_REFUSAL_REASONS.STALE,
      );
    const { location } = located;
    const changed = replaceParagraphs({
      document: current,
      story: located.story,
      at: location,
      count: 1,
      replacement: [
        { ...location.paragraph, content: cloneModel([...content]) },
      ],
    });
    if (changed.isErr())
      return fail(op, changed.error.message, changed.error.reason);
    current = changed.value;
  }
  return Result.ok(current);
};

// The comments created since a restoration was captured, and the document
// without them: the one it was captured against. Undefined when one of them
// is gone.
const withoutCreatedSince = (
  document: Document,
  op: RestoreCommentStateOp,
  ids: ReadonlySet<number>,
): Result<
  { view: Document; created: readonly Comment[] } | undefined,
  DocumentOpRefusal
> => {
  const since = op.createdSince ?? [];
  if (
    !Array.isArray(since) ||
    new Set(since).size !== since.length ||
    since.some((id) => !validId(id) || ids.has(id))
  )
    return fail(op, "The comments created since a restoration are invalid.");
  if (since.length === 0) return Result.ok({ view: document, created: [] });
  const comments = document.package.document.comments ?? [];
  const created: Comment[] = [];
  for (const id of since) {
    const comment = comments.find((entry) => entry.id === id);
    if (comment === undefined) return Result.ok(undefined);
    created.push(comment);
  }
  const later = new Set(since);
  return Result.ok({
    view: withComments(
      document,
      comments.filter(({ id }) => !later.has(id)),
    ),
    created,
  });
};

const restore = (
  document: Document,
  op: RestoreCommentStateOp,
): Result<DocumentEdit, DocumentOpRefusal> => {
  const ids = new Set(op.ids);
  const without = withoutCreatedSince(document, op, ids);
  if (without.isErr()) return Result.err(without.error);
  const since = without.value;
  if (
    since === undefined ||
    ids.size !== op.ids.length ||
    op.ids.some((id) => !validId(id)) ||
    !structurallyEqual(
      capture(since.view, ids, op.expected.anchors),
      op.expected,
    )
  )
    return fail(
      op,
      "The comment inverse is stale.",
      DOCUMENT_OP_REFUSAL_REASONS.STALE,
    );
  if (
    op.state.records.some(
      ({ comment, index }) =>
        !ids.has(comment.id) || !Number.isInteger(index) || index < 0,
    ) ||
    new Set(op.state.records.map(({ comment }) => comment.id)).size !==
      op.state.records.length
  )
    return fail(
      op,
      "The restored comment records do not match the owned identities.",
    );
  if (
    !op.scaffoldIds ||
    !structurallyEqual(scaffoldDelta(op.expected, op.state), op.scaffoldIds)
  )
    return fail(
      op,
      "The comment inverse scaffold identities do not match its owned cuts.",
    );
  const allowed = new Set([
    ...(op.scaffoldIds.revision ?? []).map(
      (id) => `${IDENTITY_SPACES.REVISION}:${id}`,
    ),
    ...(op.scaffoldIds.control ?? []).map(
      (id) => `${IDENTITY_SPACES.CONTROL}:${id}`,
    ),
  ]);
  const identities = (state: CommentState) =>
    identityKeysIn(state.anchors)
      .filter((id) => !allowed.has(id))
      .toSorted();
  if (!structurallyEqual(identities(op.expected), identities(op.state)))
    return fail(
      op,
      "The comment inverse changes an unowned identified record.",
    );
  if (
    op.state.anchors.length !== op.expected.anchors.length ||
    op.state.anchors.some((entry, index) => {
      const expected = op.expected.anchors.at(index);
      if (
        !expected ||
        !sameStory(entry.story, expected.story) ||
        idKey(entry.blockId) !== idKey(expected.blockId)
      )
        return true;
      const seams = new Set([
        ...ownedSeams(entry.content, ids),
        ...ownedSeams(expected.content, ids),
      ]);
      const preserved = (content: readonly ParagraphContent[]) =>
        normalizedWithoutAnchors({ content, ids, seams });
      const unowned = (content: readonly ParagraphContent[]) =>
        leafSpans(content)
          .filter(({ node }) => {
            const id = anchorId(node);
            return id !== undefined && !ids.has(id);
          })
          .map(({ node }) => node);
      return (
        !structurallyEqual(
          preserved(entry.content),
          preserved(expected.content),
        ) ||
        !structurallyEqual(unowned(entry.content), unowned(expected.content))
      );
    })
  )
    return fail(
      op,
      "A comment inverse cannot replace text or unowned anchors.",
    );
  if (
    [...(op.expected.boundaries ?? []), ...(op.state.boundaries ?? [])].some(
      ({ node }) =>
        (node.type !== "commentRangeStart" &&
          node.type !== "commentRangeEnd") ||
        !ids.has(node.id),
    )
  )
    return fail(
      op,
      "A comment inverse can only restore its own markers between blocks.",
    );
  const { view } = since;
  const restoredAnchors = restoreAnchors({
    document: view,
    op,
    anchors: op.state.anchors,
  });
  if (restoredAnchors.isErr()) return restoredAnchors;
  const cleared = withoutCommentBoundaries(restoredAnchors.value, ids);
  const placed =
    cleared && restoreCommentBoundaries(cleared, op.state.boundaries ?? []);
  if (placed === undefined)
    return fail(
      op,
      "A paragraph beside a restored comment marker is missing.",
      DOCUMENT_OP_REFUSAL_REASONS.STALE,
    );
  const comments = (view.package.document.comments ?? []).filter(
    ({ id }) => !ids.has(id),
  );
  for (const { index, comment } of op.state.records) {
    if (index > comments.length)
      return fail(
        op,
        "A restored comment declaration position is stale.",
        DOCUMENT_OP_REFUSAL_REASONS.STALE,
      );
    comments.splice(index, 0, cloneModel(comment));
  }
  if (op.state.listPresence !== "present" && comments.length > 0)
    return fail(
      op,
      "A missing comment list cannot discard unowned definitions.",
    );
  const relationships = [...(placed.package.relationships ?? [])].filter(
    ([, relation]) => !isCommentRelationship(relation.type),
  );
  for (const { index, key, relationship } of op.state.relationships) {
    const existing = op.expected.relationships.find(
      (entry) => entry.key === key,
    );
    if (existing && !structurallyEqual(existing.relationship, relationship))
      return fail(
        op,
        "A comment inverse cannot alter an existing relationship payload.",
      );
    if (
      !isCommentRelationship(relationship.type) ||
      relationship.id !== key ||
      index < 0 ||
      index > relationships.length ||
      relationships.some(([id]) => id === key)
    )
      return fail(
        op,
        "The comment inverse cannot replace an unowned relationship.",
      );
    relationships.splice(index, 0, [key, cloneModel(relationship)]);
  }
  if (op.state.relationshipPresence !== "present" && relationships.length > 0)
    return fail(
      op,
      "A missing relationship map cannot discard unowned relationships.",
    );
  const restored = withComments(placed, comments, op.state.listPresence);
  const pkg = { ...restored.package };
  switch (op.state.relationshipPresence) {
    case "present":
      pkg.relationships = new Map(relationships);
      break;
    case "undefined":
      Reflect.set(pkg, "relationships", undefined);
      break;
    case "absent":
      delete pkg.relationships;
      break;
  }
  // A part the restoration would take away stays where a comment it does not
  // own was made since and needs it.
  const unrelated = unrelatedCommentParts(document);
  if (since.created.length === 0)
    return edited(
      document,
      reconcilePartRelationships({
        document: { ...restored, package: pkg },
        scope: "comments",
        without: unrelated,
        keepUnneeded: true,
      }),
      op,
      ids,
    );
  // Each comment created since takes its place as its creation does: before
  // the first comment with a greater id, its part relationship reconciled.
  let kept = [...comments];
  for (const comment of since.created) {
    const following = kept.findIndex(({ id }) => id > comment.id);
    kept =
      following < 0
        ? [...kept, comment]
        : kept.toSpliced(following, 0, comment);
  }
  return edited(
    document,
    reconcilePartRelationships({
      document: withComments({ ...restored, package: pkg }, kept),
      scope: "comments",
      without: unrelated,
    }),
    op,
    ids,
  );
};

const revisionRange = (
  document: Document,
  story: OpStory,
  revisionId: number,
): { from: TextPosition; to: TextPosition } | undefined => {
  const body = findStoryBody(document, story);
  if (!body) return undefined;
  const spans = storyParagraphs(body).flatMap(({ paragraph }) => {
    const leaves = leafSpans(paragraph.content);
    const position = (gap: Gap): TextPosition => ({
      story,
      blockId: paragraph.paraId ?? "",
      offset: gap.offset,
      zeroWidthBefore: gap.zeroWidthBefore,
    });
    if (
      paragraph.propertyChanges?.some(({ info }) => info.id === revisionId) ||
      paragraph.markPropertyChange?.info.id === revisionId ||
      (paragraph.pPrMark !== undefined &&
        paragraphMarkRecords(paragraph.pPrMark).some(
          ({ info }) => info.id === revisionId,
        ))
    ) {
      const start = leaves.at(0)?.before ?? { offset: 0, zeroWidthBefore: 0 };
      const end = leaves.at(-1)?.after ?? start;
      return [{ from: position(start), to: position(end) }];
    }
    return leaves.flatMap((span) => {
      const selected = [span.node, ...span.ancestors].some(
        (node) =>
          ((node.type === "insertion" ||
            node.type === "deletion" ||
            node.type === "moveFrom" ||
            node.type === "moveTo") &&
            node.info.id === revisionId) ||
          (node.type === "run" &&
            node.propertyChanges?.some(({ info }) => info.id === revisionId)),
      );
      return selected
        ? [{ from: position(span.before), to: position(span.after) }]
        : [];
    });
  });
  const first = spans.at(0);
  const last = spans.at(-1);
  return first && last ? { from: first.from, to: last.to } : undefined;
};

const remainingIds = (document: Document, ids: NewIds | undefined): NewIds => {
  const used = new Set(packageIdentityKeys(document.package));
  return {
    ...(ids?.revision === undefined
      ? {}
      : {
          revision: ids.revision.filter(
            (id) => !used.has(`${IDENTITY_SPACES.REVISION}:${id}`),
          ),
        }),
    ...(ids?.control === undefined
      ? {}
      : {
          control: ids.control.filter(
            (id) => !used.has(`${IDENTITY_SPACES.CONTROL}:${id}`),
          ),
        }),
  };
};

type CommentRange = { from: TextPosition; to: TextPosition };

const orderedCommentBoundaries = (body: DocumentBody, range: CommentRange) => {
  const fromKey = idKey(range.from.blockId);
  const toKey = idKey(range.to.blockId);
  if (fromKey !== "" && toKey !== "") {
    const from = findStoryParagraph(body, fromKey);
    const to = findStoryParagraph(body, toKey);
    if (from === undefined || to === undefined) return undefined;
    if (sameBlockList(from.list, to.list))
      return {
        fromParagraph: from.paragraph,
        toParagraph: to.paragraph,
        order: from.index - to.index,
      };
  }
  // Unnamed endpoints can match a missing paraId. Endpoints in different
  // lists still need the story's full physical order.
  const paragraphs = storyParagraphs(body);
  const fromIndex = paragraphs.findIndex(
    ({ paragraph }) => idKey(paragraph.paraId ?? "") === fromKey,
  );
  const toIndex = paragraphs.findIndex(
    ({ paragraph }) => idKey(paragraph.paraId ?? "") === toKey,
  );
  const from = paragraphs[fromIndex];
  const to = paragraphs[toIndex];
  return from === undefined || to === undefined
    ? undefined
    : {
        fromParagraph: from.paragraph,
        toParagraph: to.paragraph,
        order: fromIndex - toIndex,
      };
};

const create = (
  document: Document,
  op: CreateCommentOp,
  applyOps: ApplyOps,
): Result<DocumentEdit, DocumentOpRefusal> => {
  const comments = document.package.document.comments ?? [];
  if (
    !validId(op.comment.id) ||
    comments.some(({ id }) => id === op.comment.id) ||
    anchorsIn(document).some(({ node }) => anchorId(node) === op.comment.id) ||
    new Set(packageIdentityKeys(document.package)).has(
      `${IDENTITY_SPACES.REVISION}:${op.comment.id}`,
    )
  )
    return fail(
      op,
      "The fresh comment identity is invalid or already used.",
      DOCUMENT_OP_REFUSAL_REASONS.ID_COLLISION,
    );
  if (Object.hasOwn(op.comment, "parentId"))
    return fail(
      op,
      "Comment parent ownership belongs to the anchor discriminator.",
    );
  if (
    op.comment.content.length === 0 ||
    op.comment.content.some(
      ({ paraId }) => paraId === undefined || !isParaId(paraId),
    )
  )
    return fail(
      op,
      "Comment paragraphs need explicit package paragraph identities.",
      DOCUMENT_OP_REFUSAL_REASONS.INVALID_BLOCK_ID,
    );
  let comment: Comment = cloneModel(op.comment);
  let positions: {
    at: TextPosition;
    content: ParagraphContent[];
    /** The thread's marker a reply's goes beside, and on which side. */
    beside?: { leaf: LeafSpan; side: "after" | "before" } | undefined;
  }[] = [];
  let range: CommentRange | undefined;
  switch (op.anchor.kind) {
    case "reply": {
      const parentId = op.anchor.parentId;
      if (!comments.some(({ id }) => id === parentId))
        return fail(op, "The parent comment does not exist.");
      comment = { ...comment, parentId: op.anchor.parentId };
      // Loaded replies may carry no body markers of their own; the thread is
      // anchored by its nearest anchored ancestor, as for any unanchored reply.
      const anchors = anchorsIn(document);
      const parentById = new Map(
        comments.map(({ id, parentId: owner }) => [id, owner]),
      );
      const visited = new Set<number>();
      let anchorOwner: number | undefined = parentId;
      let parentAnchors: typeof anchors = [];
      while (anchorOwner !== undefined && !visited.has(anchorOwner)) {
        visited.add(anchorOwner);
        const owner = anchorOwner;
        parentAnchors = anchors.filter(({ node }) => anchorId(node) === owner);
        if (parentAnchors.length > 0) break;
        const next = parentById.get(owner);
        anchorOwner =
          typeof next === "number" && parentById.has(next) ? next : undefined;
      }
      if (parentAnchors.length === 0)
        return fail(
          op,
          "The parent comment has no representable owned anchors.",
        );
      const threadOwner = anchorOwner ?? parentId;
      const isUnder = (id: number): boolean => {
        const seen = new Set<number>();
        let current = parentById.get(id);
        while (current !== undefined && !seen.has(current)) {
          if (current === threadOwner) return true;
          seen.add(current);
          current = parentById.get(current);
        }
        return false;
      };
      // The path from the anchor owner down to a comment of its thread.
      const pathOf = (id: number, parent: number | undefined): number[] => {
        const path = [id];
        const seen = new Set<number>([id]);
        let current = parent;
        while (
          current !== undefined &&
          current !== threadOwner &&
          !seen.has(current)
        ) {
          path.unshift(current);
          seen.add(current);
          current = parentById.get(current);
        }
        return path;
      };
      const own = pathOf(comment.id, parentId);
      // Whether a comment comes first in the thread's order: depth first,
      // siblings by id, a parent before its replies.
      const precedes = (id: number): boolean => {
        const theirs = pathOf(id, parentById.get(id));
        for (const [index, step] of theirs.entries()) {
          const mine = own[index];
          if (mine === undefined) return false;
          if (step !== mine) return step < mine;
        }
        return true;
      };
      // An owner's marker after a paragraph's text: the reply's goes at that
      // text's end, before the markers of the thread's later comments there.
      const gapBeforeLaterThread = (span: StoryAnchorSpan): ThreadGap => {
        let gap = span.before;
        let leaf: StoryAnchorSpan = span;
        for (const previous of anchors
          .slice(0, anchors.indexOf(span))
          .toReversed()) {
          const id = anchorId(previous.node);
          if (previous.betweenBlocks === true) continue;
          if (
            id === undefined ||
            !sameStory(previous.story, span.story) ||
            idKey(previous.blockId) !== idKey(span.blockId) ||
            compareGaps(previous.after, gap) !== 0 ||
            !isUnder(id) ||
            precedes(id)
          )
            break;
          gap = previous.before;
          leaf = previous;
        }
        return { gap, leaf, side: "before" };
      };
      // A reply's marker follows the owner's one and the markers of the
      // thread's comments that come before it, so concurrent replies land in
      // the same order whichever applies first. A reply's own markers stand
      // in paragraphs: beside an owner's marker between blocks, at the edge
      // of the text that marker is placed at.
      const gapAfterThread = (span: StoryAnchorSpan): ThreadGap => {
        if (trailingBoundaries.has(span)) return gapBeforeLaterThread(span);
        let gap = span.after;
        let leaf: StoryAnchorSpan = span;
        for (const next of anchors.slice(anchors.indexOf(span) + 1)) {
          const id = anchorId(next.node);
          if (next.betweenBlocks === true) continue;
          if (
            id === undefined ||
            !sameStory(next.story, span.story) ||
            idKey(next.blockId) !== idKey(span.blockId) ||
            compareGaps(next.before, gap) !== 0 ||
            !isUnder(id) ||
            !precedes(id)
          )
            break;
          gap = next.after;
          leaf = next;
        }
        return { gap, leaf, side: "after" };
      };
      positions = parentAnchors.toReversed().map((span) => {
        const { story, blockId, node } = span;
        const { gap: after, leaf, side } = gapAfterThread(span);
        switch (node.type) {
          case "commentRangeStart":
          case "commentRangeEnd":
          case "commentReference":
            return {
              at: {
                story,
                blockId,
                offset: after.offset,
                zeroWidthBefore: after.zeroWidthBefore,
              },
              content: [{ type: node.type, id: comment.id }],
              beside: leaf.betweenBlocks === true ? undefined : { leaf, side },
            };
          default:
            return {
              at: {
                story,
                blockId,
                offset: after.offset,
                zeroWidthBefore: after.zeroWidthBefore,
              },
              content: [],
            };
        }
      });
      break;
    }
    case "revision": {
      const revisionId = op.anchor.revisionId;
      if (!validId(revisionId) || comments.some(({ id }) => id === revisionId))
        return fail(
          op,
          "Revision association cannot ambiguously name a comment parent.",
        );
      range = revisionRange(document, op.anchor.story, op.anchor.revisionId);
      if (!range)
        return fail(
          op,
          "The associated revision has no representable source range.",
        );
      comment = { ...comment, parentId: op.anchor.revisionId };
      if (
        range.from.blockId === range.to.blockId &&
        range.from.offset === range.to.offset &&
        range.from.zeroWidthBefore === range.to.zeroWidthBefore
      ) {
        positions = [
          {
            at: range.from,
            content: [{ type: "commentReference", id: comment.id }],
          },
        ];
        range = undefined;
      }
      break;
    }
    case "point":
      positions = [
        {
          at: op.anchor.at,
          content: [{ type: "commentReference", id: comment.id }],
        },
      ];
      break;
    case "range":
      range = { from: op.anchor.from, to: op.anchor.to };
      break;
    default: {
      const unreachable: never = op.anchor;
      void unreachable;
      return fail(op, "The comment anchor discriminator is invalid.");
    }
  }
  if (range) {
    if (!sameStory(range.from.story, range.to.story))
      return fail(
        op,
        "A comment range must stay in one story.",
        DOCUMENT_OP_REFUSAL_REASONS.CROSS_BLOCK_RANGE,
      );
    const body = findStoryBody(document, range.from.story);
    if (!body)
      return fail(
        op,
        "The comment story does not exist.",
        DOCUMENT_OP_REFUSAL_REASONS.BLOCK_NOT_FOUND,
      );
    const boundaries = orderedCommentBoundaries(body, range);
    if (boundaries === undefined)
      return fail(
        op,
        "A comment boundary paragraph does not exist.",
        DOCUMENT_OP_REFUSAL_REASONS.BLOCK_NOT_FOUND,
      );
    const { fromParagraph, toParagraph, order } = boundaries;
    const fromGap = gapOf(
      fromParagraph.content,
      range.from,
      ZERO_WIDTH_DEFAULTS.INSERTION,
    );
    const toGap = gapOf(
      toParagraph.content,
      range.to,
      ZERO_WIDTH_DEFAULTS.INSERTION,
    );
    if (order > 0 || (order === 0 && compareGaps(fromGap, toGap) > 0))
      return fail(
        op,
        "A comment range cannot run backwards.",
        DOCUMENT_OP_REFUSAL_REASONS.INVALID_OFFSET,
      );
    positions = [
      {
        at: { ...range.to, zeroWidthBefore: toGap.zeroWidthBefore },
        content: [
          { type: "commentRangeEnd", id: comment.id },
          { type: "commentReference", id: comment.id },
        ],
      },
      {
        at: { ...range.from, zeroWidthBefore: fromGap.zeroWidthBefore },
        content: [{ type: "commentRangeStart", id: comment.id }],
      },
    ];
  }
  // A new comment goes before the first one with a greater id, so concurrent
  // creations take the same places in whichever order they apply.
  const following = comments.findIndex(({ id }) => id > comment.id);
  let current = withComments(
    document,
    following < 0
      ? [...comments, comment]
      : comments.toSpliced(following, 0, comment),
  );
  for (const { at, content, beside } of positions) {
    const inserted = applyOps(current, [
      {
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at,
        slice:
          beside === undefined
            ? sliceWithinContainers(current, at, content)
            : sliceBesideMarker({ document: current, at, content, ...beside }),
        newIds: remainingIds(current, op.newIds),
      },
    ]);
    if (inserted.isErr()) return Result.err(inserted.error);
    current = inserted.value.document;
  }
  return edited(document, current, op, new Set([comment.id]));
};

export const applyCommentOp = (
  document: Document,
  op: CommentOp,
  applyOps: ApplyOps,
): Result<DocumentEdit, DocumentOpRefusal> => {
  if (op.type === DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE) {
    if (
      !Array.isArray(op.ids) ||
      !op.expected ||
      !op.state ||
      !Array.isArray(op.expected.relationships) ||
      !Array.isArray(op.state.relationships) ||
      !Array.isArray(op.expected.records) ||
      !Array.isArray(op.expected.anchors) ||
      !Array.isArray(op.state.records) ||
      !Array.isArray(op.state.anchors)
    )
      return fail(op, "The comment inverse payload is invalid.");
    return restore(document, op);
  }
  const issue = commentDocumentIssue(document, "all");
  if (
    issue &&
    !(
      op.type === DOCUMENT_OP_TYPES.DELETE_COMMENT &&
      isCommentExhausted({ type: "document", document, id: op.id })
    )
  )
    return fail(op, issue);
  const orphans = orphanRootCommentIds(document);
  if (
    op.type === DOCUMENT_OP_TYPES.DELETE_COMMENT &&
    hasUnaddressedBoundary(document, new Set(threadIds(document, op.id)))
  )
    return fail(
      op,
      "A comment with a range marker between blocks in a text box cannot be removed.",
    );
  if (op.type === DOCUMENT_OP_TYPES.CREATE_COMMENT) {
    if (op.anchor?.kind === "reply" && orphans.has(op.anchor.parentId))
      return fail(
        op,
        "A comment without a source anchor is preserved read-only.",
      );
    if (
      !op.comment ||
      typeof op.comment.author !== "string" ||
      !Array.isArray(op.comment.content) ||
      !op.anchor ||
      typeof op.anchor !== "object"
    )
      return fail(op, "The comment creation payload is invalid.");
    return create(
      document,
      {
        ...op,
        comment: {
          ...op.comment,
          ...(op.anchor.kind === "reply"
            ? {}
            : {
                anchorKind:
                  op.anchor.kind === "point" ||
                  (op.anchor.kind === "range" &&
                    sameStory(op.anchor.from.story, op.anchor.to.story) &&
                    op.anchor.from.blockId === op.anchor.to.blockId &&
                    op.anchor.from.offset === op.anchor.to.offset)
                    ? "point"
                    : "range",
              }),
        },
      },
      applyOps,
    );
  }
  const comments = document.package.document.comments ?? [];
  const comment = comments.find(({ id }) => id === op.id);
  if (!comment) return fail(op, "The comment does not exist.");
  if (
    orphans.has(comment.id) &&
    !(
      op.type === DOCUMENT_OP_TYPES.DELETE_COMMENT &&
      isCommentExhausted({ type: "document", document, id: comment.id })
    )
  )
    return fail(
      op,
      "A comment without a source anchor is preserved read-only.",
    );
  if (op.type === DOCUMENT_OP_TYPES.UPDATE_COMMENT_CONTENT) {
    if (
      !Array.isArray(op.content) ||
      op.content.length === 0 ||
      op.content.some(({ paraId }) => paraId === undefined || !isParaId(paraId))
    )
      return fail(
        op,
        "Comment content needs explicit paragraph identities.",
        DOCUMENT_OP_REFUSAL_REASONS.INVALID_BLOCK_ID,
      );
    if (
      op.patch &&
      Object.keys(op.patch).some(
        (key) =>
          key !== "author" &&
          key !== "initials" &&
          key !== "date" &&
          key !== "suggestionId",
      )
    )
      return fail(op, "A content edit cannot change comment ownership.");
    // A comment joins a suggestion only when the suggestion proposes it.
    if (
      op.patch !== undefined &&
      Object.hasOwn(op.patch, "suggestionId") &&
      op.patch.suggestionId !== null
    )
      return fail(op, "Only a suggestion can propose a comment.");
    if (
      op.patch &&
      Object.hasOwn(op.patch, "author") &&
      (op.patch.author === null || op.patch.author === undefined)
    )
      return fail(op, "A comment must retain an author.");
    const updated = {
      ...comment,
      ...applyFormattingPatch(
        {
          author: comment.author,
          ...(Object.hasOwn(comment, "initials")
            ? { initials: comment.initials }
            : {}),
          ...(Object.hasOwn(comment, "date") ? { date: comment.date } : {}),
          ...(Object.hasOwn(comment, "suggestionId")
            ? { suggestionId: comment.suggestionId }
            : {}),
        },
        op.patch ?? {},
      ),
      content: cloneModel([...op.content]),
    };
    if (op.patch?.initials === null) delete updated.initials;
    if (op.patch?.date === null) delete updated.date;
    if (op.patch?.suggestionId === null) delete updated.suggestionId;
    return edited(
      document,
      withComments(
        document,
        comments.map((value) => (value === comment ? updated : value)),
      ),
      op,
      new Set([comment.id]),
    );
  }
  if (op.type === DOCUMENT_OP_TYPES.SET_COMMENT_RESOLUTION) {
    if (op.status !== "open" && op.status !== "resolved")
      return fail(op, "Comment resolution status is invalid.");
    return edited(
      document,
      withComments(
        document,
        comments.map((value) =>
          value === comment
            ? { ...comment, done: op.status === "resolved" }
            : value,
        ),
      ),
      op,
      new Set([comment.id]),
    );
  }
  const parentIsComment =
    comment.parentId !== undefined &&
    comments.some(({ id }) => id === comment.parentId);
  if (
    (op.scope !== "thread" && op.scope !== "reply") ||
    (op.scope === "reply") !== parentIsComment
  )
    return fail(
      op,
      "Comment deletion scope must match root or reply ownership.",
    );
  const ids = new Set([comment.id]);
  for (let previousSize = -1; previousSize !== ids.size;) {
    previousSize = ids.size;
    for (const value of comments)
      if (value.parentId !== undefined && ids.has(value.parentId))
        ids.add(value.id);
  }
  let current = document;
  for (const story of documentStories(document)) {
    for (const { paragraph } of paragraphsThroughTextBoxes(document, story)) {
      const seams = new Set(ownedSeams(paragraph.content, ids));
      if (seams.size === 0) continue;
      const content = normalizedWithoutAnchors({
        content: paragraph.content,
        ids,
        seams,
      });
      if (content === paragraph.content) continue;
      const changed = restoreAnchors({
        document: current,
        op,
        anchors: [
          {
            story,
            blockId: paragraph.paraId ?? "",
            content: asParagraphContent(content),
          },
        ],
      });
      if (changed.isErr()) return changed;
      current = changed.value;
    }
  }
  const unbounded = withoutCommentBoundaries(current, ids);
  if (unbounded === undefined)
    return fail(op, "The section view cannot follow the comment's removal.");
  current = unbounded;
  return edited(
    document,
    withComments(
      current,
      comments.filter(({ id }) => !ids.has(id)),
      comments.every(({ id }) => ids.has(id)) ? "absent" : "present",
    ),
    op,
    ids,
  );
};
