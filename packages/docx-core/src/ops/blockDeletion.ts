/** Whole-paragraph deletion within one block list, including its final paragraph. */
import { panic, Result } from "better-result";

import type {
  BlockContent,
  Document,
  DocumentBody,
  Paragraph,
  ParagraphContent,
  ParagraphPropertyChange,
  Table,
} from "../model/document";
import {
  blockListAt,
  blockListEndsInParagraph,
  isInTableCell,
  ownBlockListAnchor,
  type ParagraphLocation,
  sameBlockList,
  storyBody,
  storyParagraphs,
} from "./blocks";
import { newlyExhaustedCommentIds, retireThreads, TAKE_BACK } from "./comments";
import { combineEditEffects, combineEdits, type DocumentEdit } from "./edits";
import { structurallyEqual } from "./equality";
import { freshenIdentities } from "./identity";
import { idKey } from "./ids";
import {
  asParagraphContent,
  childNodes,
  type InlineNode,
  isCommentAnchor,
  isCommentAnchorCarrierType,
  isEmptyContainer,
  rebuildNode,
} from "./leaves";
import { asMoveHalf } from "./moves";
import { automaticNoteMarkRuns } from "./noteMarks";
import {
  isRangeBoundary,
  type ParagraphContentVerdict,
  paragraphHoldsContent,
  paragraphHoldsContentOnceAccepted,
  paragraphLength,
} from "./offsets";
import { findStoryParagraph } from "./paragraphLocator";
import { identitiesOutside } from "./paragraphPrimitive";
import {
  getParagraphPropertySnapshot,
  registerStatedParagraphFormatting,
} from "./paragraphPropertySnapshot";
import { pendingJoinsRunWordsInto } from "./pendingJoins";
import {
  blockFollower,
  isBlockBoundary,
  isBoundary,
  keepsParagraphBoundaryGap,
  lastBlockPastBoundaries,
  paragraphBoundaryReceiverIndex,
  paragraphRemains,
  planParagraphBoundaryRemoval,
  withBoundariesOutsideDeletion,
} from "./rangeBoundaries";
import {
  DOCUMENT_OP_REFUSAL_REASONS,
  DocumentOpRefusal,
  pendingParagraphMarkReason,
} from "./refusal";
import type { ApplyOps } from "./resolve";
import {
  foldedParagraphPropertyChange,
  isRemovedRevisionNode,
  paragraphPropertiesOf,
  paragraphPropertyChange,
  paragraphPropertyFoldConflict,
  reviewFieldsOf,
  sameParagraphProperties,
  stampInfo,
  takesOverOtherSuggestion,
  withMarkFormatting,
  withReviewFields,
  WRAP_KINDS,
  wrapTracked,
} from "./review";
import {
  isOwnRecord,
  recordedOnlyBy,
  type RevisionOwner,
} from "./revisionOwner";
import {
  type DeleteBlocksOp,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type NoteStory,
  OP_STORIES,
  type OpStory,
  type ParagraphAbsorption,
  REVISION_DECISIONS,
  type RevisionStamp,
  SECTION_BOUNDARY_POLICIES,
  type SetContainerBlocksOp,
  type SetSectionEndpointOp,
} from "./types";

/** Which comments a lookup names: a set, or one read only when asked. */
type CommentIdLookup = Pick<ReadonlySet<number>, "has">;

type DeletedContentOptions = {
  paragraph: Paragraph;
  stamp: RevisionStamp;
  rangedComments: CommentIdLookup;
  noteKind?: NoteStory["kind"] | undefined;
};

/**
 * One paragraph's content as its tracked deletion leaves it, split around
 * the range boundaries that stand outside. Direct deletion keeps those
 * boundaries, bare comment anchors and source-owned automatic note marks in
 * document order, as accepting the tracked deletion does.
 */
export const deletedContent = ({
  paragraph,
  stamp,
  rangedComments,
  noteKind,
}: DeletedContentOptions):
  | {
      kind: "deleted";
      content: ParagraphContent[];
      standing: InlineNode[];
      /** Whether the deletion marks a run, not only empty containers. */
      recordsContent: boolean;
    }
  | { kind: "unchanged"; standing: InlineNode[] }
  | { kind: "refused"; reason: DocumentOpRefusal["reason"] } => {
  // A comment's reference stands with its range's end, which the deletion
  // leaves standing wherever that end is; a point comment's reference is its
  // only anchor, which the deletion takes, as `w:del` around the run that
  // carries `w:commentReference`. Accepting it retires the comment, as
  // deleting the paragraph directly does; rejecting keeps it.
  const wrapped = wrapTracked({
    items: paragraph.content,
    // The block deletion places boundaries and accounts for content using
    // its own revision id. A prior operation keeps its independent record.
    adjacentRecords: "separate",
    from: { offset: 0, zeroWidthBefore: 0 },
    to: {
      offset: paragraphLength(paragraph),
      zeroWidthBefore: Number.MAX_SAFE_INTEGER,
    },
    kind: WRAP_KINDS.DELETION,
    stamp,
    commentAnchors: "stand",
    takenReferences: pointReferenceIds(paragraph.content, rangedComments),
  });
  if (wrapped.kind === "refused") return wrapped;
  if (wrapped.kind === "unchanged")
    return {
      kind: "unchanged",
      standing: standingIn({
        nodes: paragraph.content,
        split: new Set(),
        created: () => false,
        noteKind,
      }),
    };
  const created = (node: InlineNode) =>
    node.type === "deletion" && node.info.id === stamp.id;
  const { nodes, standing } = withBoundariesOutsideDeletion(
    wrapped.content,
    created,
  );
  const stands = standingIn({
    nodes,
    split: new Set(standing),
    created,
    noteKind,
  });
  // What the deletion records is judged once the boundaries left it: a
  // paragraph holding nothing else gets no record.
  const records = nodesWhere(nodes, created);
  if (records.length === 0) return { kind: "unchanged", standing: stands };
  return {
    kind: "deleted",
    content: asParagraphContent(nodes),
    standing: stands,
    recordsContent: records.some((record) =>
      childNodes(record)?.some((child) => !isEmptyContainer(child)),
    ),
  };
};

/** The nodes of `nodes` that `matches`, in document order, none inside another. */
const nodesWhere = (
  nodes: readonly InlineNode[],
  matches: (node: InlineNode) => boolean,
): InlineNode[] =>
  nodes.flatMap((node) =>
    matches(node) ? [node] : nodesWhere(childNodes(node) ?? [], matches),
  );

/** Whether `paragraph`'s own mark is pending deletion, as a move's source too. */
const markPendingDeletion = ({ pPrMark }: Paragraph): boolean =>
  pPrMark?.kind === "del" || pPrMark?.kind === "moveFrom";

/** Whether accepting every change takes `paragraph`'s own mark. */
export const markGoes = (paragraph: Paragraph): boolean =>
  markPendingDeletion(paragraph) || paragraph.pPrMark?.deletion !== undefined;

/**
 * The index past the paragraphs from `index` on that accepting every change
 * leaves nothing of: their marks go, they keep no content once accepted, and
 * no section break ends among them. What runs on from before `index` reaches
 * the block there.
 */
export const pastParagraphsGoingWhole = (
  blocks: readonly BlockContent[],
  index: number,
): number => {
  let past = index;
  for (;;) {
    const block = blocks[past];
    if (
      block?.type !== "paragraph" ||
      !markGoes(block) ||
      block.sectionProperties !== undefined ||
      paragraphHoldsContentOnceAccepted(block)
    )
      return past;
    past += 1;
  }
};

/** How many anchors of each comment stand anywhere in `value`. */
const commentAnchorCounts = (
  value: unknown,
  counts = new Map<number, number>(),
): Map<number, number> => {
  if (Array.isArray(value)) {
    for (const item of value) commentAnchorCounts(item, counts);
    return counts;
  }
  if (typeof value !== "object" || value === null) return counts;
  const type: unknown = Reflect.get(value, "type");
  const id: unknown = Reflect.get(value, "id");
  if (
    typeof type === "string" &&
    isCommentAnchorCarrierType(type) &&
    typeof id === "number"
  )
    counts.set(id, (counts.get(id) ?? 0) + 1);
  for (const item of Object.values(value)) commentAnchorCounts(item, counts);
  return counts;
};

type HeldCommentsOptions = {
  body: DocumentBody;
  paragraphs: readonly Paragraph[];
};

/**
 * The comments every anchor of which stands in `paragraphs`: removing them
 * leaves nothing of those comments, which retire with them, as a direct
 * deletion retires the comments it covers whole.
 */
const commentsHeldBy = ({
  body,
  paragraphs,
}: HeldCommentsOptions): ReadonlySet<number> => {
  const within = commentAnchorCounts(paragraphs);
  // Most deletions hold no anchor: the rest of the story is not read then.
  if (within.size === 0) return new Set();
  const everywhere = commentAnchorCounts(body.content);
  return new Set(
    [...within].flatMap(([id, count]) =>
      everywhere.get(id) === count ? [id] : [],
    ),
  );
};

/** Whether `node` is an anchor of one of the comments `held`. */
const isHeldAnchor = (node: InlineNode, held: ReadonlySet<number>): boolean =>
  isCommentAnchor(node) && held.has(node.id);

type AddedWholeOptions = {
  paragraph: Paragraph;
  owner: RevisionOwner;
  /** Comments wholly in the paragraphs removed: their anchors go too. */
  held: ReadonlySet<number>;
};

/**
 * Whether `owner`'s pending insertion added `paragraph` whole: its mark
 * and every word, with no one else's suggestion in it and no range boundary
 * standing in it, which removing the paragraph would lose, but the anchors
 * of comments `held` in what is removed.
 */
const addedWholeBy = ({ paragraph, owner, held }: AddedWholeOptions): boolean =>
  paragraph.pPrMark?.kind === "ins" &&
  paragraph.pPrMark.deletion === undefined &&
  isOwnRecord(paragraph.pPrMark.info, owner) &&
  paragraph.content.every(
    (item) =>
      (item.type === "insertion" && isOwnRecord(item.info, owner)) ||
      isHeldAnchor(item, held),
  ) &&
  !holdsRangeBoundary(paragraph.content, held) &&
  recordedOnlyBy(paragraph, owner);

type TakenOverBreakOptions = {
  /** The paragraph right before `paragraphs`. */
  broken: Paragraph;
  /** The paragraphs deleted, the last ones of their container. */
  paragraphs: readonly Paragraph[];
  owner: RevisionOwner;
  /** Comments wholly in `paragraphs`: rejecting the insertion retires them. */
  held: ReadonlySet<number>;
};

/**
 * The records whose rejection takes back `owner`'s insertion after the
 * container's last paragraph, if `paragraphs` are what it added: it gave the
 * paragraph before them (`broken`) a new break of its own, rejected into the
 * paragraph after it (`survivor: "first"`), each paragraph but the last an
 * added one, and the last one the words, with the former mark taken over.
 * Deleting them is rejecting those records, as deleting one's own insertion
 * removes it: `broken` keeps its identity and gets that mark and its
 * properties back. A record the former mark already carried stays on it.
 */
const takenOverBreakRecords = ({
  broken,
  paragraphs,
  owner,
  held,
}: TakenOverBreakOptions): number[] | undefined => {
  const mark = broken.pPrMark;
  const last = paragraphs.at(-1);
  if (
    last === undefined ||
    mark?.kind !== "ins" ||
    mark.deletion !== undefined ||
    mark.survivor !== "first" ||
    !isOwnRecord(mark.info, owner) ||
    broken.sectionProperties !== undefined ||
    !paragraphs
      .slice(0, -1)
      .every((paragraph) => addedWholeBy({ paragraph, owner, held }))
  )
    return undefined;
  const { pPrMark: formerMark, ...words } = last;
  if (
    (formerMark !== undefined &&
      (formerMark.kind !== "ins" || formerMark.deletion !== undefined)) ||
    !last.content.every(
      (item) =>
        (item.type === "insertion" && isOwnRecord(item.info, owner)) ||
        isHeldAnchor(item, held),
    ) ||
    holdsRangeBoundary(last.content, held) ||
    !recordedOnlyBy(words, owner)
  )
    return undefined;
  const ids = [mark.info.id];
  for (const paragraph of paragraphs) {
    if (paragraph !== last && paragraph.pPrMark !== undefined)
      ids.push(paragraph.pPrMark.info.id);
    for (const item of paragraph.content)
      if (item.type === "insertion") ids.push(item.info.id);
    for (const change of paragraph.propertyChanges ?? [])
      ids.push(change.info.id);
    if (paragraph.markPropertyChange !== undefined)
      ids.push(paragraph.markPropertyChange.info.id);
  }
  return ids;
};

/**
 * Whether a range boundary stands anywhere among `nodes`, but an anchor of a
 * comment `held` in what is removed.
 */
const holdsRangeBoundary = (
  nodes: readonly InlineNode[],
  held: ReadonlySet<number> = new Set(),
): boolean =>
  nodes.some(
    (node) =>
      (isBoundary(node) && !isHeldAnchor(node, held)) ||
      holdsRangeBoundary(childNodes(node) ?? [], held),
  );

/**
 * The ids of the comment references in `nodes` whose comment has no range
 * (`rangedComments` names those that do): a point comment, whose reference
 * is its only anchor.
 */
const pointReferenceIds = (
  nodes: readonly InlineNode[],
  rangedComments: CommentIdLookup,
): ReadonlySet<number> => {
  const ids = new Set<number>();
  const visit = (items: readonly InlineNode[]): void => {
    for (const node of items) {
      if (node.type === "commentReference" && !rangedComments.has(node.id))
        ids.add(node.id);
      visit(childNodes(node) ?? []);
    }
  };
  visit(nodes);
  return ids;
};

/** The ids of the comments whose range ends somewhere in `value`. */
export const rangeEndIdsIn = (
  value: unknown,
  ids: Set<number> = new Set(),
): Set<number> => {
  if (Array.isArray(value)) {
    for (const item of value) rangeEndIdsIn(item, ids);
    return ids;
  }
  if (typeof value !== "object" || value === null) return ids;
  const id: unknown = Reflect.get(value, "id");
  if (
    Reflect.get(value, "type") === "commentRangeEnd" &&
    typeof id === "number"
  )
    ids.add(id);
  for (const item of Object.values(value)) rangeEndIdsIn(item, ids);
  return ids;
};

/**
 * The ids of the comments whose range ends in `value`, read the first time a
 * comment is asked about: a deletion asks only for the comment references it
 * takes, and most take none, so a story is not read whole for each one.
 */
const rangeEndIdsReadWhenAsked = (value: unknown): CommentIdLookup => {
  let ids: ReadonlySet<number> | undefined;
  return { has: (id) => (ids ??= rangeEndIdsIn(value)).has(id) };
};

type StandingDeletionOptions = {
  nodes: readonly InlineNode[];
  split: ReadonlySet<InlineNode>;
  created: (node: InlineNode) => boolean;
  noteKind: NoteStory["kind"] | undefined;
};

const ownedNoteMarks = (
  nodes: readonly InlineNode[],
  kind: NoteStory["kind"] | undefined,
) =>
  kind === undefined
    ? []
    : automaticNoteMarkRuns(nodes).filter(({ content }) =>
        content.some(
          (node) => node.type === "noteMarker" && node.kind === kind,
        ),
      );

/**
 * Keep the split boundaries, bare comment anchors and owned note marks in
 * source order. From a deletion wrapper, only the note's automatic mark
 * survives. A container holding a standing comment anchor keeps its shape.
 */
const standingIn = ({
  nodes,
  split,
  created,
  noteKind,
}: StandingDeletionOptions): InlineNode[] =>
  nodes.flatMap((node): InlineNode[] => {
    if (split.has(node) || isCommentAnchor(node)) return [node];
    if (node.type === "run" || created(node) || isRemovedRevisionNode(node))
      return ownedNoteMarks([node], noteKind);
    const inner = standingIn({
      nodes: childNodes(node) ?? [],
      split,
      created,
      noteKind,
    });
    return inner.length > 0 &&
      (node.type === "hyperlink" ||
        node.type === "inlineSdt" ||
        node.type === "inlineWrapper") &&
      holdsCommentAnchorIn(inner)
      ? [rebuildNode(node, inner)]
      : inner;
  });

/** Whether a comment anchor stands among `nodes`, at any depth. */
const holdsCommentAnchorIn = (nodes: readonly InlineNode[]): boolean =>
  nodes.some(
    (node) =>
      isCommentAnchor(node) || holdsCommentAnchorIn(childNodes(node) ?? []),
  );

/**
 * The properties one paragraph hands another when a deletion takes its mark:
 * what it states, as a reopened file reads it, never the indentation its
 * style or list level projects onto it.
 */
const handedOverProperties = (paragraph: Paragraph) =>
  paragraphPropertiesOf(getParagraphPropertySnapshot(paragraph));

/** Only what a direct deletion leaves is read off its tracked form. */
const DIRECT_DELETION_STAMP: RevisionStamp = {
  id: Number.MAX_SAFE_INTEGER,
  author: "",
  date: "",
};

/** The paragraph a table offers a mark running into it, and the tables on its path. */
export type TableRunInTarget = {
  receiver: Paragraph;
  tables: readonly Table[];
};

type TableRunInBoundary =
  | { type: "receiver"; target: TableRunInTarget }
  | { type: "blocked"; reason: "review"; review: "insertion" | "other" }
  | { type: "blocked"; reason: "section" | "structure" };

/** The first-cell path, including why it cannot receive paragraph content. */
export const paragraphTableRunInBoundary = (
  paragraph: Paragraph,
  table: Table,
): TableRunInBoundary => {
  if (paragraph.sectionProperties !== undefined)
    return { type: "blocked", reason: "section" };
  const tables: Table[] = [];
  let current = table;
  let review: "clear" | "insertion" | "other" = "clear";
  for (;;) {
    const row = current.rows.at(0),
      cell = row?.cells.at(0);
    if (row === undefined || cell === undefined)
      return { type: "blocked", reason: "structure" };
    if (
      row.structuralChange?.type === "tableRowDeletion" ||
      (cell.structuralChange !== undefined &&
        cell.structuralChange.type !== "tableCellInsertion")
    ) {
      review = "other";
    } else if (
      review === "clear" &&
      (row.structuralChange?.type === "tableRowInsertion" ||
        cell.structuralChange?.type === "tableCellInsertion")
    ) {
      review = "insertion";
    }
    tables.push(current);
    const target = cell.content.at(0);
    if (target?.type === "paragraph") {
      if (target.sectionProperties !== undefined)
        return { type: "blocked", reason: "section" };
      if (review !== "clear")
        return { type: "blocked", reason: "review", review };
      return { type: "receiver", target: { receiver: target, tables } };
    }
    if (target?.type !== "table")
      return { type: "blocked", reason: "structure" };
    current = target;
  }
};

/**
 * Whether the mark of `paragraph`, which `table` follows in `blocks`, can be
 * resolved away: the block list goes on ending with a paragraph, through a
 * block content control that ends it and past the range boundaries after
 * it, which mark a position rather than end the list, and the table has a
 * paragraph to receive what runs in. A tracked deletion before a table is
 * admitted only where this holds, so each decision on it resolves.
 */
export const markBeforeTableResolves = ({
  blocks,
  boundary,
}: {
  blocks: readonly BlockContent[];
  boundary: TableRunInBoundary;
}): boolean =>
  boundary.type === "receiver" &&
  blockListEndsInParagraph(
    blocks.slice(
      0,
      blocks.findLastIndex((block) => !isBlockBoundary(block)) + 1,
    ),
  );

type SectionEndpointRemovalOptions = {
  story: OpStory;
  location: ParagraphLocation;
};

type SectionEndpointRemoval = {
  ops: SetSectionEndpointOp[];
  /** The paragraph once its break is gone. */
  paragraph: Paragraph;
};

/**
 * The section break a body paragraph's mark carries, removed on its own:
 * the sections on either side become one under the later section's
 * properties. A paragraph with no break, or one in a table cell or another
 * story, where no section ends, gets no operation.
 */
export const sectionEndpointRemoval = ({
  story,
  location,
}: SectionEndpointRemovalOptions): SectionEndpointRemoval => {
  const { paragraph } = location;
  if (
    story !== OP_STORIES.MAIN ||
    isInTableCell(location) ||
    paragraph.paraId === undefined ||
    paragraph.sectionProperties === undefined
  )
    return { ops: [], paragraph };
  const { sectionProperties, ...withoutBreak } = paragraph;
  return {
    ops: [
      {
        type: DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT,
        endpoint: { type: "paragraph", blockId: paragraph.paraId },
        expected: { type: "present", value: sectionProperties },
        properties: { type: "omitted" },
      },
    ],
    paragraph: withoutBreak,
  };
};

/**
 * The section break the paragraph at `location` ends, taken off on its own
 * before a replacement of the blocks around it, which moves no break: as
 * {@link sectionEndpointRemoval} does in the main body, and elsewhere by
 * replacing the paragraph alone.
 */
export const sectionBreakTakenFirst = (
  story: OpStory,
  location: ParagraphLocation,
): { ops: DocumentOp[]; paragraph: Paragraph } => {
  const { paragraph } = location;
  if (paragraph.sectionProperties === undefined) return { ops: [], paragraph };
  const removal = sectionEndpointRemoval({ story, location });
  if (removal.ops.length > 0) return removal;
  const { sectionProperties: _section, ...unsectioned } = paragraph;
  return {
    ops: [
      {
        type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
        story,
        expected: [paragraph],
        blocks: [unsectioned],
        sectionBoundaries: SECTION_BOUNDARY_POLICIES.REPLACE,
      },
    ],
    paragraph: unsectioned,
  };
};

/**
 * Whether `block`, following a paragraph, is a block that paragraph's mark
 * neither joins nor runs into: a block content control, custom XML or a
 * preserved block. Resolving the mark away removes the paragraph only when
 * nothing is left in it ({@link paragraphMarkOutcome}).
 */
export const isOpaqueFollower = (block: BlockContent | undefined): boolean =>
  block !== undefined &&
  block.type !== "paragraph" &&
  block.type !== "table" &&
  !isBlockBoundary(block);

/** The paragraph a block offers a mark running into it. */
export type BlockRunInTarget = { receiver: Paragraph };

/**
 * The paragraph that receives `paragraph`'s content when its mark runs into
 * the following `block`, a block content control or custom XML: its first
 * paragraph, through nested ones. A control whose content is locked, or one
 * that starts with anything else, offers none.
 */
export const paragraphBlockRunInTarget = (
  paragraph: Paragraph,
  block: BlockContent,
): BlockRunInTarget | undefined => {
  if (paragraph.sectionProperties !== undefined) return undefined;
  if (block.type !== "blockSdt" && block.type !== "blockCustomXml")
    return undefined;
  if (
    block.type === "blockSdt" &&
    (block.properties.lock === "contentLocked" ||
      block.properties.lock === "sdtContentLocked")
  )
    return undefined;
  const first = block.content.at(0);
  if (first?.type !== "paragraph")
    return first === undefined
      ? undefined
      : paragraphBlockRunInTarget(paragraph, first);
  return first.sectionProperties === undefined
    ? { receiver: first }
    : undefined;
};

type BlockDeletionOptions = {
  document: Document;
  op: DeleteBlocksOp;
  applyOps: ApplyOps;
};

/** The single structural outcome of resolving a paragraph mark. */
export const paragraphMarkOutcome = ({
  follows,
  holdsContent,
  markWasAdded,
  containerStillEndsWithParagraph,
  followingTableCanReceiveRunIn,
  followingTableReceiverPending = false,
  holdsContentOnceAccepted = holdsContent,
  followingBlockCanReceiveRunIn = false,
  needsFollowingCommentHost = false,
  tableRemovalIsTrackable = true,
  emptyInsertedTableBoundary = "unavailable",
  precededByBlock = false,
}: {
  /** `block` is a follower {@link isOpaqueFollower} admits. */
  follows: "paragraph" | "table" | "block" | "nothing";
  /** From {@link paragraphHoldsContent} or the editor's view of the same rule, never re-derived. */
  holdsContent: ParagraphContentVerdict;
  markWasAdded: boolean;
  /**
   * Read when nothing or a block follows. When nothing does: whether the
   * block BEFORE this paragraph, which becomes the container's last block
   * once this one is removed, is a paragraph; never the container's current
   * last child, which is this one. When a block does: whether the container's
   * last block is a paragraph.
   */
  containerStillEndsWithParagraph: boolean;
  followingTableCanReceiveRunIn: boolean;
  /**
   * Whether the following table's receiver is a row or cell still pending
   * review, which a markup view does not hand over to a run-in.
   */
  followingTableReceiverPending?: boolean;
  /**
   * Read when a block follows: whether the paragraph still holds content
   * once every change in it is accepted, from
   * {@link paragraphHoldsContentOnceAccepted}.
   */
  holdsContentOnceAccepted?: ParagraphContentVerdict;
  /** Read when a block follows: whether it offers a {@link paragraphBlockRunInTarget}. */
  followingBlockCanReceiveRunIn?: boolean;
  needsFollowingCommentHost?: boolean;
  tableRemovalIsTrackable?: boolean;
  /** Only a pending-review boundary proved free of source section/structure blockers. */
  emptyInsertedTableBoundary?: "unavailable" | "pendingReview";
  /** Whether a block stays before the paragraph to anchor what its removal leaves. */
  precededByBlock?: boolean;
}):
  | { kind: "join" }
  | { kind: "remove" }
  | { kind: "run-in" }
  | { kind: "keep" }
  | { kind: "refuse"; reason: "untrackable" } => {
  switch (follows) {
    case "paragraph":
      return { kind: "join" };
    case "table":
      // An accepted deletion that leaves the paragraph empty is no run-in
      // source either: it goes without crossing the table, wherever the
      // story ends, as it does before a table that can receive words. A
      // block before it, or a paragraph still ending the container after the
      // table, anchors what its removal leaves.
      if (
        !tableRemovalIsTrackable &&
        (precededByBlock || containerStillEndsWithParagraph) &&
        !markWasAdded &&
        !holdsContent &&
        !needsFollowingCommentHost
      )
        return { kind: "remove" };
      // A rejected insertion owns an empty paragraph, not a run-in source.
      // Its mark can go without crossing the table when no comment host is
      // retained; existing marks and content still require a trackable boundary.
      if (
        !tableRemovalIsTrackable &&
        (emptyInsertedTableBoundary !== "pendingReview" ||
          !markWasAdded ||
          holdsContent ||
          needsFollowingCommentHost)
      )
        return {
          kind: "refuse",
          reason: DOCUMENT_OP_REFUSAL_REASONS.UNTRACKABLE,
        };
      // Anchors no paragraph before takes go into the table, or, while its
      // receiver is pending, stay where they are, as words would.
      if (!holdsContent) {
        if (!needsFollowingCommentHost) return { kind: "remove" };
        if (followingTableCanReceiveRunIn) return { kind: "run-in" };
        return followingTableReceiverPending
          ? { kind: "keep" }
          : { kind: "remove" };
      }
      return followingTableCanReceiveRunIn
        ? { kind: "run-in" }
        : { kind: "keep" };
    case "block":
      // A resolved-away empty mark may go only while the container still
      // ends with a paragraph. Rejecting an added mark keeps standing words;
      // an accepted deletion may run its still-pending words into the block.
      if (!holdsContent)
        return containerStillEndsWithParagraph
          ? { kind: "remove" }
          : { kind: "keep" };
      if (markWasAdded) return { kind: "keep" };
      return !holdsContentOnceAccepted && followingBlockCanReceiveRunIn
        ? { kind: "run-in" }
        : { kind: "keep" };
    case "nothing":
      return !holdsContent && markWasAdded && containerStillEndsWithParagraph
        ? { kind: "remove" }
        : { kind: "keep" };
  }
};

type ExhaustedCommentsOptions = {
  before: Document;
  edit: DocumentEdit;
  applyOps: ApplyOps;
};

type ExhaustedCommentsRetirement = {
  edit: DocumentEdit;
  /** The paragraphs retiring the comments modified. */
  modified: readonly string[];
};

/**
 * `edit` with the comments it left nothing of retired, thread and all: those
 * that still covered something `before` it.
 */
const withExhaustedCommentsRetired = ({
  before,
  edit,
  applyOps,
}: ExhaustedCommentsOptions): Result<
  ExhaustedCommentsRetirement,
  DocumentOpRefusal
> => {
  const retired = retireThreads({
    document: edit.document,
    ids: newlyExhaustedCommentIds(before, edit.document, TAKE_BACK),
    applyOps,
  });
  if (retired.isErr()) return Result.err(retired.error);
  if (retired.value.edits.length === 0)
    return Result.ok({ edit, modified: [] });
  const retirement = combineEdits(edit.document, retired.value.edits);
  return Result.ok({
    edit: {
      document: retirement.document,
      inverse: [...retirement.inverse, ...edit.inverse],
      touched: retirement.touched,
    },
    modified: retirement.touched.modified,
  });
};

type DirectRemovalReceiverOptions = {
  before: BlockContent | undefined;
  /** The blocks after the removed paragraphs, the one they stand before first. */
  after: readonly BlockContent[];
  kept: readonly ParagraphContent[];
};

/**
 * The paragraph that takes the boundaries of paragraphs a direct deletion
 * removes before a block, with its content once it holds them: the one
 * before them, at its end, else the block's first paragraph, at its start.
 * Past a block offering none, it is the first paragraph after it in the list.
 * A block-level range whose receiver would cross a surviving structure stays
 * in the original gap, as accepting its tracked deletion leaves it.
 */
const directRemovalReceiver = ({
  before,
  after,
  kept,
}: DirectRemovalReceiverOptions):
  { receiver: Paragraph; content: ParagraphContent[] } | undefined => {
  if (before?.type === "paragraph")
    return { receiver: before, content: [...before.content, ...kept] };
  const following = after.at(0);
  if (following === undefined) return undefined;
  const carrier: Paragraph = { type: "paragraph", content: [...kept] };
  let receiver: Paragraph | undefined;
  if (following.type === "table") {
    const boundary = paragraphTableRunInBoundary(carrier, following);
    if (boundary.type === "receiver") receiver = boundary.target.receiver;
  } else
    receiver =
      paragraphBlockRunInTarget(carrier, following)?.receiver ??
      after.find((block): block is Paragraph => block.type === "paragraph");
  return receiver === undefined
    ? undefined
    : { receiver, content: [...kept, ...receiver.content] };
};

/** Whether a before-table deletion can stay on its source side to retain range positions. */
export const retainsBoundariesOnTableSideDeletion = ({
  paragraph,
  blocks,
}: {
  paragraph: Paragraph;
  blocks: readonly BlockContent[];
}): boolean =>
  paragraph.sectionProperties === undefined &&
  blockListEndsInParagraph(blocks) &&
  paragraphRemains(paragraph.content).length > 0;

/** Whether accepting takes the paragraph `block` whole, words and mark. */
const paragraphGoesWhole = (block: BlockContent | undefined): boolean =>
  block?.type === "paragraph" &&
  markGoes(block) &&
  block.sectionProperties === undefined &&
  !paragraphHoldsContentOnceAccepted(block);

/**
 * The index of the block before `index`, past range boundaries and the
 * paragraphs pending deletions already take whole.
 */
const standingBlockBefore = (
  list: readonly BlockContent[],
  index: number,
): number => {
  for (let at = index - 1; at >= 0; at -= 1) {
    const block = list[at];
    if (
      block !== undefined &&
      !isBlockBoundary(block) &&
      !paragraphGoesWhole(block)
    )
      return at;
  }
  return -1;
};

/**
 * The index of the paragraph whose break a tracked deletion of the paragraphs
 * from `index` to their container's end retires: the one before them, past
 * the paragraphs pending deletions already take whole, words and mark, which
 * accepting them would leave it right before.
 */
const breakRetiredBefore = (
  list: readonly BlockContent[],
  index: number,
): number => {
  const candidate = standingBlockBefore(list, index);
  return candidate !== index - 1 && list[candidate]?.type === "paragraph"
    ? candidate
    : index - 1;
};

/**
 * A table pending deletion still blocks a tracked paragraph join, but it
 * does not supply properties to the closing paragraph. Look past such
 * tables for the paragraph that supplies them in the accepted document.
 */
const terminalPropertySource = (
  list: readonly BlockContent[],
  index: number,
): number => {
  let candidate = index;
  for (;;) {
    const block = list[candidate];
    if (
      block?.type !== "table" ||
      block.rows.length === 0 ||
      !block.rows.every(
        (row) => row.structuralChange?.type === "tableRowDeletion",
      )
    )
      return candidate;
    candidate = breakRetiredBefore(list, candidate);
  }
};

/**
 * Whether only tables other deletions take whole, every row pending
 * deletion under a revision other than `revisionId`, range boundaries, and
 * after the last table paragraphs that go whole stand between the paragraph
 * at `from` and the block at `to`, and that paragraph has no pending mark or
 * section break of its own.
 */
const joinsPastPendingTables = ({
  list,
  from,
  to,
  revisionId,
}: {
  list: readonly BlockContent[];
  from: number;
  to: number;
  revisionId: number;
}): boolean => {
  const before = list[from];
  if (
    before?.type !== "paragraph" ||
    before.pPrMark !== undefined ||
    before.sectionProperties !== undefined
  )
    return false;
  const between = list.slice(from + 1, to);
  const standing = between.slice(
    0,
    between.findLastIndex((block) => block.type === "table") + 1,
  );
  return (
    standing.length > 0 &&
    between
      .slice(standing.length)
      .every((block) => isBlockBoundary(block) || paragraphGoesWhole(block)) &&
    standing.every(
      (block) =>
        isBlockBoundary(block) ||
        (block.type === "table" &&
          block.rows.length > 0 &&
          block.rows.every(
            ({ structuralChange: change }) =>
              change?.type === "tableRowDeletion" &&
              change.info.id !== revisionId,
          )),
    )
  );
};

/**
 * Whether accepting leaves nothing of `blocks`, a container's last blocks:
 * paragraphs that keep no content once accepted, each before the last with
 * its break pending deletion, and no section break among them.
 */
const goesOnceAccepted = (blocks: readonly BlockContent[]): boolean =>
  blocks.length > 0 &&
  blocks.every(
    (block, index) =>
      block.type === "paragraph" &&
      block.sectionProperties === undefined &&
      !paragraphHoldsContentOnceAccepted(block) &&
      (index === blocks.length - 1 || markGoes(block)),
  );

const paragraphsIn = (blocks: readonly BlockContent[]): Paragraph[] =>
  blocks.filter((block): block is Paragraph => block.type === "paragraph");

/**
 * Whether the paragraph `list[index]` gives its properties to its container's
 * last one when a deletion retires its break: accepting leaves it content of
 * its own or words from a pending join. If its own mark is pending deletion,
 * the two already read as one paragraph with the last one's properties.
 */
const givesProperties = (
  list: readonly BlockContent[],
  index: number,
): boolean => {
  const paragraph = list[index];
  return (
    paragraph?.type === "paragraph" &&
    !markGoes(paragraph) &&
    (paragraphHoldsContentOnceAccepted(paragraph) ||
      pendingJoinsRunWordsInto(list, index))
  );
};

const unchanged = (
  document: Document,
): Result<DocumentEdit, DocumentOpRefusal> =>
  Result.ok({
    document,
    inverse: [],
    touched: { modified: [], inserted: [], removed: [] },
  });

type FinalDeletionTakenFromOptions = {
  list: readonly BlockContent[];
  followerIndex: number;
  /** The last paragraph the deletion selects. */
  last: Paragraph;
};

/**
 * The container's last paragraph when its pending deletion took `last`'s
 * mark, along with the property change that belongs to that mark's deletion.
 * Between the two stand only paragraphs that pending deletions already take
 * whole (`between`).
 */
const finalDeletionTakenFrom = ({
  list,
  followerIndex,
  last,
}: FinalDeletionTakenFromOptions) => {
  const mark = last.pPrMark;
  if (mark?.kind !== "del") return undefined;
  const between: Paragraph[] = [];
  let index = followerIndex;
  let final = list[index];
  for (;;) {
    if (final?.type !== "paragraph") return undefined;
    const next = blockFollower(list, index);
    if (next.block === undefined) break;
    if (next.index !== index + 1 || !paragraphGoesWhole(final))
      return undefined;
    between.push(final);
    index = next.index;
    final = next.block;
  }
  if (paragraphHoldsContentOnceAccepted(final)) return undefined;
  const change = final.propertyChanges?.find(
    ({ resolvesWith }) => resolvesWith === mark.info.id,
  );
  return change === undefined ? undefined : { between, final, change };
};

type FinalDeletionTakenBackOptions = BlockDeletionOptions & {
  revision: RevisionStamp;
  /** The paragraphs already deleted between the selection and `final`. */
  between: readonly Paragraph[];
  /** The last paragraph whose deletion took the selection's last mark. */
  final: Paragraph;
  change: ParagraphPropertyChange;
};

/**
 * The tracked deletion of `op`'s paragraphs through `final` together, once the
 * property change `final`'s deletion gave it is rejected. The records the
 * earlier deletion made on the marks and words stay as they are. A
 * suggestion takes back no change of another suggestion or an ordinary one,
 * as it folds into none.
 */
const withFinalDeletionTakenBack = ({
  document,
  op,
  applyOps,
  revision,
  between,
  final,
  change,
}: FinalDeletionTakenBackOptions): Result<DocumentEdit, DocumentOpRefusal> => {
  const refuse = (reason: DocumentOpRefusal["reason"], message: string) =>
    Result.err(new DocumentOpRefusal({ reason, message, opType: op.type }));
  const through = [...between, final].flatMap(({ paraId }) =>
    paraId === undefined ? [] : [paraId],
  );
  if (through.length !== between.length + 1)
    return refuse(
      DOCUMENT_OP_REFUSAL_REASONS.INVALID_BLOCK_ID,
      "A paragraph up to the last one has no id to delete it by.",
    );
  if (takesOverOtherSuggestion(change, revision))
    return refuse(
      DOCUMENT_OP_REFUSAL_REASONS.PENDING_PARAGRAPH_PROPERTY_CHANGE,
      "A suggestion cannot take back another pending paragraph property change.",
    );
  const takenBack = applyOps(document, [
    {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: op.story,
      revisionIds: [change.info.id],
      decision: REVISION_DECISIONS.REJECT,
    },
  ]);
  if (takenBack.isErr())
    return refuse(takenBack.error.reason, takenBack.error.message);
  const deleted = deleteBlocks({
    document: takenBack.value.document,
    op: { ...op, blockIds: [...op.blockIds, ...through] },
    applyOps,
  });
  if (deleted.isErr()) return deleted;
  const { touched } = deleted.value;
  return Result.ok({
    ...deleted.value,
    inverse: [...deleted.value.inverse, ...takenBack.value.inverse],
    touched: {
      ...touched,
      modified: [
        ...new Set([...touched.modified, ...takenBack.value.touched.modified]),
      ],
    },
  });
};

export const deleteBlocks = ({
  document,
  op,
  applyOps,
}: BlockDeletionOptions): Result<DocumentEdit, DocumentOpRefusal> => {
  const refuse = (reason: DocumentOpRefusal["reason"], message: string) =>
    Result.err(new DocumentOpRefusal({ reason, message, opType: op.type }));
  if (op.blockIds.length === 0) {
    return refuse(
      DOCUMENT_OP_REFUSAL_REASONS.EMPTY_BLOCK_LIST,
      "No paragraphs to delete.",
    );
  }
  const body = storyBody(document, op.story);
  const rangedComments = rangeEndIdsReadWhenAsked(body.content);
  const paragraphs = storyParagraphs(body);
  const byId = new Map<string, (typeof paragraphs)[number]>();
  for (const location of paragraphs) {
    const key = idKey(location.paragraph.paraId ?? "");
    if (!byId.has(key)) byId.set(key, location);
  }
  const found = [];
  for (const id of op.blockIds) {
    const location = byId.get(idKey(id));
    if (location === undefined) {
      return refuse(
        DOCUMENT_OP_REFUSAL_REASONS.BLOCK_NOT_FOUND,
        "A selected paragraph does not exist.",
      );
    }
    found.push(location);
  }
  const first = found.at(0);
  const last = found.at(-1);
  if (first === undefined || last === undefined) {
    return refuse(
      DOCUMENT_OP_REFUSAL_REASONS.EMPTY_BLOCK_LIST,
      "No paragraphs to delete.",
    );
  }
  if (
    !found.every(
      (location, index) =>
        sameBlockList(location.list, first.list) &&
        location.index === first.index + index,
    )
  ) {
    return refuse(
      DOCUMENT_OP_REFUSAL_REASONS.NOT_ADJACENT,
      "Selected paragraphs must be adjacent in one block list.",
    );
  }
  const list = blockListAt(body.content, first.list);
  // Range boundaries the block list holds between the last paragraph and the
  // next one stand where the two meet once its mark goes, as resolving that
  // mark joins them: what stood before them stays before.
  const endsNoSection = found.every(
    ({ paragraph }) => paragraph.sectionProperties === undefined,
  );
  // So do they after a section break, which goes with its mark on its own
  // first, as resolving that mark takes it.
  const follower = blockFollower(list, last.index);
  const { index: followerIndex, block: following } = follower;
  const standing = following?.type === "paragraph" ? follower.standing : [];
  const terminal = following === undefined;
  const endsWithParagraph = lastBlockPastBoundaries(list)?.type === "paragraph";
  // Paragraphs the same author's pending insertion added whole, with no one
  // else's suggestion in them, go outright before a paragraph or a table, as
  // deleting over one's own insertion removes it; no deletion of an addition
  // is recorded. Before a paragraph, an added mark that ends a section is not
  // taken back here: where its break goes is what rejecting the insertion
  // decides.
  const owner = op.revision;
  const beforeParagraph =
    following?.type === "paragraph" && op.move !== true && endsNoSection;
  const beforeTable = following?.type === "table" && endsWithParagraph;
  // A move carries its words, and their comments, to where it inserts them:
  // no comment retires with its source.
  const held =
    op.move === true
      ? new Set<number>()
      : commentsHeldBy({
          body,
          paragraphs: found.map(({ paragraph }) => paragraph),
        });
  if (
    owner !== undefined &&
    (beforeParagraph || beforeTable) &&
    found.every(({ paragraph }) => addedWholeBy({ paragraph, owner, held }))
  ) {
    const removed = applyOps(document, [
      {
        type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
        story: op.story,
        expected: found.map(({ paragraph }) => paragraph),
        blocks: [],
      },
    ]);
    if (removed.isErr())
      return refuse(removed.error.reason, removed.error.message);
    const retired = withExhaustedCommentsRetired({
      before: document,
      edit: removed.value,
      applyOps,
    });
    if (retired.isErr())
      return refuse(retired.error.reason, retired.error.message);
    return Result.ok({
      document: retired.value.edit.document,
      inverse: retired.value.edit.inverse,
      touched: {
        modified: retired.value.modified,
        inserted: [],
        removed: found.map(({ paragraph }) => paragraph.paraId ?? ""),
      },
    });
  }
  const blockBefore = list[first.index - 1];
  const broken = blockBefore?.type === "paragraph" ? blockBefore : undefined;
  const takenOver =
    owner !== undefined && terminal && op.move !== true && broken !== undefined
      ? takenOverBreakRecords({
          broken,
          paragraphs: found.map(({ paragraph }) => paragraph),
          owner,
          held,
        })
      : undefined;
  if (takenOver !== undefined && broken !== undefined) {
    const rejected = applyOps(
      document,
      [
        {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: op.story,
          revisionIds: takenOver,
          decision: REVISION_DECISIONS.REJECT,
        },
      ],
      "retract",
    );
    if (rejected.isErr())
      return refuse(rejected.error.reason, rejected.error.message);
    const { document: retracted, inverse, touched } = rejected.value;
    const survivor =
      storyParagraphs(storyBody(retracted, op.story)).find(
        ({ paragraph }) =>
          idKey(paragraph.paraId ?? "") === idKey(broken.paraId ?? ""),
      )?.paragraph ??
      panic("A taken-back insertion lost the paragraph it broke.");
    // Its own pending property changes are no part of the insertion: they
    // stay on `broken`, over the properties its mark gets back, as deleting
    // the paragraphs directly leaves its properties. Without any, the mark
    // it gets back reads as it stood before every change taken back, its
    // own pending change from the properties it had included (one the
    // paragraph `broken` was inserted after took over the story's last
    // mark): `broken` keeps its properties over that, as that pending
    // change. A taken-back paragraph with no such change records none.
    const { pPrMark: _addedMark, ...restyle } = reviewFieldsOf(broken);
    if (!broken.propertyChanges?.length) {
      const recorded = last.paragraph.propertyChanges?.[0];
      if (
        !recorded ||
        sameParagraphProperties(survivor.formatting, broken.formatting)
      )
        return Result.ok({ document: retracted, inverse, touched });
      restyle.propertyChanges = [
        paragraphPropertyChange(recorded.info, survivor, restyle.formatting),
      ];
    }
    const kept = applyOps(retracted, [
      {
        type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
        story: op.story,
        blockId: survivor.paraId ?? "",
        expected: reviewFieldsOf(survivor),
        review:
          survivor.pPrMark === undefined
            ? restyle
            : { ...restyle, pPrMark: survivor.pPrMark },
      },
    ]);
    if (kept.isErr()) return refuse(kept.error.reason, kept.error.message);
    return Result.ok({
      document: kept.value.document,
      inverse: [...kept.value.inverse, ...inverse],
      touched,
    });
  }
  // The container's last paragraph whose pending deletion took this one's
  // mark, deleted its words and gave it this paragraph's properties: with a
  // paragraph before them whose break the two retire, deleting this one too
  // takes that property change back and deletes both together, as deleting
  // this paragraph first and the last one after does, and the last paragraph
  // takes that paragraph's properties. Back to the container's start or a
  // block, no break is retired: the run settles on its first paragraph, whose
  // properties the last one keeps, as it does deleted directly.
  const takenFinal = finalDeletionTakenFrom({
    list,
    followerIndex,
    last: last.paragraph,
  });
  const retiresBreakBefore =
    list[breakRetiredBefore(list, first.index)]?.type === "paragraph";
  if (
    op.revision !== undefined &&
    op.move !== true &&
    takenFinal !== undefined &&
    retiresBreakBefore
  )
    return withFinalDeletionTakenBack({
      document,
      op,
      applyOps,
      revision: op.revision,
      ...takenFinal,
    });
  // Tracked, a paragraph a table or another block follows loses its words
  // and its own mark, as the default editor records it; accepting removes
  // it, which needs what resolving that mark needs.
  const tableBoundary =
    following?.type === "table"
      ? paragraphTableRunInBoundary(last.paragraph, following)
      : undefined;
  // Before a table whose first row is itself pending review, or from a
  // paragraph whose mark ends a section, the words have nowhere to run in,
  // but the deletion takes them all: accepting leaves the paragraph empty,
  // and an empty paragraph goes without crossing the table, first in its
  // container or after another block, as resolving its mark already does.
  // A section break goes with its mark.
  const emptiedBeforeBlockedTable =
    tableBoundary?.type === "blocked" &&
    (tableBoundary.reason === "review" || tableBoundary.reason === "section") &&
    (endsWithParagraph || blockListEndsInParagraph(list));
  const trackedBeforeTable =
    op.revision !== undefined &&
    tableBoundary !== undefined &&
    (markBeforeTableResolves({ blocks: list, boundary: tableBoundary }) ||
      emptiedBeforeBlockedTable);
  const trackedBeforeBlock =
    op.revision !== undefined &&
    isOpaqueFollower(following) &&
    endsWithParagraph;
  // A paragraph before a block in a container that ends with a block keeps
  // its place and mark, emptied, as one ending its container does: resolving
  // its mark away keeps it there (`paragraphMarkOutcome`).
  const keptBeforeBlock = isOpaqueFollower(following) && !endsWithParagraph;
  // Directly, the breaks their marks carry go first, on their own, as
  // accepting their tracked deletion takes them; the paragraphs then go as
  // any others do. So do they before boundaries a join takes into the next
  // paragraph, as no replacement of the blocks around them moves a break.
  if (
    op.revision === undefined &&
    following !== undefined &&
    (following.type !== "paragraph" || standing.length > 0)
  ) {
    const breaks = found.filter(
      ({ paragraph }) =>
        paragraph.sectionProperties !== undefined &&
        !(keptBeforeBlock && paragraph === last.paragraph),
    );
    const ops = breaks.flatMap(
      (location) => sectionBreakTakenFirst(op.story, location).ops,
    );
    if (ops.length > 0) {
      const dropped = applyOps(document, ops);
      if (dropped.isErr())
        return refuse(dropped.error.reason, dropped.error.message);
      const removed = deleteBlocks({
        document: dropped.value.document,
        op,
        applyOps,
      });
      if (removed.isErr()) return removed;
      return Result.ok({
        ...removed.value,
        inverse: [...removed.value.inverse, ...dropped.value.inverse],
      });
    }
  }
  // Directly, paragraphs a table or another block follows go whole, as
  // accepting their tracked deletion removes them: the container still ends
  // with a paragraph, before a table through a control ending it too, and no
  // two tables meet past the range boundaries between.
  const blockBeforeFirst = list.findLast(
    (block, index) => index < first.index && !isBlockBoundary(block),
  );
  const directBeforeBlock =
    op.revision === undefined &&
    following !== undefined &&
    following.type !== "paragraph" &&
    (endsWithParagraph ||
      (following.type === "table" && blockListEndsInParagraph(list))) &&
    !(blockBeforeFirst?.type === "table" && following.type === "table") &&
    endsNoSection;
  if (
    following?.type !== "paragraph" &&
    !terminal &&
    !trackedBeforeTable &&
    !trackedBeforeBlock &&
    !directBeforeBlock &&
    !keptBeforeBlock
  ) {
    return refuse(
      DOCUMENT_OP_REFUSAL_REASONS.UNTRACKABLE,
      "Deletion requires a following paragraph or a container-final paragraph.",
    );
  }
  // Tracked, paragraphs a pending deletion already takes whole, words and
  // mark, stand between the container's last paragraph and the break its
  // deletion retires: that is the break before them, as accepting them would
  // leave it.
  let previousIndex = first.index - 1;
  if (terminal) {
    previousIndex =
      op.revision !== undefined
        ? breakRetiredBefore(list, first.index)
        : list.findLastIndex(
            (block, index) => index < first.index && !isBlockBoundary(block),
          );
  }
  // Tracked, tables other deletions take whole may stand between the
  // container's last paragraph and the paragraph before them, followed by
  // paragraphs that go whole: accepting those deletions leaves that
  // paragraph before the last one, so this deletion retires its break too,
  // in a join that waits on theirs.
  let pastTables = previousIndex;
  if (terminal && op.revision !== undefined && op.move !== true) {
    const tableIndex = standingBlockBefore(list, first.index);
    pastTables = terminalPropertySource(
      list,
      list[tableIndex]?.type === "table" ? tableIndex : previousIndex,
    );
  }
  const joinsPastTables =
    pastTables !== previousIndex &&
    op.revision !== undefined &&
    joinsPastPendingTables({
      list,
      from: pastTables,
      to: first.index,
      revisionId: op.revision.id,
    });
  if (joinsPastTables) previousIndex = pastTables;
  const preceding = terminal ? list[previousIndex] : undefined;
  const previous = preceding?.type === "paragraph" ? preceding : undefined;
  const standingBefore =
    previous !== undefined && op.revision === undefined
      ? list.slice(previousIndex + 1, first.index).filter(isBlockBoundary)
      : [];
  const between = list
    .slice(previousIndex + 1, first.index)
    .filter((block): block is Paragraph => block.type === "paragraph");
  const selected = found.map(({ paragraph }) => paragraph);
  const affected =
    previous === undefined ? selected : [previous, ...between, ...selected];
  /** Blocks in the replaced span that stay where they stand. */
  const standsBetween = (block: BlockContent): boolean =>
    isBlockBoundary(block) || (joinsPastTables && block.type === "table");
  // A section break is a property of the paragraph mark that ends the
  // section. A direct deletion that takes that mark takes the break: the
  // sections on either side become one under the properties of the section
  // after it, as accepting a tracked deletion of the mark leaves them. A
  // tracked deletion records the mark deleted with its break on it, so
  // rejecting it keeps the section as it was.
  const expected =
    following?.type === "paragraph" ? [...selected, following] : affected;
  const sectionBoundaries = expected.some(
    ({ sectionProperties }) => sectionProperties !== undefined,
  )
    ? { sectionBoundaries: SECTION_BOUNDARY_POLICIES.REPLACE }
    : {};
  /** `blocks` in place of the paragraphs `replaced`, through the next one. */
  const replacement = (
    blocks: readonly BlockContent[],
    replaced: readonly Paragraph[] = expected,
  ): DocumentOp => {
    const firstReplaced = replaced.at(0);
    const lastReplaced = replaced.at(-1);
    const startIndex =
      firstReplaced === undefined ? -1 : list.indexOf(firstReplaced);
    const endIndex =
      lastReplaced === undefined ? -1 : list.indexOf(lastReplaced);
    const hasSpanBoundaries =
      startIndex >= 0 &&
      endIndex > startIndex &&
      list.slice(startIndex + 1, endIndex).some(standsBetween);
    return (following?.type === "paragraph" && standing.length > 0) ||
      hasSpanBoundaries
      ? {
          // Boundaries between blocks are no paragraphs a replacement
          // addresses: the list is set whole across the replaced span.
          type: DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS,
          story: op.story,
          blockId:
            (following?.type === "paragraph"
              ? following.paraId
              : lastReplaced?.paraId) ?? "",
          expected: list,
          blocks: [
            ...list.slice(0, startIndex),
            ...blocks,
            ...list.slice(endIndex + 1),
          ],
        }
      : {
          type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
          story: op.story,
          expected: replaced,
          // With no boundaries standing, only paragraphs replace paragraphs.
          blocks: blocks.filter(
            (block): block is Paragraph => block.type === "paragraph",
          ),
          ...sectionBoundaries,
        };
  };
  const finalReview = reviewFieldsOf(last.paragraph);
  let finalTakesProperties = false;
  const formattingSourceIndex =
    terminal && op.revision !== undefined
      ? terminalPropertySource(list, previousIndex)
      : previousIndex;
  const formattingSource = list[formattingSourceIndex];
  // Joining past tables pending deletion, the paragraph before them gives
  // its properties whatever it holds, as deleting the last paragraph once
  // those tables are gone joins it there and keeps them.
  if (
    terminal &&
    formattingSource?.type === "paragraph" &&
    (givesProperties(list, formattingSourceIndex) ||
      (joinsPastTables && formattingSourceIndex === previousIndex))
  ) {
    const formatting = withMarkFormatting(
      handedOverProperties(formattingSource),
      last.paragraph.formatting,
    );
    delete finalReview.formatting;
    if (formatting !== undefined) finalReview.formatting = formatting;
    finalTakesProperties = true;
  }
  // Deleting a paragraph takes its content, never a position a user placed
  // in it: the boundaries its tracked deletion leaves outside stay, where the
  // deleted paragraphs joined what follows.
  const kept: ParagraphContent[] = [];
  const noteKind =
    op.story !== OP_STORIES.MAIN &&
    (op.story.kind === "footnote" || op.story.kind === "endnote")
      ? op.story.kind
      : undefined;
  for (const paragraph of selected) {
    const form = deletedContent({
      paragraph,
      stamp: op.revision ?? DIRECT_DELETION_STAMP,
      rangedComments,
      noteKind,
    });
    if (form.kind === "refused" && op.revision !== undefined)
      return refuse(
        form.reason,
        "The selected paragraph content cannot be tracked.",
      );
    // Content no tracked deletion can hold still goes directly; the
    // boundaries standing in the paragraph itself stay.
    kept.push(
      ...(form.kind === "refused"
        ? paragraph.content.flatMap((node): ParagraphContent[] =>
            isRangeBoundary(node) ? [node] : ownedNoteMarks([node], noteKind),
          )
        : asParagraphContent(form.standing)),
    );
  }
  const survivor = withReviewFields(
    {
      ...last.paragraph,
      content: [...(previous?.content ?? []), ...standingBefore, ...kept],
    },
    finalReview,
  );
  if (finalTakesProperties) registerStatedParagraphFormatting(survivor);
  let follows: "paragraph" | "table" | "nothing" = "nothing";
  if (following?.type === "paragraph") follows = "paragraph";
  if (following?.type === "table") follows = "table";
  const outcome = paragraphMarkOutcome({
    follows,
    holdsContent: paragraphHoldsContent(survivor),
    markWasAdded: false,
    containerStillEndsWithParagraph: previous !== undefined,
    followingTableCanReceiveRunIn: false,
  });
  let directBlocks: Paragraph[] = [];
  const directModified: string[] = [];
  if (outcome.kind === "join" && following?.type === "paragraph")
    directBlocks = [
      kept.length === 0 && standing.length === 0
        ? following
        : {
            ...following,
            content: [...kept, ...standing, ...following.content],
          },
    ];
  // A deletion is refused before a table and keeps the paragraph that ends
  // its container, so no outcome here removes the boundaries it kept: a
  // removal, were one decided, keeps the survivor holding them.
  if (outcome.kind === "keep" || outcome.kind === "remove")
    directBlocks = [survivor];
  const directOps: DocumentOp[] = [];
  let directContainerReplacement: SetContainerBlocksOp | undefined;
  let blockedBoundaryAnchor: string | undefined;
  let blockedBeforeBlock = false;
  // Removed before a block, they go whole. Their boundaries go to their
  // paragraph receiver or stay in the original gap, as on acceptance.
  if (directBeforeBlock || (trackedBeforeBlock && endsNoSection)) {
    if (directBeforeBlock) directBlocks = [];
    if (kept.length > 0) {
      const received = directRemovalReceiver({
        before: list[first.index - 1],
        after: list.slice(followerIndex),
        kept,
      });
      if (received === undefined) {
        if (directBeforeBlock)
          return refuse(
            DOCUMENT_OP_REFUSAL_REASONS.UNTRACKABLE,
            "Deletion requires a following paragraph or a container-final paragraph.",
          );
      } else {
        const pastRemoved = last.index + 1;
        // A table can receive a range in its first cell. An opaque block cannot
        // pull a range into its nested paragraph across the outer gap.
        const receiverIndex =
          following?.type === "table"
            ? list.indexOf(received.receiver)
            : paragraphBoundaryReceiverIndex({
                blocks: list,
                start: first.index,
                end: pastRemoved,
              });
        const outerReceiver = list[receiverIndex];
        if (
          outerReceiver?.type === "paragraph" &&
          keepsParagraphBoundaryGap({
            blocks: list,
            gap: pastRemoved,
            receiverIndex,
          }) &&
          paragraphRemains(kept).some(isBoundary)
        ) {
          const host = { ...last.paragraph, content: kept };
          const placed = planParagraphBoundaryRemoval({
            blocks: [
              ...list.slice(0, first.index),
              host,
              ...list.slice(pastRemoved),
            ],
            index: first.index,
          });
          const anchor = ownBlockListAnchor({
            ...first,
            paragraph: outerReceiver,
          });
          if (placed.type === "blocked") {
            // A paired comment range must keep its paragraph when moving its
            // anchors into this gap would reverse their order.
            blockedBeforeBlock = true;
            if (directBeforeBlock) {
              directBlocks = [host];
              blockedBoundaryAnchor = anchor.blockId;
            }
          } else if (directBeforeBlock) {
            directContainerReplacement = {
              type: DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS,
              story: op.story,
              blockId: anchor.blockId,
              expected: list,
              blocks: placed.blocks,
            };
            for (const { receiver } of placed.effects)
              directModified.push(receiver.paraId ?? "");
          }
        } else if (directBeforeBlock) {
          directOps.push({
            type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
            story: op.story,
            expected: [received.receiver],
            blocks: [{ ...received.receiver, content: received.content }],
          });
          directModified.push(received.receiver.paraId ?? "");
        }
      }
    }
  }
  // The paragraph that ends its container keeps its place, so deleting one
  // with no words and none before it to join changes nothing.
  const changesNothing = structurallyEqual(directBlocks, expected);
  if (changesNothing && op.revision === undefined) return unchanged(document);
  directOps.push(directContainerReplacement ?? replacement(directBlocks));
  // Before boundaries a join takes in, the direct deletion takes the breaks
  // first, on their own, as accepting the tracked one does.
  const { revision: _stamp, ...directOp } = op;
  const direct =
    op.revision !== undefined && !endsNoSection && standing.length > 0
      ? deleteBlocks({ document, op: directOp, applyOps })
      : applyOps(document, directOps);
  if (direct.isErr()) return refuse(direct.error.reason, direct.error.message);
  // A paragraph the direct deletion writes back is modified exactly when it
  // is not the block it replaces: the survivor, or the paragraph after the
  // deletion once it holds the boundaries the deleted paragraphs kept.
  const replaced = new Map(
    expected.map((block) => [idKey(block.paraId ?? ""), block]),
  );
  directModified.push(
    ...directBlocks
      .filter((block) => replaced.get(idKey(block.paraId ?? "")) !== block)
      .map(({ paraId }) => paraId ?? ""),
  );
  if (op.revision === undefined) {
    const retired = withExhaustedCommentsRetired({
      before: document,
      edit: direct.value,
      applyOps,
    });
    if (retired.isErr())
      return refuse(retired.error.reason, retired.error.message);
    const survivors = new Set(directBlocks.map(({ paraId }) => paraId));
    // Anchoring the inverse must not report an unchanged boundary as modified.
    const retiredEdit = {
      ...retired.value.edit,
      touched: {
        modified: [...new Set([...retired.value.modified, ...directModified])],
        inserted: [],
        removed: affected
          .filter(({ paraId }) => !survivors.has(paraId))
          .map(({ paraId }) => paraId ?? ""),
      },
    };
    const hostId = last.paragraph.paraId ?? "";
    if (
      blockedBoundaryAnchor === undefined ||
      !retired.value.modified.includes(hostId)
    )
      return Result.ok(retiredEdit);
    // Comment retirement may remove the pair that required the temporary
    // host. Place the remaining anchors in the gap as tracked review does.
    const retiredBody = storyBody(retiredEdit.document, op.story);
    const host =
      findStoryParagraph(retiredBody, hostId) ??
      panic("Retiring comments keeps their host paragraph.");
    const blocks = blockListAt(retiredBody.content, host.list);
    const placed = planParagraphBoundaryRemoval({
      blocks,
      index: host.index,
    });
    if (placed.type === "blocked") return Result.ok(retiredEdit);
    const finalized = applyOps(retiredEdit.document, [
      {
        type: DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS,
        story: op.story,
        blockId: blockedBoundaryAnchor,
        expected: blocks,
        blocks: placed.blocks,
      },
    ]);
    if (finalized.isErr())
      return refuse(finalized.error.reason, finalized.error.message);
    const finished = combineEditEffects(finalized.value.document, [
      retiredEdit,
      finalized.value,
    ]);
    return Result.ok({
      ...finished,
      touched: {
        ...finished.touched,
        removed: [...retiredEdit.touched.removed, hostId],
      },
    });
  }
  const revision = op.revision;
  // A range whose last break a pending deletion already takes, into
  // paragraphs that keep nothing once accepted up to its container's end,
  // ends that container once accepted, as a range at its end does: its
  // deletion retires the break before it too, as it would had those
  // paragraphs' deletions been accepted first. A range opening its container
  // has no break before it to retire. A section-ending mark belongs to its
  // own pending review and does not make this deletion terminal. A last
  // break that joins past tables pending deletion (`joinsPastTables`) runs
  // past them to what follows, as accepting their deletions leaves it.
  const lastMark = last.paragraph.pPrMark;
  const afterRange = list
    .slice(last.index + 1)
    .filter((block) => !isBlockBoundary(block));
  const afterTables =
    lastMark?.kind === "del" && lastMark.joinsPastTables !== undefined
      ? afterRange.slice(
          Math.max(
            0,
            afterRange.findIndex((block) => block.type !== "table"),
          ),
        )
      : afterRange;
  const retiredIndex =
    !terminal &&
    first.index > 0 &&
    last.paragraph.sectionProperties === undefined &&
    markGoes(last.paragraph) &&
    goesOnceAccepted(afterTables)
      ? breakRetiredBefore(list, first.index)
      : undefined;
  const retired = retiredIndex === undefined ? undefined : list[retiredIndex];
  // The paragraphs after the range, when its container's last one takes the
  // properties of the paragraph whose break is retired, as a deleted last
  // paragraph does.
  const trailing: Paragraph[] = [];
  let endFormatting = survivor.formatting;
  // Whether `endFormatting` is what a paragraph states, handed over, rather
  // than the survivor's own effective formatting.
  let endFormattingStated = finalTakesProperties;
  let propertySource = previous;
  let reviewed = affected;
  if (retiredIndex !== undefined && retired?.type === "paragraph") {
    const ending = lastBlockPastBoundaries(list);
    const restyles =
      ending?.type === "paragraph" &&
      givesProperties(list, retiredIndex) &&
      !sameParagraphProperties(retired.formatting, ending.formatting);
    // The final paragraph's independent review keeps its own properties. A
    // deletion-owned change was already taken back above. A suggestion that
    // would join words into them, where it cannot fold into that review, is
    // refused, as one restyling that paragraph is.
    const conflict =
      restyles && (ending.propertyChanges?.length ?? 0) > 0
        ? paragraphPropertyFoldConflict(ending, revision)
        : undefined;
    if (conflict !== undefined)
      return refuse(
        DOCUMENT_OP_REFUSAL_REASONS.PENDING_PARAGRAPH_PROPERTY_CHANGE,
        conflict,
      );
    if (restyles && (ending.propertyChanges?.length ?? 0) === 0) {
      trailing.push(...paragraphsIn(list.slice(last.index + 1)));
      propertySource = retired;
      endFormatting = withMarkFormatting(
        handedOverProperties(retired),
        ending.formatting,
      );
      endFormattingStated = true;
    }
    reviewed = [
      retired,
      ...paragraphsIn(list.slice(retiredIndex + 1, first.index)),
      ...selected,
      ...trailing,
    ];
  }
  const endsContainer =
    trailing.at(-1) ??
    (terminal || keptBeforeBlock || blockedBeforeBlock ? last.paragraph : null);
  // Before a block, accepting keeps the last paragraph when pending joins
  // run words into the deletion: its mark has nowhere to go, and it holds
  // those words. Directly, the paragraphs go whole and the words keep the
  // properties of the paragraph that holds them, so the last paragraph takes
  // those, as a pending change of its own.
  const joinedWordsHolder =
    trackedBeforeBlock &&
    !blockedBeforeBlock &&
    pendingJoinsRunWordsInto(list, first.index)
      ? list[first.index - 1]
      : undefined;
  const holderRestyle =
    joinedWordsHolder?.type === "paragraph"
      ? {
          formatting: withMarkFormatting(
            handedOverProperties(joinedWordsHolder),
            last.paragraph.formatting,
          ),
          stated: true,
        }
      : undefined;
  // The paragraphs whose own mark the tracked deletion records deleted.
  const losesMark = (paragraph: Paragraph) =>
    paragraph !== endsContainer && !trailing.includes(paragraph);
  // The destination's only property-change slot may belong to a prior
  // join within the selected range. Leave that decision intact and hand
  // over the source's properties when its own deleted mark is accepted.
  const pendingOwner = last.paragraph.propertyChanges?.at(0)?.resolvesWith;
  const handsOverOnAcceptance =
    terminal &&
    finalTakesProperties &&
    op.move !== true &&
    revision.suggestionId === undefined &&
    propertySource !== undefined &&
    propertySource === previous &&
    propertySource.pPrMark === undefined &&
    pendingOwner !== undefined &&
    selected.some(
      ({ pPrMark }) =>
        pPrMark?.kind === "del" && pPrMark.info.id === pendingOwner,
    ) &&
    selected
      .slice(0, -1)
      .every(
        ({ pPrMark, propertyChanges }) =>
          pPrMark?.kind === "del" && (propertyChanges?.length ?? 0) === 0,
      ) &&
    !sameParagraphProperties(
      getParagraphPropertySnapshot(last.paragraph),
      endFormatting,
    );
  // A mark the same author's pending insertion or move added goes outright,
  // joining its paragraph to the next one, as deleting over one's own
  // insertion removes it; no deletion of an addition is recorded. Before a
  // table, the last paragraph has none to join and keeps the refusal. A mark
  // that ends a section is not taken back here: where its break goes is what
  // rejecting the insertion decides, so the deletion is recorded beside it
  // and that resolution moves the break.
  const joinsNext = new Set(
    reviewed.filter(
      (paragraph) =>
        losesMark(paragraph) &&
        paragraph.sectionProperties === undefined &&
        (paragraph !== last.paragraph || following?.type === "paragraph") &&
        (paragraph.pPrMark?.kind === "ins" ||
          paragraph.pPrMark?.kind === "moveTo") &&
        // One a deletion already takes stays with that deletion.
        paragraph.pPrMark.deletion === undefined &&
        isOwnRecord(paragraph.pPrMark.info, revision),
    ),
  );
  // A mark a pending deletion already records deleted stays as it is: the
  // break goes either way, under the deletion that took it first. So does an
  // added mark whose later deletion already took it. A move's source records
  // its own paragraphs' marks moved, so one already taken is not; a
  // paragraph a pending deletion takes whole between the last paragraph and
  // the break the move retires keeps its record.
  const keepsDeletedMark = (paragraph: Paragraph) =>
    (markPendingDeletion(paragraph) ||
      paragraph.pPrMark?.deletion !== undefined) &&
    !(op.move === true && selected.includes(paragraph));
  // Another owner's added mark the deletion takes keeps that insertion and
  // records the deletion beside it, as a later deletion of an insertion does;
  // so does one's own that ends a section, and one's own on the last
  // paragraph before a table whose rows are all pending insertion: it has no
  // paragraph to join, and accepting both records removes it without running
  // into the table. A paragraph before it that loses its own mark then runs
  // into the table, as it does when the paragraph is deleted directly.
  const beforeInsertedTable =
    following?.type === "table" &&
    following.rows.length > 0 &&
    following.rows.some(
      (row) => row.structuralChange?.type === "tableRowInsertion",
    );
  const deletesAddedMark = (paragraph: Paragraph) =>
    op.move !== true &&
    losesMark(paragraph) &&
    !joinsNext.has(paragraph) &&
    (paragraph.pPrMark?.kind === "ins" ||
      paragraph.pPrMark?.kind === "moveTo") &&
    paragraph.pPrMark.deletion === undefined &&
    (!isOwnRecord(paragraph.pPrMark.info, revision) ||
      paragraph.sectionProperties !== undefined ||
      (beforeInsertedTable && paragraph === last.paragraph));
  const overwrittenMark = reviewed.find(
    (paragraph) =>
      paragraph.pPrMark !== undefined &&
      !trailing.includes(paragraph) &&
      !(blockedBeforeBlock && paragraph === last.paragraph) &&
      !joinsNext.has(paragraph) &&
      !keepsDeletedMark(paragraph) &&
      !deletesAddedMark(paragraph),
  )?.pPrMark;
  if (overwrittenMark !== undefined) {
    return refuse(
      pendingParagraphMarkReason(overwrittenMark),
      "Deletion would overwrite a paragraph review record.",
    );
  }
  // Revisions in the content resolve as a tracked range deletion over them
  // does; a content control is deleted whole, as one, keeping its identity,
  // and accepting the deletion removes it.
  const selectedSet = new Set(selected);
  const tracked: Paragraph[] = [];
  for (const paragraph of reviewed) {
    let next = paragraph;
    if (selectedSet.has(paragraph)) {
      const form = deletedContent({
        paragraph,
        stamp: op.revision,
        rangedComments,
      });
      if (form.kind === "refused")
        return refuse(
          form.reason,
          "The selected paragraph content cannot be tracked.",
        );
      // A paragraph holding only empty containers, whose mark is already
      // pending deletion, has nothing left to record: a deletion of the empty
      // containers alone would be a change no reviewer sees.
      const nothingToRecord =
        form.kind === "deleted" &&
        !form.recordsContent &&
        keepsDeletedMark(paragraph);
      if (form.kind === "deleted" && !nothingToRecord)
        next = {
          ...paragraph,
          content:
            op.move === true
              ? asMoveHalf(form.content, op.revision.id, "from")
              : form.content,
        };
    }
    // The paragraph ending the container takes the properties the direct
    // deletion leaves it, whatever pending record its mark keeps.
    let restyle = paragraph === last.paragraph ? holderRestyle : undefined;
    if (paragraph === endsContainer && !handsOverOnAcceptance)
      restyle = { formatting: endFormatting, stated: endFormattingStated };
    if (joinsNext.has(paragraph)) {
      restyle = undefined;
      const { pPrMark: _removed, ...unmarked } = next;
      next = unmarked;
    } else if (keepsDeletedMark(paragraph)) {
      // Already deleted: the earlier record stands.
    } else if (deletesAddedMark(paragraph) && next.pPrMark !== undefined) {
      next = {
        ...next,
        pPrMark: {
          ...next.pPrMark,
          deletion: { info: stampInfo(op.revision) },
        },
      };
    } else if (losesMark(paragraph)) {
      next = {
        ...next,
        // A move's source marks its paragraph moved from, not deleted.
        pPrMark: {
          kind: op.move === true ? "moveFrom" : "del",
          info: stampInfo(op.revision),
          ...(handsOverOnAcceptance && paragraph === propertySource
            ? { handsOverProperties: true as const }
            : {}),
          ...(joinsPastTables && paragraph === previous
            ? { joinsPastTables: true as const }
            : {}),
        },
      };
    }
    if (
      restyle !== undefined &&
      // Stated properties handed over compare with what the paragraph
      // states; its own effective formatting with its effective formatting.
      !sameParagraphProperties(
        restyle.stated
          ? getParagraphPropertySnapshot(paragraph)
          : next.formatting,
        restyle.formatting,
      )
    ) {
      const conflict = paragraphPropertyFoldConflict(paragraph, op.revision);
      if (conflict !== undefined)
        return refuse(
          DOCUMENT_OP_REFUSAL_REASONS.PENDING_PARAGRAPH_PROPERTY_CHANGE,
          conflict,
        );
      const review = reviewFieldsOf(next);
      delete review.formatting;
      if (restyle.formatting !== undefined)
        review.formatting = restyle.formatting;
      review.propertyChanges = [
        foldedParagraphPropertyChange({
          paragraph,
          formatting: restyle.formatting,
          stamp: revision,
        }),
      ];
      next = withReviewFields(next, review);
      if (restyle.stated) registerStatedParagraphFormatting(next);
    }
    tracked.push(next);
  }
  // What a pending deletion already holds whole, empty and with its mark
  // taken, a further one records nothing on: no reader or file would show it.
  // Where the direct deletion changes nothing either, as for an empty
  // paragraph alone in its container, recording nothing is that deletion.
  // Where the direct deletion still changes something, as for a container's
  // last paragraph, which keeps its mark, holding only content a pending
  // deletion already takes, the suggestion records nothing a reviewer could
  // see or decide: a request that changes nothing.
  if (tracked.every((paragraph, index) => paragraph === reviewed[index])) {
    if (changesNothing) return unchanged(document);
    const pending = selected.find(keepsDeletedMark)?.pPrMark;
    if (pending !== undefined)
      return refuse(
        pendingParagraphMarkReason(pending),
        "The paragraph's pending deletion already owns the break.",
      );
    return refuse(
      DOCUMENT_OP_REFUSAL_REASONS.NO_CHANGE,
      "A tracked paragraph deletion would record nothing.",
    );
  }
  const fresh = freshenIdentities({
    before: reviewed,
    after: tracked,
    newIds: op.newIds ?? {},
    // Counted per key from the package's index, not a census of the package,
    // so a deletion costs what it touches, not the document's size.
    usedElsewhere: () => identitiesOutside(document, reviewed),
  });
  switch (fresh.kind) {
    case "needsIds":
      return refuse(
        DOCUMENT_OP_REFUSAL_REASONS.NEEDS_NEW_IDS,
        "Paragraph deletion needs more revision ids.",
      );
    case "invalidId":
      return refuse(
        DOCUMENT_OP_REFUSAL_REASONS.INVALID_NEW_ID,
        "Paragraph deletion received an invalid revision id.",
      );
    case "fresh": {
      const next =
        following?.type === "paragraph" && trailing.length === 0
          ? [following]
          : [];
      // Several marks can start with the operation stamp. Link to the mark
      // that actually supplied the properties after those ids are distinct.
      const sourceMark = fresh.paragraphs.find(
        (_, index) => reviewed[index] === propertySource,
      )?.pPrMark;
      const ownerId =
        sourceMark?.kind === "del"
          ? sourceMark.info.id
          : sourceMark?.deletion?.info.id;
      const newOwner =
        ownerId !== undefined &&
        propertySource !== undefined &&
        !markGoes(propertySource)
          ? ownerId
          : undefined;
      const marked = [...fresh.paragraphs, ...next];
      const original = [...reviewed, ...next];
      const changed = [...tracked, ...next];
      // Each paragraph whose mark went joins the one after it, which keeps
      // its own identity and properties.
      const blocks: BlockContent[] = [];
      const removed: string[] = [];
      const absorbed: ParagraphAbsorption[] = [];
      const modified = new Set<string>();
      let carried: ParagraphContent[] | undefined;
      let joining: string[] = [];
      for (const [index, markedParagraph] of marked.entries()) {
        const source = original[index];
        const change = markedParagraph.propertyChanges?.at(0);
        const paragraph =
          newOwner !== undefined &&
          source === endsContainer &&
          !source.propertyChanges?.length &&
          change !== undefined
            ? {
                ...markedParagraph,
                propertyChanges: [{ ...change, resolvesWith: newOwner }],
              }
            : markedParagraph;
        // Boundaries standing between consecutive paragraphs in the span stay
        // between them, or join into a paragraph that joins across them.
        const previousSource = index > 0 ? original[index - 1] : undefined;
        const gapBoundaries =
          previousSource !== undefined && source !== undefined
            ? list
                .slice(list.indexOf(previousSource) + 1, list.indexOf(source))
                .filter(standsBetween)
            : [];
        if (gapBoundaries.length > 0) {
          if (carried === undefined) blocks.push(...gapBoundaries);
          // A join carries only boundaries across: a table it waits on
          // (`joinsPastTables`) is never carried into a paragraph.
          else carried.push(...gapBoundaries.filter(isBlockBoundary));
        }
        if (source !== undefined && joinsNext.has(source)) {
          carried = [...(carried ?? []), ...paragraph.content];
          removed.push(paragraph.paraId ?? "");
          joining.push(paragraph.paraId ?? "");
          continue;
        }
        const joined =
          carried === undefined
            ? paragraph
            : { ...paragraph, content: [...carried, ...paragraph.content] };
        if (carried !== undefined || changed[index] !== source)
          modified.add(joined.paraId ?? "");
        for (const id of joining)
          absorbed.push({ absorbed: id, survivor: joined.paraId ?? "" });
        joining = [];
        carried = undefined;
        blocks.push(joined);
      }
      const result = applyOps(document, [replacement(blocks, original)]);
      if (result.isErr())
        return refuse(result.error.reason, result.error.message);
      return Result.ok({
        ...result.value,
        touched: {
          modified: [...modified],
          inserted: [],
          removed,
          ...(absorbed.length === 0 ? {} : { absorbed }),
        },
      });
    }
    default: {
      const unreachable: never = fresh;
      return unreachable;
    }
  }
};
