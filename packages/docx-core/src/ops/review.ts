/**
 * Tracked changes: how an operation carrying a {@link RevisionStamp} records
 * its edit instead of making it, and the pieces resolution shares with it.
 *
 * A tracked insertion or deletion wraps the leaves it names in an `Insertion`
 * or `Deletion` carrying the stamp. The wrapper goes at the deepest level
 * that admits one: the paragraph, an inline content control, a transparent
 * wrapper, and for a deletion also an insertion or a move the range falls
 * inside. Records below that level which the range cuts (runs, hyperlinks,
 * and for an insertion another stamp's insertion) are cut at the range ends,
 * each piece keeping every field of the record, as a direct edit cuts them.
 */

import { panic } from "better-result";

import {
  finalizeParagraphFormatting,
  type Paragraph,
  type ParagraphContent,
  type ParagraphFormatting,
  type ParagraphMarkFormatting,
  type ParagraphMarkPropertyChange,
  type ParagraphPropertyChange,
  PROPERTY_REVISION_KINDS,
  type RunPropertyChange,
  type TrackedChangeInfo,
  type TrackedRunContent,
} from "../model/document";
import { maxOf } from "../model/extremes";
import { paragraphMarkRecords } from "../model/paragraphMarkRecords";
import {
  acceptCopyOriginAncestor,
  addCopyOriginAncestorsInNodes,
  addCopyOriginToExistingAncestor,
  isTrackedRunContent,
} from "./copyOriginAncestors";
import { structurallyEqual } from "./equality";
import { IDENTITY_SPACES, type KeyMembership, slotKey } from "./ids";
import {
  alikeDepth,
  childNodes,
  type Cursor,
  fieldResultOf,
  type Gap,
  type InlineNode,
  isCommentAnchor,
  isParagraphContent,
  mergeLists,
  ownRunPropertyChanges,
  partitionNode,
  rebuildNode,
  sameOwnFields,
  spanningRecords,
  startCursor,
} from "./leaves";
import { isTrackedChild } from "./offsets";
import {
  getParagraphPropertySnapshot,
  transferParagraphPropertySnapshot,
} from "./paragraphPropertySnapshot";
import {
  DOCUMENT_OP_REFUSAL_REASONS,
  type DocumentOpRefusalReason,
} from "./refusal";
import { runsMergeable } from "./runMerge";
import { identitySlots } from "./slots";
import {
  PARAGRAPH_MARK_FORMATTING_KEYS,
  type ParagraphReviewFields,
  type RevisionStamp,
} from "./types";

// ---------------------------------------------------------------------------
// Stamps
// ---------------------------------------------------------------------------

/** The tracked-change metadata a stamp writes on the records it creates. */
export const stampInfo = (stamp: RevisionStamp): TrackedChangeInfo => {
  const info: TrackedChangeInfo = {
    id: stamp.id,
    author: stamp.author,
    date: stamp.date,
  };
  if (stamp.initials !== undefined) {
    info.initials = stamp.initials;
  }
  if (stamp.suggestionId !== undefined) {
    info.suggestionId = stamp.suggestionId;
  }
  return info;
};

/** Whether a record's metadata is the stamp's, whatever its id. */
export const carriesStamp = (
  info: TrackedChangeInfo,
  stamp: RevisionStamp,
): boolean =>
  structurallyEqual({ ...info, id: 0 }, { ...stampInfo(stamp), id: 0 });

/** Tracked insertions, deletions and moves. */
export type TrackedWrapper = Extract<
  InlineNode,
  { type: "insertion" | "deletion" | "moveFrom" | "moveTo" }
>;

export const isTrackedWrapper = (node: InlineNode): node is TrackedWrapper =>
  node.type === "insertion" ||
  node.type === "deletion" ||
  node.type === "moveFrom" ||
  node.type === "moveTo";

/** Tracked content on its way in: an insertion or the destination of a move. */
export const isAddedRevision = (
  node: InlineNode,
): node is Extract<TrackedWrapper, { type: "insertion" | "moveTo" }> =>
  node.type === "insertion" || node.type === "moveTo";

/** Tracked content on its way out: a deletion or the source of a move. */
export const isRemovedRevisionNode = (
  node: InlineNode,
): node is Extract<TrackedWrapper, { type: "deletion" | "moveFrom" }> =>
  node.type === "deletion" || node.type === "moveFrom";

/** The tracked-change metadata of every record a paragraph and its content carry. */
const revisionInfosOf = (paragraph: Paragraph): TrackedChangeInfo[] => {
  const out: TrackedChangeInfo[] = [];
  for (const change of paragraph.propertyChanges ?? []) out.push(change.info);
  if (paragraph.markPropertyChange !== undefined)
    out.push(
      paragraph.markPropertyChange.info,
      ...(paragraph.markPropertyChange.previousMarkRecords ?? []).map(
        ({ info }) => info,
      ),
    );
  if (paragraph.pPrMark !== undefined)
    out.push(
      ...paragraphMarkRecords(paragraph.pPrMark).map(({ info }) => info),
    );
  const visit = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (isTrackedWrapper(node)) out.push(node.info);
      for (const change of ownRunPropertyChanges(node)) out.push(change.info);
      visit(childNodes(node) ?? []);
    }
  };
  visit(paragraph.content);
  return out;
};

/**
 * The revision ids of the records carrying the stamp that `known` does not
 * name (slot keys): the records an operation created, in document order.
 */
export const stampedRevisionIds = (
  paragraphs: readonly Paragraph[],
  stamp: RevisionStamp,
  known: KeyMembership,
): number[] => {
  const out: number[] = [];
  for (const paragraph of paragraphs) {
    for (const info of revisionInfosOf(paragraph)) {
      const key = slotKey({ space: IDENTITY_SPACES.REVISION, id: info.id });
      if (
        carriesStamp(info, stamp) &&
        !known.has(key) &&
        !out.includes(info.id)
      ) {
        out.push(info.id);
      }
    }
  }
  return out;
};

/** A pending property change and the properties its carrier states with it. */
type RecordedProperties = {
  change: RunPropertyChange | ParagraphPropertyChange;
  formatting: object | undefined;
};

/** By revision id, what each pending property change of the paragraphs records. */
const recordedPropertiesOf = (
  paragraphs: readonly Paragraph[],
): Map<number, RecordedProperties[]> => {
  const out = new Map<number, RecordedProperties[]>();
  const add = (id: number, recorded: RecordedProperties) => {
    const list = out.get(id);
    if (list === undefined) out.set(id, [recorded]);
    else list.push(recorded);
  };
  const visit = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (node.type === "run")
        for (const change of node.propertyChanges ?? [])
          add(change.info.id, { change, formatting: node.formatting });
      visit(childNodes(node) ?? fieldResultOf(node) ?? []);
    }
  };
  for (const paragraph of paragraphs) {
    for (const change of paragraph.propertyChanges ?? [])
      add(change.info.id, { change, formatting: paragraph.formatting });
    visit(paragraph.content);
  }
  return out;
};

const sameRecordedSet = (
  left: readonly RecordedProperties[],
  right: readonly RecordedProperties[],
): boolean => {
  const covers = (
    from: readonly RecordedProperties[],
    into: readonly RecordedProperties[],
  ) => from.every((one) => into.some((other) => structurallyEqual(one, other)));
  return covers(left, right) && covers(right, left);
};

type FoldedRevisionIdsOptions = {
  /** The paragraphs the operation replaced, as they were. */
  before: readonly Paragraph[];
  /** The paragraphs it left in their place. */
  after: readonly Paragraph[];
  stamp: RevisionStamp;
  /** Slot keys of the ids the document held before the operation. */
  known: KeyMembership;
};

/**
 * The revision ids of pending property changes an operation folded its edit
 * into, in document order: ids the document already held whose changes now
 * carry the stamp and record other properties than before. Accepting or
 * rejecting one of them accepts or rejects that edit too.
 */
export const foldedRevisionIds = ({
  before,
  after,
  stamp,
  known,
}: FoldedRevisionIdsOptions): number[] => {
  const prior = recordedPropertiesOf(before);
  const out: number[] = [];
  for (const [id, recorded] of recordedPropertiesOf(after)) {
    const previous = prior.get(id);
    if (
      previous !== undefined &&
      known.has(slotKey({ space: IDENTITY_SPACES.REVISION, id })) &&
      recorded.some(({ change }) => carriesStamp(change.info, stamp)) &&
      !sameRecordedSet(previous, recorded)
    )
      out.push(id);
  }
  return out;
};

// ---------------------------------------------------------------------------
// Paragraph properties a property change records
// ---------------------------------------------------------------------------

const MARK_KEYS: ReadonlySet<string> = new Set(PARAGRAPH_MARK_FORMATTING_KEYS);

/** Whether a patch or property set names a key of the paragraph mark's run properties. */
export const namesMarkFormatting = (formatting: object): boolean =>
  Object.entries(formatting).some(
    ([key, value]) => value !== undefined && MARK_KEYS.has(key),
  );

/** Whether a patch names any paragraph properties outside the mark. */
export const namesParagraphFormatting = (formatting: object): boolean =>
  Object.entries(formatting).some(
    ([key, value]) => value !== undefined && !MARK_KEYS.has(key),
  );

const pick = (
  formatting: ParagraphFormatting | undefined,
  keep: (key: string) => boolean,
): ParagraphFormatting | undefined => {
  if (formatting === undefined) {
    return undefined;
  }
  // SAFETY: the entries are a subset of a `ParagraphFormatting`'s own.
  return Object.fromEntries(
    Object.entries(formatting).filter(([key]) => keep(key)),
  ) as ParagraphFormatting;
};

/** The paragraph properties a `w:pPrChange` records: all but the mark's run properties. */
export const paragraphPropertiesOf = (
  formatting: ParagraphFormatting | undefined,
): ParagraphFormatting | undefined =>
  pick(formatting, (key) => !MARK_KEYS.has(key));

/** The paragraph mark's run properties of a property set; `undefined` when it states none. */
const markFormattingOf = (
  formatting: ParagraphFormatting | undefined,
): ParagraphMarkFormatting | undefined => {
  const marks = pick(formatting, (key) => MARK_KEYS.has(key));
  return marks === undefined || Object.keys(marks).length === 0
    ? undefined
    : marks;
};

/** Snapshot the authored run properties a mark revision replaces. */
export const paragraphMarkPropertyChange = (
  info: TrackedChangeInfo,
  paragraph: Paragraph,
): ParagraphMarkPropertyChange => {
  const previousFormatting = markFormattingOf(
    getParagraphPropertySnapshot(paragraph),
  );
  const type = PROPERTY_REVISION_KINDS.paragraphMarkPropertyChange;
  return previousFormatting === undefined
    ? { type, info }
    : { type, info, previousFormatting };
};

/** Whether two property sets state the same paragraph properties. */
export const sameParagraphProperties = (
  left: ParagraphFormatting | undefined,
  right: ParagraphFormatting | undefined,
): boolean =>
  structurallyEqual(
    paragraphPropertiesOf(left) ?? {},
    paragraphPropertiesOf(right) ?? {},
  );

/** Whether a paragraph property edit returned a pending review to its baseline. */
export const paragraphPropertyChangeReturnsToBaseline = (
  change: ParagraphPropertyChange,
  formatting: ParagraphFormatting | undefined,
): boolean =>
  sameParagraphProperties(
    finalizeParagraphFormatting(change.previousFormatting),
    finalizeParagraphFormatting(formatting),
  );

/** Whether two property sets state the same run properties for the paragraph mark. */
export const sameMarkFormatting = (
  left: ParagraphFormatting | undefined,
  right: ParagraphFormatting | undefined,
): boolean =>
  structurallyEqual(
    markFormattingOf(left) ?? {},
    markFormattingOf(right) ?? {},
  );

/**
 * The paragraph properties of `properties` with the mark's run properties of
 * `marks`. `undefined` when the first is absent and the second states no mark
 * properties.
 */
export const withMarkFormatting = (
  properties: ParagraphFormatting | undefined,
  marks: ParagraphFormatting | undefined,
): ParagraphFormatting | undefined => {
  const markFormatting = markFormattingOf(marks);
  if (properties === undefined && markFormatting === undefined) {
    return undefined;
  }
  return { ...paragraphPropertiesOf(properties), ...markFormatting };
};

/**
 * A tracked paragraph property change from the paragraph's authored
 * properties, recording `formatting` as the properties it now has, as a
 * reopened file reads them from the paragraph's own `w:pPr`.
 */
export const paragraphPropertyChange = (
  info: TrackedChangeInfo,
  paragraph: Paragraph,
  formatting: ParagraphFormatting | undefined,
): ParagraphPropertyChange => {
  const change: ParagraphPropertyChange = {
    type: "paragraphPropertyChange",
    info,
  };
  const recorded = paragraphPropertiesOf(
    getParagraphPropertySnapshot(paragraph),
  );
  if (recorded !== undefined) {
    change.previousFormatting = recorded;
  }
  if (formatting !== undefined) change.currentFormatting = formatting;
  return change;
};

type FoldParagraphPropertyChangeOptions = {
  paragraph: Paragraph;
  formatting: ParagraphFormatting | undefined;
  stamp: RevisionStamp;
};

/**
 * Whether folding a suggestion's stamp into a pending property change would
 * take over a record outside that suggestion. A paragraph or a run holds one
 * property change, and a suggestion is resolved by its id: rejecting it would
 * discard the other change with its own.
 */
export const takesOverOtherSuggestion = (
  pending: { info: TrackedChangeInfo } | undefined,
  stamp: RevisionStamp,
): boolean =>
  pending !== undefined &&
  stamp.suggestionId !== undefined &&
  pending.info.suggestionId !== stamp.suggestionId;

/** Why a tracked edit cannot fold into this paragraph's pending change. */
export const paragraphPropertyFoldConflict = (
  paragraph: Paragraph,
  stamp: RevisionStamp,
): string | undefined => {
  const pending = paragraph.propertyChanges?.at(0);
  if (takesOverOtherSuggestion(pending, stamp))
    return "A suggestion cannot take over another pending paragraph property change.";
  // A join's alignment can fold into its own record. A later edit cannot
  // change its attribution while resolving the mark still decides it.
  if (pending?.resolvesWith !== undefined && !carriesStamp(pending.info, stamp))
    return "Resolve the pending paragraph join before tracking a different change to its properties.";
  return undefined;
};

export const RUN_FOLD_INTO_OTHER_SUGGESTION_MESSAGE =
  "A suggestion cannot take over another pending run property change.";

/** A pending record's attribution once a later edit folds into it: its id stays. */
export const foldedRecordInfo = <Info extends TrackedChangeInfo>(
  existing: Info,
  stamp: RevisionStamp,
): Info => {
  const info: Info = { ...existing, ...stampInfo(stamp), id: existing.id };
  if (stamp.initials === undefined) delete info.initials;
  if (stamp.suggestionId === undefined) delete info.suggestionId;
  // A companion date belongs to the previous attribution, not the new stamp.
  delete info.utcDate;
  return info;
};

/** Fold paragraph formatting into one review, retaining its id and original baseline. */
export const foldedParagraphPropertyChange = ({
  paragraph,
  formatting,
  stamp,
}: FoldParagraphPropertyChangeOptions): ParagraphPropertyChange => {
  const existing = paragraph.propertyChanges?.at(0);
  if (existing === undefined)
    return paragraphPropertyChange(stampInfo(stamp), paragraph, formatting);
  const change = { ...existing, info: foldedRecordInfo(existing.info, stamp) };
  // The properties the paragraph now has, as a reopened file reads them.
  if (formatting === undefined) delete change.currentFormatting;
  else change.currentFormatting = formatting;
  return change;
};

/** The review fields a paragraph states, each only when present. */
export const reviewFieldsOf = (
  paragraph: ParagraphReviewFields,
): ParagraphReviewFields => {
  const fields: ParagraphReviewFields = {};
  const formatting = finalizeParagraphFormatting(paragraph.formatting);
  if (formatting !== undefined) fields.formatting = formatting;
  if (paragraph.propertyChanges !== undefined)
    fields.propertyChanges = paragraph.propertyChanges;
  if (paragraph.markPropertyChange !== undefined)
    fields.markPropertyChange = paragraph.markPropertyChange;
  if (paragraph.pPrMark !== undefined) fields.pPrMark = paragraph.pPrMark;
  return fields;
};

/**
 * The paragraph with exactly these review fields. Review fields that carry a
 * property snapshot give it to the paragraph with their formatting.
 */
export const withReviewFields = (
  paragraph: Paragraph,
  review: ParagraphReviewFields,
): Paragraph => {
  const next: Paragraph = { ...paragraph };
  delete next.formatting;
  delete next.propertyChanges;
  delete next.markPropertyChange;
  delete next.pPrMark;
  const formatting = finalizeParagraphFormatting(review.formatting);
  if (formatting !== undefined) next.formatting = formatting;
  if (review.propertyChanges !== undefined)
    next.propertyChanges = review.propertyChanges;
  if (review.markPropertyChange !== undefined)
    next.markPropertyChange = review.markPropertyChange;
  if (review.pPrMark !== undefined) next.pPrMark = review.pPrMark;
  transferParagraphPropertySnapshot({ source: review, target: next });
  return next;
};

// ---------------------------------------------------------------------------
// Wrapping leaves in a tracked change
// ---------------------------------------------------------------------------

/** Which tracked change a wrap records. */
export const WRAP_KINDS: Readonly<{
  readonly INSERTION: "insertion";
  readonly DELETION: "deletion";
}> = Object.freeze({
  INSERTION: "insertion",
  DELETION: "deletion",
} as const);

export type WrapKind = (typeof WRAP_KINDS)[keyof typeof WRAP_KINDS];

/** What a wrap does with a record the range runs into but does not cover. */
type SpanningAction = "cut" | "descend" | "keep" | "refuse";

const spanningAction = (
  node: InlineNode,
  kind: WrapKind,
  stamp: RevisionStamp,
): SpanningAction => {
  if (node.type === "inlineSdt" || node.type === "inlineWrapper") {
    return "descend";
  }
  if (isTrackedWrapper(node) && isAddedRevision(node)) {
    if (kind === WRAP_KINDS.DELETION) return "descend";
    // Another stamp's insertion is split around the new one, never nested in.
    return carriesStamp(node.info, stamp) ? "keep" : "cut";
  }
  if (isRemovedRevisionNode(node)) {
    return kind === WRAP_KINDS.DELETION ? "keep" : "refuse";
  }
  return "cut";
};

/**
 * Whether the wrap takes this comment reference in: one
 * {@link WrapOptions.takenReferences} names, or the reference of a range the
 * deletion owns whole ({@link WrapOptions.deletesCommentAnchors}).
 */
const takesReference = (node: InlineNode, state: WrapState): boolean =>
  node.type === "commentReference" &&
  ((state.commentAnchorsStand && state.takenReferences.has(node.id)) ||
    state.deletesCommentAnchors?.has(node.id) === true);

/**
 * What a wrap does with a record the range covers whole; a refusal names
 * why the record cannot go in.
 */
type CoveredAction =
  "wrap" | "skip" | "descend" | { refuse: DocumentOpRefusalReason };

/** Whether a record holds a comment anchor at any depth. */
const holdsCommentAnchor = (
  node: InlineNode,
  owned?: ReadonlySet<number>,
): boolean =>
  (childNodes(node) ?? []).some(
    (child) =>
      (isCommentAnchor(child) && owned?.has(child.id) !== true) ||
      holdsCommentAnchor(child, owned),
  );

const holdsKeptBoundary = (
  node: InlineNode,
  kept: ReadonlySet<InlineNode>,
): boolean =>
  (childNodes(node) ?? []).some(
    (child) => kept.has(child) || holdsKeptBoundary(child, kept),
  );

/**
 * A tracked change takes in no bare comment anchor whose range it does not
 * own. A deletion of a range leaves an endpoint whose partner stands outside
 * it where it is (`keptBoundaries`), and takes in both anchors of a range it
 * covers whole (`deletesCommentAnchors`), as deleting the range directly
 * removes them. A deletion of a range,
 * which records its resolution joins, takes in a content control or
 * hyperlink holding one: accepting it removes every comment anchor it holds,
 * as deleting the range directly does. A transparent wrapper holding one is
 * still refused, as a bare anchor is. A deletion of whole paragraphs leaves
 * the bare comment anchors, a comment's reference included, standing outside
 * it (`commentAnchorsStand`): they are no content of the paragraphs, and accepting it hands them to the nearest
 * paragraph that stays, as deleting the paragraphs directly does. It leaves
 * an anchor a content control or transparent wrapper holds standing there
 * too, the deletion going inside the container around its other content
 * (`descend`); a hyperlink cannot hold a deletion, so it is cut around such
 * an anchor instead ({@link splitAtStandingAnchors}). A
 * deletion recording no joins takes in no record holding one: accepting it
 * keeps the anchors of comment ranges that continue past it, which removing
 * that content directly does not keep where they were. So it goes inside a
 * content control or transparent wrapper holding one, and meets each anchor
 * there as a bare one (taken in with a range it owns whole, else a dependent
 * record of the comment); a hyperlink, which holds no deletion, is refused
 * as holding that dependent record. An insertion may hold one inside a
 * record it takes in whole: rejecting keeps every boundary it held.
 */
const coveredAction = (node: InlineNode, state: WrapState): CoveredAction => {
  if (state.keptBoundaries?.has(node)) return "skip";
  if (
    state.keptBoundaries !== undefined &&
    (node.type === "inlineSdt" ||
      node.type === "inlineWrapper" ||
      isAddedRevision(node)) &&
    holdsKeptBoundary(node, state.keptBoundaries)
  )
    return "descend";
  if (isCommentAnchor(node)) {
    if (state.deletesCommentAnchors?.has(node.id)) return "wrap";
    if (takesReference(node, state)) return "wrap";
    if (state.commentAnchorsStand) return "skip";
    return { refuse: DOCUMENT_OP_REFUSAL_REASONS.DEPENDENT_RECORDS };
  }
  if (state.kind === WRAP_KINDS.DELETION) {
    if (isRemovedRevisionNode(node)) return "skip";
    if (isAddedRevision(node)) return "descend";
    const container =
      node.type === "inlineSdt" || node.type === "inlineWrapper";
    if (state.commentAnchorsStand) {
      if (!holdsStandingAnchor(node, state)) return "wrap";
      if (container) return "descend";
      // Of the records that hold others, insertions and moved-in content
      // are gone into and removed content kept above, and a hyperlink
      // holding a standing anchor is cut around it before it gets here.
      return panic("Only a container holds an anchor a deletion leaves.");
    }
    if (
      (state.resolutionJoin === undefined || node.type === "inlineWrapper") &&
      holdsCommentAnchor(node, state.deletesCommentAnchors)
    )
      return container
        ? "descend"
        : { refuse: DOCUMENT_OP_REFUSAL_REASONS.DEPENDENT_RECORDS };
  }
  return "wrap";
};

/** Whether a record holds, at any depth, a comment anchor a deletion of whole paragraphs leaves standing. */
const holdsStandingAnchor = (node: InlineNode, state: WrapState): boolean =>
  (childNodes(node) ?? []).some(
    (child) =>
      (isCommentAnchor(child) && !takesReference(child, state)) ||
      holdsStandingAnchor(child, state),
  );

/** A piece of a record cut around the anchors it leaves standing. */
type StandingPiece = {
  node: InlineNode;
  /** Whether the piece holds only the standing anchors, which stay outside the deletion. */
  standing: boolean;
};

/**
 * A record a deletion of whole paragraphs covers, cut around the comment
 * anchors in it the deletion leaves standing: pieces of it holding the
 * anchors alternate with pieces holding the rest, and each seam is as deep
 * as the records cut there. A hyperlink cannot hold a deletion, so its
 * pieces holding content are wrapped whole and the pieces holding the anchors
 * stay, as a deletion of a range in the link leaves them. Rejecting joins the
 * pieces back at those depths; accepting leaves the anchors where the
 * content was, inside the link.
 */
const splitAtStandingAnchors = (
  node: InlineNode,
  state: WrapState,
): { pieces: StandingPiece[]; seams: number[] } => {
  const parts: { standing: boolean; children: InlineNode[] }[] = [];
  const seams: number[] = [];
  const add = (standing: boolean, child: InlineNode, inner: number): void => {
    const last = parts.at(-1);
    if (last?.standing === standing && inner === 0) {
      last.children.push(child);
      return;
    }
    if (last !== undefined) seams.push(1 + inner);
    parts.push({ standing, children: [child] });
  };
  for (const child of childNodes(node) ?? []) {
    if (isCommentAnchor(child) && !takesReference(child, state)) {
      add(true, child, 0);
      continue;
    }
    if (!holdsStandingAnchor(child, state)) {
      add(false, child, 0);
      continue;
    }
    const inner = splitAtStandingAnchors(child, state);
    for (const [index, piece] of inner.pieces.entries())
      add(
        piece.standing,
        piece.node,
        index === 0 ? 0 : (inner.seams[index - 1] ?? 0),
      );
  }
  return {
    pieces: parts.map(({ standing, children }) => ({
      standing,
      node: rebuildNode(node, children),
    })),
    seams,
  };
};

/**
 * Whether two deletions merge without changing what accepting removes. A
 * deletion recording joins removes the comment anchors it holds; one
 * recording none keeps those of ranges that continue past it, and a merge of
 * the two records no joins. So a deletion recording joins that holds an
 * anchor merges only with another recording joins.
 */
const mergeKeepsAnchorRemoval = (
  left: TrackedWrapper,
  right: TrackedWrapper,
): boolean => {
  if (left.type !== "deletion" || right.type !== "deletion") return true;
  if (
    (left.resolutionJoins === undefined) ===
    (right.resolutionJoins === undefined)
  )
    return true;
  return !holdsCommentAnchor(left.resolutionJoins === undefined ? right : left);
};

type Entry = {
  node: InlineNode;
  covered: boolean;
  /** The first covered entry in document order: the wrap's start. */
  first?: true;
  joinBefore?: number;
  joinAfter?: number;
  joinOnRemoval?: number;
  retainedAfter?: NonNullable<
    TrackedWrapper["resolutionJoins"]
  >["retainedAfter"];
};

type WrapState = {
  adjacentRecords: "merge" | "separate";
  acceptance: NonNullable<TrackedWrapper["resolutionJoins"]>["acceptance"];
  gaps: readonly [Gap, Gap];
  resolutionJoin: number | undefined;
  /** See {@link WrapOptions.startJoin}. */
  startJoin: number;
  /** Whether the wrap has met its first covered entry. */
  started: boolean;
  depth: number;
  kind: WrapKind;
  stamp: RevisionStamp;
  /** The wrappers the wrap created and has not merged away. */
  created: Set<InlineNode>;
  copiedBoundaries: Set<InlineNode>;
  /** Whether the wrap recorded anything: a wrapper created, or merged into a neighbour. */
  recorded: boolean;
  refusal: DocumentOpRefusalReason | undefined;
  /** Whether bare comment range anchors stand outside the deletion, as whole paragraphs leave them. */
  commentAnchorsStand: boolean;
  /** See {@link WrapOptions.takenReferences}. */
  takenReferences: ReadonlySet<number>;
  deletesCommentAnchors: ReadonlySet<number> | undefined;
  keptBoundaries: ReadonlySet<InlineNode> | undefined;
};

/** Cut facts a deletion's merge can carry: the join depths at its edges and on removal. */
const plainCutJoins = (
  joins: TrackedWrapper["resolutionJoins"],
): joins is { before: number; after: number; remove: number } =>
  joins !== undefined &&
  Object.keys(joins).every(
    (key) => key === "before" || key === "after" || key === "remove",
  );

/** Which of two neighbouring deletions a cut fact stands on. */
type SeamSide = {
  deletion: TrackedWrapper;
  /** Its edge at the other deletion. */
  edge: "start" | "end";
  other: TrackedWrapper;
};

/**
 * What a deletion records once it is one with its neighbour, and how deeply
 * the two join. A cut that text withdrawn between them left waits for these
 * two deletions alone: one record, they have nothing left to wait for, and
 * their content joins as the cut would have. Any other wait stays, as
 * recorded.
 */
const settledAtSeam = ({
  deletion,
  edge,
  other,
}: SeamSide): { joins: TrackedWrapper["resolutionJoins"]; depth: number } => {
  const joins = deletion.resolutionJoins;
  if (joins?.deferredRemove === undefined) return { joins, depth: 0 };
  const { deferredRemove, ...rest } = joins;
  const between = new Set([deletion.info.id, other.info.id]);
  return deferredRemove.every(
    (seam) =>
      seam.edge === edge &&
      seam.blockers.every((blocker) => between.has(blocker)),
  )
    ? {
        joins: rest,
        depth: maxOf(
          deferredRemove.map((seam) => seam.depth),
          0,
        ),
      }
    : { joins, depth: 0 };
};

/**
 * Two neighbouring deletions carrying one stamp as one record, when each was
 * cut by an edit and records nothing but its join depths, or came with the
 * file and records no cut at all. Resolving the one record does what
 * resolving both does. Rejecting joins the content at each outer edge as its
 * side's deletion did and, between them, as deeply as either did; accepting
 * rejoins what is left either side as deeply as either removal did. A
 * deletion that came with the file joins alike runs at its edges, so the
 * record either one came with keeps no depths: alike runs meeting between
 * the two are merged, as rejecting would merge them. `keep` names the
 * wrapper whose identity stands. `undefined` when the pair records anything
 * else.
 */
const mergedCutDeletions = (
  left: TrackedWrapper,
  right: TrackedWrapper,
  keep: TrackedWrapper,
): InlineNode | undefined => {
  if (left.type !== "deletion" || right.type !== "deletion") return undefined;
  const atLeft = settledAtSeam({ deletion: left, edge: "end", other: right });
  const atRight = settledAtSeam({
    deletion: right,
    edge: "start",
    other: left,
  });
  const leftJoins = atLeft.joins;
  const rightJoins = atRight.joins;
  const cut = (joins: TrackedWrapper["resolutionJoins"]) =>
    joins === undefined || plainCutJoins(joins);
  if (
    !cut(leftJoins) ||
    !cut(rightJoins) ||
    (leftJoins === undefined && rightJoins === undefined) ||
    !mergeKeepsAnchorRemoval(left, right)
  )
    return undefined;
  const last = left.content.at(-1);
  const first = right.content.at(0);
  let depth = 0;
  if (plainCutJoins(leftJoins) && plainCutJoins(rightJoins)) {
    // An intervening edit can bring differently formatted runs to the cut.
    // They survive rejection as two runs inside the same deletion.
    const distinctRuns =
      last?.type === "run" &&
      first?.type === "run" &&
      (last.propertyChanges?.length ?? 0) === 0 &&
      (first.propertyChanges?.length ?? 0) === 0 &&
      !sameOwnFields(last, first);
    if (!distinctRuns) depth = Math.max(leftJoins.after, rightJoins.before);
  } else if (
    last?.type === "run" &&
    first?.type === "run" &&
    runsMergeable(last, first)
  )
    depth = alikeDepth(last, first);
  const settled = Math.max(atLeft.depth, atRight.depth);
  // Formatting changed since the cut keeps its records apart, as rejecting
  // the two would.
  if (settled > depth && last !== undefined && first !== undefined)
    depth = Math.max(depth, Math.min(settled, alikeDepth(last, first)));
  let retires = false;
  const content = mergeLists(left.content, right.content, depth, {
    mode: "exact",
    onMerge: (_first, second) => {
      retires ||= identitySlots(second).length > 0;
    },
  });
  // A record merged between them would retire an identity rejecting restores.
  if (content === undefined || retires) return undefined;
  const merged = rebuildNode(keep, content);
  if (merged.type !== "deletion") return undefined;
  const { resolutionJoins: _joins, ...authored } = merged;
  return plainCutJoins(leftJoins) && plainCutJoins(rightJoins)
    ? {
        ...authored,
        resolutionJoins: {
          before: leftJoins.before,
          after: rightJoins.after,
          // The cut the text between them left goes with them, where both cut
          // what holds them: at its edge there is nothing on that side of it.
          remove: Math.max(
            leftJoins.remove,
            rightJoins.remove,
            Math.min(settled, leftJoins.before, rightJoins.after),
          ),
        },
      }
    : authored;
};

/** Merge a created wrapper into a neighbour carrying the same stamp: the left one, else the right. */
const mergeWithStampedNeighbour = (
  out: InlineNode[],
  index: number,
  state: WrapState,
): void => {
  const wrapper = out[index];
  if (wrapper === undefined || !isTrackedWrapper(wrapper)) return;
  const stamped = (
    neighbour: InlineNode | undefined,
  ): neighbour is TrackedWrapper =>
    neighbour !== undefined &&
    isTrackedWrapper(neighbour) &&
    neighbour.type === wrapper.type &&
    !state.created.has(neighbour) &&
    carriesStamp(neighbour.info, state.stamp);
  const before = out[index - 1];
  const after = out[index + 1];
  // A deletion cut out next to one of the same stamp continues it, as
  // consecutive deletions by one author read as one change.
  const intoBefore = stamped(before)
    ? mergedCutDeletions(before, wrapper, before)
    : undefined;
  if (intoBefore !== undefined) {
    state.created.delete(wrapper);
    out.splice(index - 1, 2, intoBefore);
    return;
  }
  // The deletion that was there keeps its id.
  const intoAfter = stamped(after)
    ? mergedCutDeletions(wrapper, after, after)
    : undefined;
  if (intoAfter !== undefined) {
    state.created.delete(wrapper);
    out.splice(index, 2, intoAfter);
    return;
  }
  const matching = (
    neighbour: InlineNode | undefined,
  ): neighbour is TrackedWrapper =>
    neighbour !== undefined &&
    isTrackedWrapper(neighbour) &&
    neighbour.type === wrapper.type &&
    wrapper.resolutionJoins?.acceptance === undefined &&
    neighbour.resolutionJoins?.acceptance === undefined &&
    !(
      wrapper.resolutionJoins !== undefined &&
      neighbour.resolutionJoins !== undefined &&
      (wrapper.resolutionJoins.before > 0 ||
        wrapper.resolutionJoins.after > 0 ||
        wrapper.resolutionJoins.remove > 0 ||
        neighbour.resolutionJoins.before > 0 ||
        neighbour.resolutionJoins.after > 0 ||
        neighbour.resolutionJoins.remove > 0)
    ) &&
    mergeKeepsAnchorRemoval(neighbour, wrapper) &&
    !state.created.has(neighbour) &&
    carriesStamp(neighbour.info, state.stamp);
  const left = out[index - 1];
  if (matching(left)) {
    const merged = mergeLists([left], [wrapper], 1);
    if (merged !== undefined) {
      state.created.delete(wrapper);
      out.splice(index - 1, 2, ...merged);
    }
    return;
  }
  const right = out[index + 1];
  if (matching(right)) {
    // The wrapper that was there keeps its id.
    const merged = mergeLists([wrapper], [right], 1, {
      mode: "exact",
      identity: "second",
    });
    if (merged !== undefined) {
      state.created.delete(wrapper);
      out.splice(index, 2, ...merged);
    }
  }
};

const trackedContent = (
  nodes: readonly InlineNode[],
  state: WrapState,
): TrackedRunContent[] | undefined => {
  const out: TrackedRunContent[] = [];
  for (const node of nodes) {
    // `w:ins` and `w:del` hold run-level content only (CT_RunTrackChange):
    // anything else cannot go inside one, which is the format's rule.
    if (!isParagraphContent(node) || !isTrackedChild(node)) {
      state.refusal = DOCUMENT_OP_REFUSAL_REASONS.NO_REVISION_RECORD;
      return undefined;
    }
    // A point comment reference already inside a tracked change stays there,
    // but a new tracked change takes one in only when it owns the comment
    // ({@link takesReference}), as a bare comment anchor is refused.
    if (node.type === "commentReference" && !takesReference(node, state)) {
      state.refusal = DOCUMENT_OP_REFUSAL_REASONS.DEPENDENT_RECORDS;
      return undefined;
    }
    out.push(node);
  }
  return out;
};

/** Links are inside revision records in the model. Split the link at its
 * standing endpoints and record the joins that put the pieces back together. */
const splitLinkAtKeptBoundaries = (
  entry: Entry,
  kept: ReadonlySet<InlineNode>,
): Entry[] | undefined => {
  const { node } = entry;
  if (
    node.type !== "hyperlink" ||
    !node.children.some((child) => kept.has(child))
  )
    return undefined;
  const pieces: { covered: boolean; children: typeof node.children }[] = [];
  for (const child of node.children) {
    const covered = !kept.has(child);
    const last = pieces.at(-1);
    if (last?.covered === covered) last.children.push(child);
    else pieces.push({ covered, children: [child] });
  }
  return pieces.map(({ covered, children }, index): Entry => {
    const first = index === 0;
    const last = index === pieces.length - 1;
    const piece: Entry = {
      node: Object.assign({}, node, { children }),
      covered,
      joinBefore: first ? (entry.joinBefore ?? 0) : 1,
      joinAfter: last ? (entry.joinAfter ?? 0) : 1,
      joinOnRemoval: !first && !last ? 1 : 0,
    };
    if (first && entry.first === true) piece.first = true;
    return piece;
  });
};

/** Group the covered entries of a list into wrappers; `undefined` once refused. */
const groupCovered = (
  entries: readonly Entry[],
  state: WrapState,
): InlineNode[] | undefined => {
  const out: InlineNode[] = [];
  const wrapperAt: number[] = [];
  let stretch: Entry[] = [];
  const flush = (): boolean => {
    if (stretch.length === 0) return true;
    let content = trackedContent(
      stretch.map(({ node }) => node),
      state,
    );
    if (content === undefined) return false;
    if (state.kind === WRAP_KINDS.INSERTION) {
      const adjusted = addCopyOriginAncestorsInNodes(
        content,
        state.copiedBoundaries,
      );
      // Any nesting is carried; only malformed ancestry is not.
      if (adjusted === undefined) {
        state.refusal = DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH;
        return false;
      }
      const adjustedContent: TrackedRunContent[] = [];
      for (const node of adjusted) {
        if (!isTrackedRunContent(node)) {
          state.refusal = DOCUMENT_OP_REFUSAL_REASONS.NO_REVISION_RECORD;
          return false;
        }
        adjustedContent.push(node);
      }
      content = adjustedContent;
    }
    const info = stampInfo(state.stamp);
    const wrapper: InlineNode =
      state.kind === WRAP_KINDS.INSERTION
        ? { type: "insertion", info, content }
        : { type: "deletion", info, content };
    const standingSeams = {
      before: stretch.at(0)?.joinBefore ?? 0,
      after: stretch.at(-1)?.joinAfter ?? 0,
    };
    if (
      state.commentAnchorsStand &&
      state.resolutionJoin === undefined &&
      (standingSeams.before > 0 || standingSeams.after > 0) &&
      isTrackedWrapper(wrapper)
    )
      // Pieces of a hyperlink cut around standing anchors join back there.
      wrapper.resolutionJoins = { ...standingSeams, remove: 0 };
    if (state.resolutionJoin !== undefined && isTrackedWrapper(wrapper)) {
      const opening = stretch.at(0);
      wrapper.resolutionJoins = {
        before: Math.max(
          opening?.joinBefore ?? 0,
          opening?.first === true ? state.startJoin : 0,
        ),
        after: stretch.at(-1)?.joinAfter ?? 0,
        remove:
          opening?.joinOnRemoval ??
          Math.max(0, state.resolutionJoin - state.depth),
      };
      if (state.acceptance !== undefined)
        wrapper.resolutionJoins.acceptance = state.acceptance;
      const retainedAfter = stretch.at(-1)?.retainedAfter;
      if (retainedAfter !== undefined)
        wrapper.resolutionJoins.retainedAfter = retainedAfter;
    }
    state.created.add(wrapper);
    state.recorded = true;
    wrapperAt.push(out.length);
    out.push(wrapper);
    stretch = [];
    return true;
  };
  for (const entry of entries) {
    const { node, covered } = entry;
    if (
      covered &&
      state.commentAnchorsStand &&
      state.kind === WRAP_KINDS.DELETION &&
      node.type === "hyperlink" &&
      holdsStandingAnchor(node, state)
    ) {
      const { pieces, seams } = splitAtStandingAnchors(node, state);
      for (const [index, piece] of pieces.entries()) {
        if (piece.standing) {
          if (!flush()) return undefined;
          out.push(piece.node);
          continue;
        }
        stretch.push({
          node: piece.node,
          covered: true,
          joinBefore: index === 0 ? 0 : (seams[index - 1] ?? 0),
          joinAfter: seams[index] ?? 0,
        });
      }
      continue;
    }
    if (covered && state.keptBoundaries !== undefined) {
      const split = splitLinkAtKeptBoundaries(entry, state.keptBoundaries);
      if (split !== undefined) {
        if (!flush()) return undefined;
        const wrapped = groupCovered(split, state);
        if (wrapped === undefined) return undefined;
        out.push(...wrapped);
        continue;
      }
    }
    const action = covered ? coveredAction(node, state) : "skip";
    if (typeof action === "object") {
      state.refusal = action.refuse;
      return undefined;
    }
    switch (action) {
      case "skip":
        if (!flush()) return undefined;
        out.push(node);
        break;
      case "descend": {
        if (!flush()) return undefined;
        const children = childNodes(node) ?? [];
        state.depth += 1;
        const wrapped = groupCovered(
          children.map((child) => ({ node: child, covered: true })),
          state,
        );
        state.depth -= 1;
        if (wrapped === undefined) return undefined;
        out.push(rebuildNode(node, wrapped));
        break;
      }
      case "wrap":
        stretch.push(entry);
        break;
      default: {
        const unreachable: never = action;
        return unreachable;
      }
    }
  }
  if (!flush()) return undefined;
  if (state.adjacentRecords === "merge")
    for (const index of wrapperAt.toReversed())
      mergeWithStampedNeighbour(out, index, state);
  return out;
};

const wrapList = (
  nodes: readonly InlineNode[],
  cursor: Cursor,
  state: WrapState,
): InlineNode[] | undefined => {
  const retainSameStampCopyOwner = (
    node: InlineNode,
  ): InlineNode | undefined => {
    if (
      state.kind !== WRAP_KINDS.INSERTION ||
      !isTrackedWrapper(node) ||
      !isAddedRevision(node) ||
      !carriesStamp(node.info, state.stamp)
    )
      return node;
    const copied = addCopyOriginToExistingAncestor(
      node.content,
      state.copiedBoundaries,
    );
    // Any nesting is carried; only malformed ancestry is not.
    if (copied === undefined) {
      state.refusal = DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH;
      return undefined;
    }
    const same =
      copied.length === node.content.length &&
      copied.every((child, index) => child === node.content[index]);
    if (same) return node;
    state.recorded = true;
    return rebuildNode(node, copied);
  };
  const firstCovered = (covered: boolean): { first?: true } => {
    if (!covered || state.started) return {};
    state.started = true;
    return { first: true };
  };
  const entries: Entry[] = [];
  for (const node of nodes) {
    const start: Cursor = { ...cursor };
    const measured = partitionNode(node, state.gaps, cursor);
    if (measured.min === measured.max) {
      const retained = retainSameStampCopyOwner(node);
      if (retained === undefined) return undefined;
      entries.push({
        node: retained,
        covered: measured.min === 1,
        ...firstCovered(measured.min === 1),
      });
      continue;
    }
    const action = spanningAction(node, state.kind, state.stamp);
    switch (action) {
      case "refuse":
        state.refusal = DOCUMENT_OP_REFUSAL_REASONS.INSIDE_TRACKED_DELETION;
        return undefined;
      case "keep": {
        const retained = retainSameStampCopyOwner(node);
        if (retained === undefined) return undefined;
        entries.push({ node: retained, covered: false });
        break;
      }
      case "descend": {
        const end: Cursor = { ...cursor };
        cursor.position = start.position;
        cursor.zeroWidthSeen = start.zeroWidthSeen;
        state.depth += 1;
        const children = wrapList(childNodes(node) ?? [], cursor, state);
        state.depth -= 1;
        if (children === undefined) return undefined;
        cursor.position = end.position;
        cursor.zeroWidthSeen = end.zeroWidthSeen;
        entries.push({ node: rebuildNode(node, children), covered: false });
        break;
      }
      case "cut":
        for (const [region, piece] of measured.pieces) {
          // An insertion does not nest inside another stamp's: that piece gives up its wrapper.
          const unwrap =
            region === 1 &&
            state.kind === WRAP_KINDS.INSERTION &&
            isTrackedWrapper(piece);
          const unwrapped = unwrap ? (childNodes(piece) ?? []) : [piece];
          const parts =
            unwrap && isAddedRevision(piece)
              ? acceptCopyOriginAncestor(unwrapped, state.copiedBoundaries)
              : unwrapped;
          for (const part of parts) {
            const localGap = (gap: Gap): Gap => ({
              offset: gap.offset - start.position,
              zeroWidthBefore:
                gap.offset === start.position
                  ? gap.zeroWidthBefore - start.zeroWidthSeen
                  : gap.zeroWidthBefore,
            });
            const afterChain = spanningRecords(
              [node],
              [localGap(state.gaps[1])],
              0,
              1,
            );
            const retainedAfter =
              region === 1 && state.kind === WRAP_KINDS.DELETION
                ? afterChain.flatMap((record, depth) => {
                    const source = identitySlots(record);
                    return source.length === 0
                      ? []
                      : [{ depth, source, target: source }];
                  })
                : [];
            entries.push({
              node: part,
              ...(retainedAfter.length === 0 ? {} : { retainedAfter }),
              covered: region === 1,
              ...firstCovered(region === 1),
              joinBefore:
                region === 1
                  ? spanningRecords([node], [localGap(state.gaps[0])], 0, 1)
                      .length
                  : 0,
              joinAfter:
                region === 1
                  ? spanningRecords([node], [localGap(state.gaps[1])], 0, 1)
                      .length
                  : 0,
            });
          }
        }
        break;
      default: {
        const unreachable: never = action;
        return unreachable;
      }
    }
  }
  return groupCovered(entries, state);
};

export type WrapOptions = {
  acceptance?: NonNullable<TrackedWrapper["resolutionJoins"]>["acceptance"];
  /** Whether each recorded span retains its own id beside a matching stamp. */
  adjacentRecords?: WrapState["adjacentRecords"];
  items: readonly ParagraphContent[];
  from: Gap;
  to: Gap;
  kind: WrapKind;
  stamp: RevisionStamp;
  /** Exact top-level cut depth restored when this wrapper content is removed. */
  resolutionJoin?: number;
  /**
   * How many levels of the record before the wrap's start its first content
   * continues beyond the records the wrap cuts there: those of a record
   * whose piece a pending deletion holds. Kept, the wrapper joins that deep
   * on its start side.
   */
  startJoin?: number;
  copiedBoundaries?: ReadonlySet<InlineNode>;
  /**
   * `"stand"`: a deletion of whole paragraphs leaves the bare comment range
   * anchors it meets standing outside it, instead of being refused. A
   * comment reference is content and is still refused.
   */
  commentAnchors?: "stand";
  /**
   * With `commentAnchors: "stand"`, the comments whose reference the
   * deletion takes in rather than leaves standing: point comments, whose
   * reference is their only anchor and goes with the content it marks.
   */
  takenReferences?: ReadonlySet<number>;
  /** A deletion that owns both endpoints can carry the native range markers. */
  deletesCommentAnchors?: ReadonlySet<number>;
  /** Boundaries of ranges whose other end is outside this deletion. */
  keptBoundaries?: ReadonlySet<InlineNode>;
};

export type WrapOutcome =
  | {
      kind: "wrapped";
      content: ParagraphContent[];
    }
  | { kind: "unchanged" }
  | { kind: "refused"; reason: DocumentOpRefusalReason };

/**
 * Wrap the leaves between two gaps in a tracked change carrying the stamp.
 * `unchanged` when there is nothing to record: every leaf is already
 * deleted, or an insertion sits inside a wrapper carrying the same stamp.
 */
export const wrapTracked = ({
  adjacentRecords = "merge",
  items,
  from,
  to,
  kind,
  stamp,
  resolutionJoin,
  startJoin = 0,
  acceptance,
  copiedBoundaries,
  commentAnchors,
  takenReferences = new Set(),
  deletesCommentAnchors,
  keptBoundaries,
}: WrapOptions): WrapOutcome => {
  const state: WrapState = {
    adjacentRecords,
    gaps: [from, to],
    resolutionJoin,
    startJoin,
    started: false,
    acceptance,
    depth: 0,
    kind,
    stamp,
    created: new Set(),
    copiedBoundaries: new Set(copiedBoundaries),
    recorded: false,
    refusal: undefined,
    commentAnchorsStand: commentAnchors === "stand",
    takenReferences,
    deletesCommentAnchors,
    keptBoundaries,
  };
  const content = wrapList(items, startCursor(), state);
  if (content === undefined) {
    return {
      kind: "refused",
      // Every step that gives up names why.
      reason: state.refusal ?? panic("A refused wrap names its reason."),
    };
  }
  if (!state.recorded) {
    return { kind: "unchanged" };
  }
  const out: ParagraphContent[] = [];
  for (const node of content) {
    // Run content outside a run has no place in the paragraph, nor in a
    // tracked change (CT_RunTrackChange holds runs, not their children).
    if (!isParagraphContent(node)) {
      return {
        kind: "refused",
        reason: DOCUMENT_OP_REFUSAL_REASONS.NO_REVISION_RECORD,
      };
    }
    out.push(node);
  }
  return {
    kind: "wrapped",
    content: out,
  };
};
