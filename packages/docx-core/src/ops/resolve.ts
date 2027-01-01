/**
 * `resolveRevision`: accepting or rejecting tracked changes, expanded to the
 * primitive operations that carry it out.
 *
 * The expansion follows the order an editor resolves a review in. First each
 * paragraph's inline changes (insertions, deletions and moves, nested ones
 * included, and run property changes) become one `replaceInline`, and its
 * property changes and kept marks one `setParagraphReview`. Then the marks
 * that go are removed, from the last paragraph to the first: each leaves the
 * next paragraph, which takes the content before it, so a chain of removed
 * marks ends in the paragraph after the last.
 */

import { panic, Result } from "better-result";

import {
  HELD_PARAGRAPH_JOINS,
  INSERTION_SEAM_POLICIES,
  isDeferredParagraphJoin,
  NO_READER_CAPTURES,
} from "../model/content";
import { MAX_REVISION_ID } from "../model/document";
import type {
  BlockContent,
  Deletion,
  Document,
  DocumentBody,
  KeptCutHolders,
  Paragraph,
  ParagraphContent,
  ParagraphMarkChange,
  ParagraphPropertyChange,
  Run,
  RunPropertyChange,
  SectionProperties,
  Table,
  TableRow,
  TrackedRunContent,
} from "../model/document";
import { getSingularRunPropertyChange } from "../model/runPropertyReview";
import { sectionBreaks } from "../model/sectionGroups";
import { hasIllegalXmlCharacters } from "../serialize/xmlEscape";
import type { OperationExecutionPurpose } from "./apply";
import {
  isOpaqueFollower,
  markBeforeTableResolves,
  paragraphBlockRunInTarget,
  paragraphMarkOutcome,
  paragraphTableRunInBoundary,
  sectionBreakTakenFirst,
  sectionEndpointRemoval,
  type TableRunInTarget,
} from "./blockDeletion";
import {
  blockListAt,
  blockListEndsInParagraph,
  endsItsContainer,
  isInTableCell,
  ownBlockListAnchor,
  type ParagraphLocation,
  sameBlockList,
  storyBody,
  storyParagraphs,
  survivingBlockListAnchor,
  updateBlockList,
  withBodyContent,
} from "./blocks";
import {
  markerDeletionsDecidedWith,
  newlyExhaustedCommentIds,
  retireThreads,
  TAKE_BACK,
} from "./comments";
import { planContiguousResolutionJoins } from "./contiguousResolutionJoins";
import {
  acceptCopyOriginAncestor,
  rejectCopyOriginAncestorsInNodes,
} from "./copyOriginAncestors";
import { customXmlReadThrough, settleCustomXmlMarkup } from "./customXmlMarkup";
import { keptDeletionBoundaryPaths } from "./deletionBoundaries";
import {
  combineEditEffects,
  combineEdits,
  type DocumentEdit,
  type DocumentEditEffects,
} from "./edits";
import { structurallyEqual } from "./equality";
import { canonicalDeferredGroups, deferredGroupKey } from "./identity";
import {
  IDENTITY_SPACES,
  identityKeysIn,
  idKey,
  reservedIdentityKeysIn,
  slotKey,
} from "./ids";
import { joinParagraphSeam } from "./inline";
import {
  changeAtEdge,
  holdsKeptCut,
  isBesideContent,
  isRevisionId,
  KEPT_CUT_EDGES,
  keptCutFrom,
  keptCutHeldBy,
  keptCutHolders,
  type KeptCutPiece,
  keptCutPiece,
  type KeptRunSides,
  markWasAdded,
  settledParagraphKeptCuts,
  settleKeptCuts,
  splitsRecord,
  withKeptCutBesideRemoved,
  withKeptCutHolderHandedOver,
  withKeptCutHoldersRecorded,
  withKeptCutHoldersRenamed,
  withKeptCutPieceConsumed,
  withKeptCutsRecorded,
} from "./keptCut";
import {
  assertFacingChange,
  handJoin,
  seamHandsOver,
  sideJoin,
  withJoinClosed,
  withJoinRetired,
  withJoins,
  withPlainSide,
} from "./keptJoins";
import {
  alikeDepth,
  asParagraphContent,
  childNodes,
  fieldHeldChangeIds,
  fieldResultOf,
  type InlineNode,
  isEmptyContainer,
  isParagraphContent,
  leafSpans,
  mergeAlike,
  mergeLists,
  nestedRecords,
  ownRunPropertyChanges,
  rebuildNode,
  sameOwnFields,
  textsIn,
  withFieldResult,
} from "./leaves";
import { itemBefore } from "./listItems";
import { replaceNoteParts } from "./noteLifecycle";
import {
  automaticNoteMarkRuns,
  liveNoteReferenceKeys,
  noteReferenceKey,
  noteReferenceKind,
  noteReferenceSpans,
  referencedNoteKeys,
} from "./noteMarks";
import {
  isRangeBoundary,
  paragraphHoldsContent,
  paragraphHoldsContentOnceAccepted,
} from "./offsets";
import { findStoryParagraph } from "./paragraphLocator";
import {
  leadingMarkIds,
  markWithEarlierRecords,
  selectMarkRecords,
  statesMarkRecordsAgain,
} from "./paragraphMarkRecords";
import {
  getParagraphPropertySnapshot,
  registerParagraphPropertySnapshot,
  registerStatedParagraphFormatting,
  transferParagraphPropertySnapshot,
} from "./paragraphPropertySnapshot";
import {
  blockFollower,
  isBlockBoundary,
  isBoundary,
  isKeptBoundaryCarrier,
  lastBlockPastBoundaries,
  noRelocatedBoundaries,
  pairedCommentRanges,
  paragraphRemains,
  type PlaceBesideEdgeChange,
  planParagraphBoundaryRemoval,
  type RelocatedBoundaries,
  removedContentBoundaries,
  standsInKeptCut,
  wellFormedRanges,
  withBoundariesAtEdge,
  withSeamBoundariesInside,
} from "./rangeBoundaries";
import { DOCUMENT_OP_REFUSAL_REASONS, DocumentOpRefusal } from "./refusal";
import type {
  JoinPlan,
  ParagraphMarkPlan,
  ResolutionReceiverEffect,
} from "./resolutionMarkPlan";
import {
  type ResolutionInlineOp,
  tryMaterializeResolution,
} from "./resolutionMaterialization";
import {
  keysInBoth,
  type ParagraphNames,
  paragraphsToResolve,
  revisionKey,
} from "./resolutionScope";
import { edgeChain, edgeChainPastRemoved } from "./resolvedEdges";
import {
  reachableRowIds,
  resolveTableRows,
  withBelongingTableGeometry,
} from "./resolveTableRows";
import {
  isAddedRevision,
  isRemovedRevisionNode,
  isTrackedWrapper,
  reviewFieldsOf,
  type TrackedWrapper,
  withMarkFormatting,
  withReviewFields,
} from "./review";
import { isOwnRecord, type RevisionOwner } from "./revisionOwner";
import { preservedAttributesEqual, runsMergeable } from "./runMerge";
import { sectionReferenceCarry } from "./sectionReferenceCarry";
import { resolveSectionChange, sectionResolutionPatch } from "./sectionReview";
import { identitySlots, withInlineIdentity } from "./slots";
import { findStoryBody } from "./stories";
import { storyLifecycleTouched } from "./storyLifecycle";
import { settledNativeMoveRangeEdits } from "./tableNativeMoves";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type NoteStory,
  OP_STORIES,
  type OpStory,
  type ParagraphReviewFields,
  type ResolveRevisionOp,
  REVISION_DECISIONS,
  type RevisionAbsorption,
  type RevisionDecision,
  SECTION_BOUNDARY_POLICIES,
  type SetContainerBlocksOp,
  type SetParagraphReviewOp,
} from "./types";

/** Applies operations atomically; `applyDocumentOps`, passed in to keep the modules acyclic. */
export type ApplyOps = (
  document: Document,
  ops: readonly DocumentOp[],
  intent?: "retract",
) => Result<DocumentEdit, DocumentOpRefusal>;

const refusal = (
  op: ResolveRevisionOp,
  reason: DocumentOpRefusal["reason"],
  message: string,
) => new DocumentOpRefusal({ message, reason, opType: op.type });

/** Markup that serializes before the first row or cell, outside the paragraph. */
const startsWithPositionedMarkup = (carrier: Table | TableRow): boolean => {
  const starts = ({ index }: { index: number }) => index === 0;
  return (
    (carrier.bookmarks?.some(starts) ?? false) ||
    (carrier.preserved?.children?.some(starts) ?? false) ||
    (carrier.type === "tableRow" &&
      (carrier.moveRangeMarkers?.some(starts) ?? false))
  );
};

const runParagraphIntoTable = (
  paragraph: Paragraph,
  target: TableRunInTarget,
): Table => {
  let replacement: Paragraph | Table = {
    ...target.receiver,
    content: joinParagraphSeam(paragraph.content, target.receiver.content),
  };
  for (const table of target.tables.toReversed()) {
    const row = table.rows.at(0);
    const cell = row?.cells.at(0);
    if (!row || !cell) panic("A validated table receiver retains its path.");
    replacement = {
      ...table,
      rows: [
        {
          ...row,
          cells: [
            { ...cell, content: [replacement, ...cell.content.slice(1)] },
            ...row.cells.slice(1),
          ],
        },
        ...table.rows.slice(1),
      ],
    };
  }
  if (replacement.type !== "table")
    panic("A table receiver has a nonempty table path.");
  return replacement;
};

/** A rejected deletion keeps its receiver. Other pending structures block it. */
const authoredTableReceiverIsPending = ({
  table,
  decision,
  selected,
}: {
  table: Table;
  decision: RevisionDecision;
  selected: ReadonlySet<number>;
}): boolean => {
  const deletionStays = (id: number) =>
    decision === REVISION_DECISIONS.REJECT && selected.has(id);
  let current = table;
  for (;;) {
    const row = current.rows.at(0);
    const rowChange = row?.structuralChange;
    if (
      rowChange?.type === "tableRowInsertion" ||
      (rowChange?.type === "tableRowDeletion" &&
        !deletionStays(rowChange.info.id))
    )
      return true;
    const cell = row?.cells.at(0);
    const cellChange = cell?.structuralChange;
    if (
      cellChange?.type === "tableCellInsertion" ||
      cellChange?.type === "tableCellMerge" ||
      (cellChange?.type === "tableCellDeletion" &&
        !deletionStays(cellChange.info.id))
    )
      return true;
    const first = cell?.content.at(0);
    if (first?.type !== "table") return false;
    current = first;
  }
};

const NO_COMMENT_RANGES: ReadonlySet<number> = new Set();
const NO_BOUNDARY_PATHS: ReadonlySet<string> = new Set();

/** Whether a decision removes the content of a tracked change of this kind. */
const removesContent = (
  node: InlineNode,
  decision: RevisionDecision,
): boolean =>
  decision === REVISION_DECISIONS.ACCEPT
    ? !isAddedRevision(node)
    : isAddedRevision(node);

type NoteReference = {
  kind: "footnote" | "endnote";
  id: number;
  added: boolean;
};

type RemovedNoteReferencesOptions = {
  paragraphs: readonly ParagraphLocation[];
  decision: RevisionDecision;
  ids: ReadonlySet<number>;
};

/** A note whose reference's deletion a rejection restores, and who deleted it when. */
type RestoredNoteReference = {
  story: NoteStory;
  owner: RevisionOwner;
  date: string | undefined;
};

type NoteReferenceDecisions = {
  /** Note bodies whose selected reference revision is removed by this decision. */
  removed: NoteReference[];
  /**
   * Notes whose every reference in the story is pending deletion and whose
   * deletion this rejection selects: deleting a reference while tracking
   * changes deletes its note's text too, so the reference coming back brings
   * that text back.
   */
  restored: Map<string, RestoredNoteReference>;
};

/** What the decision does to the notes the story refers to, in one scan. */
const noteReferenceDecisions = ({
  paragraphs,
  decision,
  ids,
}: RemovedNoteReferencesOptions): NoteReferenceDecisions => {
  const references = new Map<string, NoteReference>();
  const restored = new Map<string, RestoredNoteReference>();
  const live = new Set<string>();
  for (const { paragraph } of paragraphs) {
    for (const { node, ancestors } of noteReferenceSpans(paragraph.content)) {
      const kind = noteReferenceKind(node);
      const key = noteReferenceKey(kind, node.id);
      const deletion = ancestors.find(
        (ancestor) => ancestor.type === "deletion",
      );
      if (deletion === undefined) live.add(key);
      else if (
        decision === REVISION_DECISIONS.REJECT &&
        isTrackedWrapper(deletion) &&
        ids.has(deletion.info.id)
      )
        restored.set(key, {
          story: { kind, id: node.id },
          owner: {
            author: deletion.info.author,
            ...(deletion.info.suggestionId === undefined
              ? {}
              : { suggestionId: deletion.info.suggestionId }),
          },
          date: deletion.info.date,
        });
      const revision = ancestors.find(
        (ancestor) =>
          isTrackedWrapper(ancestor) &&
          ids.has(ancestor.info.id) &&
          removesContent(ancestor, decision),
      );
      if (revision === undefined || !isTrackedWrapper(revision)) continue;
      references.set(key, {
        kind,
        id: node.id,
        added: isAddedRevision(revision),
      });
    }
  }
  for (const key of live) restored.delete(key);
  return { removed: [...references.values()], restored };
};

/**
 * The revisions that deleted a note along with its reference: its text and
 * its paragraph marks, deleted by the reference deletion's owner at its
 * date. A deletion in the note made some other time is a change of its own,
 * which resolving the reference leaves alone.
 */
const noteDeletionRevisionIds = (
  body: DocumentBody,
  { owner, date }: RestoredNoteReference,
): number[] => {
  const ids = new Set<number>();
  const visit = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (
        node.type === "deletion" &&
        isTrackedWrapper(node) &&
        isOwnRecord(node.info, owner) &&
        node.info.date === date
      )
        ids.add(node.info.id);
      visit(childNodes(node) ?? []);
    }
  };
  for (const { paragraph } of storyParagraphs(body)) {
    const mark = paragraph.pPrMark;
    if (
      mark?.kind === "del" &&
      isOwnRecord(mark.info, owner) &&
      mark.info.date === date
    )
      ids.add(mark.info.id);
    visit(paragraph.content);
  }
  return [...ids];
};

/** Check every removed reference against the same post-resolution document. */
const orphanedNoteReferences = (
  document: Document,
  removed: readonly NoteReference[],
) => {
  if (removed.length === 0) return [];
  const surviving = referencedNoteKeys(document);
  return removed.filter(
    ({ kind, id }) =>
      // A NaN id cannot match any numeric reference, including another NaN.
      Number.isNaN(id) || !surviving.has(noteReferenceKey(kind, id)),
  );
};

/**
 * The paragraph a rejected mark that keeps the first paragraph leaves: the
 * first paragraph's identity, and everything the mark that stays carries,
 * which is the next paragraph's. Where that mark is the first paragraph's
 * former one, the first paragraph comes back as it was once the reviews
 * pending on it resolve; where it is another break the same edit inserted,
 * that break says itself which paragraph its rejection keeps.
 */
const joinedKeepingFirst = (
  paragraph: Paragraph,
  next: Paragraph,
  content: Paragraph["content"],
): Paragraph => {
  const {
    paraId: _paraId,
    textId: _textId,
    preservedAttributes: _preservedAttributes,
    renderedPageBreakBefore: _renderedPageBreakBefore,
    sectionProperties: _sectionProperties,
    ...marked
  } = next;
  // The section break is the one the staying mark ends.
  const { sectionProperties } = next;
  return {
    ...marked,
    content,
    ...(paragraph.paraId === undefined ? {} : { paraId: paragraph.paraId }),
    ...(paragraph.textId === undefined ? {} : { textId: paragraph.textId }),
    ...(paragraph.reviewCarrier === undefined
      ? {}
      : { reviewCarrier: paragraph.reviewCarrier }),
    ...(paragraph.preservedAttributes === undefined
      ? {}
      : { preservedAttributes: paragraph.preservedAttributes }),
    ...(paragraph.renderedPageBreakBefore === undefined
      ? {}
      : { renderedPageBreakBefore: paragraph.renderedPageBreakBefore }),
    ...(sectionProperties === undefined ? {} : { sectionProperties }),
  };
};

/**
 * When the split whose cut a mark's `resolutionJoin` records was made: an
 * added mark's own date, or the copied split's it records beside a copied
 * removal, and for a deleted mark, which holds the cut of the inserted break
 * it deletes, that split's date, not the deletion's.
 */
const splitDateOf = (mark: ParagraphMarkChange): string | undefined =>
  markWasAdded(mark.kind) ? (mark.splitDate ?? mark.info.date) : mark.splitDate;

type PropertyChange = RunPropertyChange | ParagraphPropertyChange;

/**
 * The property changes left once some are removed, and the formatting to
 * restore when the last ones go.
 *
 * Each change records the formatting before it, so a change removed before
 * one that is kept hands its record to that one, which then says what the
 * formatting was before both. Removed changes at the end restore what the
 * first of them recorded.
 */
type RemovedPropertyChanges<Change extends PropertyChange> =
  | { kind: "unchanged" }
  | { kind: "keepLive"; remaining: Change[] }
  | {
      kind: "restore";
      remaining: Change[];
      previous: Change["previousFormatting"] | undefined;
    };

const removePropertyChanges = <Change extends PropertyChange>(
  changes: readonly Change[],
  remove: (change: Change) => boolean,
): RemovedPropertyChanges<Change> => {
  const remaining: Change[] = [];
  let removedPrevious: Change["previousFormatting"] | undefined = undefined;
  let removedAny = false;
  let removing = false;
  const removedRunChanges: RunPropertyChange[] = [];
  for (const change of changes) {
    if (remove(change)) {
      if (!removing) {
        removedPrevious = change.previousFormatting;
        removing = true;
      }
      if (change.type === "runPropertyChange") removedRunChanges.push(change);
      removedAny = true;
      continue;
    }
    if (!removing) {
      remaining.push(change);
      continue;
    }
    const rebased: Change = { ...change };
    delete rebased.previousFormatting;
    if (removedPrevious !== undefined) {
      Object.assign(rebased, { previousFormatting: removedPrevious });
    }
    if (rebased.type === "runPropertyChange" && removedRunChanges.length > 0) {
      // A later suggestion inherits the cuts of a rejected earlier one,
      // so rejecting it can still restore the original run topology.
      if (
        rebased.boundaryJoins === undefined ||
        removedRunChanges.some((removed) => removed.boundaryJoins === undefined)
      ) {
        delete rebased.boundaryJoins;
      } else {
        rebased.boundaryJoins = [
          ...new Set([
            ...rebased.boundaryJoins,
            ...removedRunChanges.flatMap(
              (removed) => removed.boundaryJoins ?? [],
            ),
          ]),
        ];
      }
    }
    removedRunChanges.length = 0;
    remaining.push(rebased);
    removedPrevious = undefined;
    removing = false;
  }
  if (!removedAny) return { kind: "unchanged" };
  if (!removing) return { kind: "keepLive", remaining };
  return { kind: "restore", remaining, previous: removedPrevious };
};

/** Records resolution emptied, as distinct from ones that held nothing before it. */
type Emptied = {
  has: (node: InlineNode) => boolean;
  /** Emptied records that fold into nothing across that edge. */
  closed?: Record<SourceOwnerSide, Pick<WeakSet<InlineNode>, "has" | "add">>;
};

const NOTHING_EMPTIED: Emptied = { has: () => false };

type Resolution = {
  ids: ReadonlySet<number> & { add: (id: number) => void };
  decision: RevisionDecision;
  /** The containers this resolution has emptied so far. */
  emptied: WeakSet<InlineNode>;
  /** Emptied containers that fold into nothing across that edge. */
  closedEmptied: Record<SourceOwnerSide, WeakSet<InlineNode>>;
  /** Actual payload edges accepted after source identities were restored. */
  acceptedClosed: Record<"first" | "last", WeakSet<InlineNode>>;
  /** Unconsumed source-cut edges on the actual rebuilt container. */
  cutEdges: WeakMap<InlineNode, CutEdges>;
  /** Removal cuts supplied entirely by a deferred seam from a different edit. */
  deferredOnlyRemovals: WeakSet<NonNullable<TrackedWrapper["resolutionJoins"]>>;
  /** Comment ranges with a start and an end in the paragraphs resolved. */
  pairedComments: ReadonlySet<number>;
  /** Source occurrences retained by the current paragraph's accepted deletions. */
  keptDeletionPaths: ReadonlySet<string>;
  /** Boundaries this resolution kept from removed content. */
  relocated: RelocatedBoundaries;
  /**
   * Identity handoffs whose retained piece was not beside the removed prefix:
   * a replacement's new content, or a paragraph break it inserted, stands
   * between them. They reach that piece later in the same story.
   */
  outstanding: RetainedIdentity[];
  /**
   * Ids seam joins retired across this resolution's paragraphs, each with
   * the id of the piece it merged into.
   */
  rejoined: Map<number, number>;
};

const createResolution = (
  ids: Set<number>,
  decision: RevisionDecision,
): Resolution => ({
  ids,
  decision,
  emptied: new WeakSet(),
  closedEmptied: { before: new WeakSet(), after: new WeakSet() },
  acceptedClosed: { first: new WeakSet(), last: new WeakSet() },
  cutEdges: new WeakMap(),
  deferredOnlyRemovals: new WeakSet(),
  pairedComments: NO_COMMENT_RANGES,
  keptDeletionPaths: NO_BOUNDARY_PATHS,
  relocated: noRelocatedBoundaries(),
  outstanding: [],
  rejoined: new Map(),
});

const resolveRun = (run: Run, { ids, decision }: Resolution): Run => {
  const changes = run.propertyChanges ?? [];
  const selected = (change: (typeof changes)[number]): boolean =>
    ids.has(change.info.id);
  if (!changes.some(selected)) {
    return run;
  }
  const next: Run = { ...run };
  let remaining = changes.filter((change) => !selected(change));
  if (decision === REVISION_DECISIONS.REJECT) {
    const removed = removePropertyChanges(changes, selected);
    if (removed.kind !== "unchanged") {
      remaining = removed.remaining;
    }
    if (removed.kind === "restore") {
      if (removed.previous === undefined) {
        delete next.formatting;
      } else {
        next.formatting = removed.previous;
      }
    }
  }
  if (remaining.length > 0) {
    next.propertyChanges = remaining;
  } else {
    delete next.propertyChanges;
  }
  return next;
};

/**
 * The range boundaries `nodes` hold at any depth. They are positions, not
 * content, so they outlast the content a resolution removes around them.
 */
const heldRangeBoundaries = (nodes: readonly InlineNode[]): InlineNode[] =>
  nodes.flatMap((node) =>
    isParagraphContent(node) && isRangeBoundary(node)
      ? [node]
      : heldRangeBoundaries(nestedRecords(node) ?? []),
  );

/**
 * A field's result with the records it holds resolved: the run property
 * changes on its runs, and the tracked changes `w:fldSimple` holds around
 * them ({@link fieldHeldChangeIds}). The result is the field's one unit, so
 * a resolved change keeps or drops its content where it stood and no seam
 * outside the field moves; a dropped change leaves the range boundaries it
 * held where they stood. A container that resolving empties goes, as
 * resolution leaves no emptied record.
 */
const resolveFieldResult = (
  nodes: readonly InlineNode[],
  resolution: Resolution,
  held: ReadonlySet<number>,
): readonly InlineNode[] => {
  let changed = false;
  const out: InlineNode[] = [];
  for (const node of nodes) {
    if (
      isTrackedWrapper(node) &&
      held.has(node.info.id) &&
      resolution.ids.has(node.info.id)
    ) {
      changed = true;
      out.push(
        ...resolveFieldResult(
          removesContent(node, resolution.decision)
            ? heldRangeBoundaries(node.content)
            : node.content,
          resolution,
          held,
        ),
      );
      continue;
    }
    let next: InlineNode = node;
    const children = node.type === "run" ? undefined : childNodes(node);
    if (node.type === "run") next = resolveRun(node, resolution);
    else if (node.type === "simpleField" || node.type === "complexField")
      next = resolveFieldRuns(node, resolution);
    else if (children !== undefined) {
      const inner = resolveFieldResult(children, resolution, held);
      if (inner !== children) {
        changed = true;
        if (inner.length === 0 && children.length > 0) continue;
        next = rebuildNode(node, inner);
      }
    }
    if (next !== node) changed = true;
    out.push(next);
  }
  return changed ? out : nodes;
};

/**
 * A field with the records of its result resolved: the run property changes
 * a run property patch over the field records there, and the tracked changes
 * a `w:fldSimple` holds.
 */
const resolveFieldRuns = (
  field: Extract<InlineNode, { type: "simpleField" | "complexField" }>,
  resolution: Resolution,
): InlineNode => {
  const result = fieldResultOf(field) ?? [];
  const next = resolveFieldResult(
    result,
    resolution,
    new Set(fieldHeldChangeIds(field)),
  );
  if (field.type === "simpleField")
    return next === result ? field : withFieldResult(field, next);
  // The instruction runs of a `w:fldChar` field carry their own `w:rPrChange`.
  const code = field.fieldCode.map((run) => resolveRun(run, resolution));
  const codeChanged = code.some((run, index) => run !== field.fieldCode[index]);
  if (next === result && !codeChanged) return field;
  return withFieldResult(
    codeChanged ? { ...field, fieldCode: code } : field,
    next,
  );
};

/**
 * Whether `empty` is a piece of `other` that resolution left with nothing: a
 * container of the same kind and fields that the resolution emptied, where
 * the other holds something or was emptied too (two emptied pieces are one
 * piece, whichever emptied first). A container that held nothing before (an
 * empty content control or hyperlink) is markup of its own and is never merged.
 */
type EmptyPieceOptions = {
  empty: InlineNode;
  other: InlineNode;
  emptied: Emptied;
};
const emptyPieceOf = ({
  empty,
  other,
  emptied,
}: EmptyPieceOptions): boolean => {
  const emptyChildren = childNodes(empty);
  const otherChildren = childNodes(other);
  return (
    empty.type !== "run" &&
    emptyChildren !== undefined &&
    otherChildren !== undefined &&
    emptyChildren.length === 0 &&
    (otherChildren.length > 0 || emptied.has(other)) &&
    emptied.has(empty) &&
    sameOwnFields(empty, other)
  );
};

const closedAtSeam = ({
  left,
  right,
  closed,
}: {
  left: InlineNode;
  right: InlineNode;
  closed: Emptied["closed"];
}): boolean =>
  closed?.after.has(left) === true || closed?.before.has(right) === true;

/** Keep the outside edges when a fold replaces the records that held them. */
const withClosedOuterEdges = ({
  left,
  right,
  merged,
  closed,
}: {
  left: InlineNode;
  right: InlineNode;
  merged: InlineNode;
  closed: Emptied["closed"];
}): InlineNode => {
  if (closed?.before.has(left)) closed.before.add(merged);
  if (closed?.after.has(right)) closed.after.add(merged);
  return merged;
};

/**
 * An emptied piece folded into its neighbour, which keeps the first one's ids;
 * `undefined` when neither is one. When both are, the first stays as it is,
 * still emptied.
 */
const foldedPiece = (
  left: InlineNode,
  right: InlineNode,
  emptied: Emptied,
): InlineNode | undefined => {
  // An edge closed on either side of where they meet keeps both apart.
  const { closed } = emptied;
  if (closedAtSeam({ left, right, closed })) return undefined;
  if (emptyPieceOf({ empty: right, other: left, emptied }))
    return withClosedOuterEdges({ left, right, merged: left, closed });
  if (emptyPieceOf({ empty: left, other: right, emptied }))
    return withClosedOuterEdges({
      left,
      right,
      merged: rebuildNode(left, childNodes(right) ?? []),
      closed,
    });
  return undefined;
};

/**
 * Two records meeting beside a container resolution emptied, with no change
 * resolved between them: the emptied piece folds into its neighbour, down the
 * chain of alike containers at their facing edges when it sits inside one.
 * Nothing else merges there.
 */
const foldAtSeam = (
  left: InlineNode,
  right: InlineNode,
  emptied: Emptied,
): InlineNode[] => {
  const { closed } = emptied;
  if (closedAtSeam({ left, right, closed })) return [left, right];
  const folded = foldedPiece(left, right, emptied);
  if (folded !== undefined) return [folded];
  const leftChildren = childNodes(left);
  const rightChildren = childNodes(right);
  const last = leftChildren?.at(-1);
  const first = rightChildren?.at(0);
  if (
    left.type === "run" ||
    leftChildren === undefined ||
    rightChildren === undefined ||
    last === undefined ||
    first === undefined ||
    !sameOwnFields(left, right)
  ) {
    return [left, right];
  }
  const inner = foldAtSeam(last, first, emptied);
  if (inner.length !== 1) return [left, right];
  return [
    withClosedOuterEdges({
      left,
      right,
      merged: rebuildNode(left, [
        ...leftChildren.slice(0, -1),
        ...inner,
        ...rightChildren.slice(1),
      ]),
      closed,
    }),
  ];
};

/** A pending formatting review retains a recorded seam until it can be joined. */
type DeferredRunReviewSeamOptions = {
  left: InlineNode;
  right: InlineNode;
  depth: number;
};
const deferRunReviewSeam = ({
  left,
  right,
  depth,
}: DeferredRunReviewSeamOptions): InlineNode[] => {
  if (depth === 0) return [left, right];
  if (left.type !== "run" || right.type !== "run") {
    const leftChildren = childNodes(left);
    const rightChildren = childNodes(right);
    const last = leftChildren?.at(-1);
    const first = rightChildren?.at(0);
    if (
      leftChildren === undefined ||
      rightChildren === undefined ||
      last === undefined ||
      first === undefined ||
      !sameOwnFields(left, right)
    )
      return [left, right];
    const deferred = deferRunReviewSeam({
      left: last,
      right: first,
      depth: depth - 1,
    });
    const deferredLeft =
      deferred.at(0) ?? panic("A deferred seam retains its left node.");
    const deferredRight =
      deferred.at(1) ?? panic("A deferred seam retains its right node.");
    return [
      deferredLeft === last
        ? left
        : rebuildNode(left, [...leftChildren.slice(0, -1), deferredLeft]),
      deferredRight === first
        ? right
        : rebuildNode(right, [deferredRight, ...rightChildren.slice(1)]),
    ];
  }
  if (sameOwnFields(left, right)) return [left, right];
  const retain = (run: Run, side: "before" | "after"): Run => {
    const change = getSingularRunPropertyChange(run.propertyChanges);
    if (
      change === undefined ||
      change.boundaryJoins === undefined ||
      change.boundaryJoins.includes(side)
    )
      return run;
    return {
      ...run,
      propertyChanges: [
        { ...change, boundaryJoins: [...change.boundaryJoins, side] },
      ],
    };
  };
  return [retain(left, "after"), retain(right, "before")];
};

// Accepted content and the surrounding records use the same seam rule.
// Attribute order is immaterial here. Exact joins still compare it so that
// undo restores each record with the order it had.
const alikeAtReviewSeam = (left: InlineNode, right: InlineNode): boolean =>
  alikeDepth(left, right) > 0 ||
  (left.type === "run" &&
    right.type === "run" &&
    left.preservedAttributes !== undefined &&
    right.preservedAttributes !== undefined &&
    left.preservedAttributes !== right.preservedAttributes &&
    preservedAttributesEqual(
      left.preservedAttributes,
      right.preservedAttributes,
    ) &&
    sameOwnFields(left, {
      ...right,
      preservedAttributes: left.preservedAttributes,
    }));

/**
 * Two records meeting where a change was resolved, merged as far as they are
 * alike. A piece of a cut container that resolution emptied (one `emptied`
 * holds) goes into the piece it was cut from, which keeps the first one's ids.
 * Two alike containers merged meet inside too, and that seam is merged the
 * same way, emptied pieces included, so a merge leaves no seam it would merge
 * again.
 */
export const mergeAtSeam = (
  left: InlineNode,
  right: InlineNode,
  emptied: Emptied = NOTHING_EMPTIED,
): InlineNode[] => {
  if (alikeAtReviewSeam(left, right)) {
    const leftChildren = childNodes(left);
    const rightChildren = childNodes(right);
    return leftChildren === undefined || rightChildren === undefined
      ? mergeAlike([left], [right])
      : [
          withClosedOuterEdges({
            left,
            right,
            merged: rebuildNode(
              left,
              mergedAtSeam(leftChildren, rightChildren, emptied),
            ),
            closed: emptied.closed,
          }),
        ];
  }
  const folded = foldedPiece(left, right, emptied);
  return folded === undefined
    ? deferRunReviewSeam({ left, right, depth: Number.POSITIVE_INFINITY })
    : [folded];
};

/**
 * How deep accepted editor text joins the piece of a record its own join
 * names: through the containers its join reaches as far as they are alike,
 * then the runs meeting inside them where they merge as plain runs, as the
 * direct edit joins its typed run.
 */
const payloadJoinDepth = (
  left: InlineNode,
  right: InlineNode,
  depth: number,
): number => {
  let leftEdge: InlineNode | undefined = left;
  let rightEdge: InlineNode | undefined = right;
  let level = 0;
  while (
    level < depth &&
    leftEdge !== undefined &&
    rightEdge !== undefined &&
    leftEdge.type !== "run" &&
    rightEdge.type !== "run" &&
    sameOwnFields(leftEdge, rightEdge)
  ) {
    leftEdge = childNodes(leftEdge)?.at(-1);
    rightEdge = childNodes(rightEdge)?.at(0);
    // An authored empty container can sit next to the piece the text joined.
    // Its matching fields do not make it a continuation of that piece.
    if (leftEdge === undefined || rightEdge === undefined) break;
    level += 1;
  }
  return leftEdge?.type === "run" &&
    rightEdge?.type === "run" &&
    runsMergeable(leftEdge, rightEdge)
    ? level + alikeDepth(leftEdge, rightEdge)
    : level;
};

/** Two lists end to end, merged at the seam as {@link mergeAtSeam} merges. */
const mergedAtSeam = (
  left: readonly InlineNode[],
  right: readonly InlineNode[],
  emptied: Emptied,
): InlineNode[] => {
  const last = left.at(-1);
  const first = right.at(0);
  if (last === undefined || first === undefined) {
    return [...left, ...right];
  }
  return [
    ...left.slice(0, -1),
    ...mergeAtSeam(last, first, emptied),
    ...right.slice(1),
  ];
};

/** The ids of the tracked changes `node` itself records, its content aside. */
const ownRevisionIds = (node: InlineNode): number[] =>
  identitySlots(node).flatMap(({ space, id }) =>
    space === "revision" ? [id] : [],
  );

/**
 * Whether two listed changes meet at a seam that records no cut, down the
 * records alike there. Records merge only when they are the same change.
 * Every change of one request carries the same author and date, so those do
 * not show it: a recorded cut does, or one id on both sides. Without either
 * the two stay side by side, and each keeps its own decision.
 */
const meetSeparateChanges = (
  left: InlineNode | undefined,
  right: InlineNode | undefined,
): boolean =>
  left !== undefined &&
  right !== undefined &&
  alikeDepth(left, right) > 0 &&
  (!structurallyEqual(ownRevisionIds(left), ownRevisionIds(right)) ||
    meetSeparateChanges(childNodes(left)?.at(-1), childNodes(right)?.at(0)));

/**
 * The same at a seam whose cut a change made at `cutFrom` records: pieces of
 * a change it cut are older than it. Changes younger than the cut came to
 * stand there otherwise, as did changes of its own moment that both record
 * no join there.
 */
const meetYoungerChanges = (
  left: InlineNode | undefined,
  right: InlineNode | undefined,
  cutFrom: string,
): boolean => {
  if (
    left === undefined ||
    right === undefined ||
    alikeDepth(left, right) === 0
  )
    return false;
  if (
    isTrackedWrapper(left) &&
    isTrackedWrapper(right) &&
    left.info.id !== right.info.id
  ) {
    const made = left.info.date ?? "";
    if (made > cutFrom) return true;
    if (
      made === cutFrom &&
      left.resolutionJoins?.after === 0 &&
      right.resolutionJoins?.before === 0
    )
      return true;
  }
  return meetYoungerChanges(
    childNodes(left)?.at(-1),
    childNodes(right)?.at(0),
    cutFrom,
  );
};

/**
 * Two paragraphs' content where the added break between them goes and no cut
 * is recorded in it.
 */
const joinedAcrossAddedBreak = (
  left: readonly InlineNode[],
  right: readonly InlineNode[],
  emptied: Emptied,
): InlineNode[] =>
  meetSeparateChanges(left.at(-1), right.at(0))
    ? [...left, ...right]
    : mergedAtSeam(left, right, emptied);

type RetainedIdentity = NonNullable<
  NonNullable<Deletion["resolutionJoins"]>["retainedAfter"]
>[number];

const hasSlots = (
  node: InlineNode,
  expected: RetainedIdentity["target"],
): boolean => {
  const actual = identitySlots(node);
  return expected.every((target) =>
    actual.some((slot) => slot.space === target.space && slot.id === target.id),
  );
};

/** Only recorded slot references change; arbitrary numbers in the model never do. */
type RestoreRetainedIdentitiesOptions = {
  nodes: readonly InlineNode[];
  transfers: readonly RetainedIdentity[];
  resolution: Resolution;
};
const restoreRetainedIdentities = ({
  nodes,
  transfers,
  resolution,
}: RestoreRetainedIdentitiesOptions): {
  nodes: InlineNode[];
  unmatched: RetainedIdentity[];
} => {
  const references = new Map<string, RetainedIdentity["source"][number]>();
  const unmatched: RetainedIdentity[] = [];
  let out = [...nodes];
  for (const transfer of transfers) {
    const source = transfer.source.map(
      (slot) => references.get(slotKey(slot)) ?? slot,
    );
    let matched = false;
    const restore = (node: InlineNode): InlineNode => {
      const matches = hasSlots(node, transfer.target);
      matched ||= matches;
      let next = matches
        ? withInlineIdentity(
            node,
            identitySlots(node).map((slot) => {
              const index = transfer.target.findIndex(
                (target) =>
                  slot.space === target.space && slot.id === target.id,
              );
              return index < 0
                ? slot.id
                : (source.at(index)?.id ??
                    panic(
                      "A validated identity transfer has its source slot.",
                    ));
            }),
          )
        : node;
      const children = childNodes(next);
      if (children !== undefined)
        next = rebuildNode(next, children.map(restore));
      return next;
    };
    out = out.map(restore);
    if (!matched) {
      unmatched.push({ ...transfer, source });
      continue;
    }
    for (const [index, target] of transfer.target.entries()) {
      const restored = source.at(index);
      if (restored === undefined || restored.space !== target.space)
        panic("Validated identity transfers retain slot order and space.");
      references.set(slotKey(target), restored);
      // Selection follows the actual retained record through a source-ID
      // transfer, rather than resolving an unrelated later use of its old ID.
      if (
        target.space === IDENTITY_SPACES.REVISION &&
        resolution.ids.has(target.id)
      )
        resolution.ids.add(restored.id);
    }
  }
  // A later pending deletion may remove the fragment whose identity just
  // returned. Rebase its explicit slot references, preserving that lineage.
  const rebase = (node: InlineNode): InlineNode => {
    let next = node;
    if (isTrackedWrapper(node) && node.resolutionJoins !== undefined) {
      const joins = Object.assign({}, node.resolutionJoins);
      if (joins.retainedAfter !== undefined) {
        joins.retainedAfter = joins.retainedAfter.map((entry) => ({
          depth: entry.depth,
          source: entry.source.map(
            (slot) => references.get(slotKey(slot)) ?? slot,
          ),
          target: entry.target.map(
            (slot) => references.get(slotKey(slot)) ?? slot,
          ),
        }));
      }
      if (joins.retainedEnclosing !== undefined) {
        joins.retainedEnclosing = joins.retainedEnclosing.map((entry) => ({
          levels: entry.levels,
          source: entry.source.map(
            (slot) => references.get(slotKey(slot)) ?? slot,
          ),
          target: entry.target.map(
            (slot) => references.get(slotKey(slot)) ?? slot,
          ),
        }));
      }
      if (joins.deferredRemove !== undefined) {
        joins.deferredRemove = canonicalDeferredGroups(
          joins.deferredRemove.map((group) => ({
            ...group,
            blockers: [
              ...new Set(
                group.blockers.map((id) => {
                  const restored = references.get(
                    slotKey({ space: IDENTITY_SPACES.REVISION, id }),
                  );
                  return restored?.space === IDENTITY_SPACES.REVISION
                    ? restored.id
                    : id;
                }),
              ),
            ],
          })),
        );
      }
      next = Object.assign({}, node, { resolutionJoins: joins });
    }
    const children = childNodes(next);
    return children === undefined
      ? withKeptCutHoldersRenamed(next, (id) => {
          const restored = references.get(
            slotKey({ space: IDENTITY_SPACES.REVISION, id }),
          );
          return restored?.space === IDENTITY_SPACES.REVISION
            ? restored.id
            : id;
        })
      : rebuildNode(next, children.map(rebase));
  };
  return { nodes: out.map(rebase), unmatched };
};

/**
 * Hand outstanding identities to the pieces they name among `nodes`, content
 * that follows the removed prefixes in the story. A target id names one
 * record, so the piece is found wherever the replacement left it.
 */
const restoreOutstandingIdentities = (
  nodes: readonly InlineNode[],
  resolution: Resolution,
): readonly InlineNode[] => {
  if (resolution.outstanding.length === 0) return nodes;
  const restored = restoreRetainedIdentities({
    nodes,
    transfers: resolution.outstanding,
    resolution,
  });
  resolution.outstanding = restored.unmatched;
  return restored.nodes;
};

const isIdentitySlot = (
  slot: unknown,
): slot is RetainedIdentity["source"][number] => {
  if (
    typeof slot !== "object" ||
    slot === null ||
    !("space" in slot) ||
    !("id" in slot)
  )
    return false;
  // Revision/control ids allow zero; note-record reserved ids do not apply here.
  const retainedId = slot.id;
  return (
    (slot.space === IDENTITY_SPACES.REVISION ||
      slot.space === IDENTITY_SPACES.CONTROL) &&
    typeof retainedId === "number" &&
    Number.isInteger(retainedId) &&
    retainedId >= 0 &&
    retainedId <= MAX_REVISION_ID
  );
};

/**
 * Handoffs to records above a wrapper name paired slots one level up or more;
 * whether that record holds them is checked where it is resolved.
 */
const validEnclosingHandoffs = (handoffs: unknown): boolean =>
  handoffs === undefined ||
  (Array.isArray(handoffs) &&
    handoffs.every((entry: unknown) => {
      if (
        typeof entry !== "object" ||
        entry === null ||
        !("levels" in entry) ||
        !("source" in entry) ||
        !("target" in entry)
      )
        return false;
      const { levels, source, target } = entry;
      return (
        typeof levels === "number" &&
        Number.isInteger(levels) &&
        levels >= 1 &&
        levels <= MAX_REVISION_ID &&
        Array.isArray(source) &&
        Array.isArray(target) &&
        source.length > 0 &&
        source.length === target.length &&
        source.every(isIdentitySlot) &&
        target.every(isIdentitySlot) &&
        new Set(source.map(slotKey)).size === source.length &&
        new Set(target.map(slotKey)).size === target.length &&
        source.every((slot, index) => slot.space === target.at(index)?.space)
      );
    }));

/** Journal-supplied provenance must name actual source slots at its recorded depth. */
const validRetainedIdentities = (node: InlineNode): boolean => {
  if (!isTrackedWrapper(node) || node.resolutionJoins === undefined)
    return true;
  const joins = node.resolutionJoins;
  if (
    typeof joins !== "object" ||
    joins === null ||
    ![joins.before, joins.after, joins.remove].every(
      (depth) =>
        Number.isInteger(depth) && depth >= 0 && depth <= MAX_REVISION_ID,
    )
  )
    return false;
  if (joins.deferredRemove !== undefined) {
    const groups = joins.deferredRemove;
    if (!Array.isArray(groups) || groups.length === 0) return false;
    const groupKeys = new Set<string>();
    for (const deferred of groups) {
      if (
        typeof deferred !== "object" ||
        deferred === null ||
        !Number.isInteger(deferred.depth) ||
        deferred.depth < 0 ||
        deferred.depth > MAX_REVISION_ID ||
        !Array.isArray(deferred.blockers) ||
        deferred.blockers.length === 0 ||
        !deferred.blockers.every(
          (id: unknown) =>
            typeof id === "number" &&
            Number.isInteger(id) &&
            id >= 0 &&
            id <= MAX_REVISION_ID,
        ) ||
        new Set(deferred.blockers).size !== deferred.blockers.length ||
        !deferred.blockers.includes(node.info.id) ||
        // An insertion holds a seam it stands in; a deletion or move source
        // holds one at the edge where its piece meets it.
        (isAddedRevision(node)
          ? deferred.edge !== undefined
          : deferred.edge !== "start" && deferred.edge !== "end")
      )
        return false;
      const key = deferredGroupKey(deferred);
      if (groupKeys.has(key)) return false;
      groupKeys.add(key);
    }
  }
  if (!validEnclosingHandoffs(joins.retainedEnclosing)) return false;
  if (joins.retainedAfter === undefined) return true;
  if (!Array.isArray(joins.retainedAfter)) return false;
  type AtDepthOptions = {
    records: readonly InlineNode[];
    depth: number;
    source: RetainedIdentity["source"];
  };
  const atDepth = ({ records, depth, source }: AtDepthOptions): boolean => {
    if (depth === 0) return records.some((record) => hasSlots(record, source));
    return records.some((record) =>
      atDepth({ records: childNodes(record) ?? [], depth: depth - 1, source }),
    );
  };
  const validSlot = (
    slot: unknown,
  ): slot is RetainedIdentity["source"][number] => {
    if (
      typeof slot !== "object" ||
      slot === null ||
      !("space" in slot) ||
      !("id" in slot)
    )
      return false;
    // Revision/control ids allow zero; note-record reserved ids do not apply here.
    const retainedId = slot.id;
    return (
      (slot.space === IDENTITY_SPACES.REVISION ||
        slot.space === IDENTITY_SPACES.CONTROL) &&
      typeof retainedId === "number" &&
      Number.isInteger(retainedId) &&
      retainedId >= 0 &&
      retainedId <= MAX_REVISION_ID
    );
  };
  const validEntry = (entry: unknown): boolean => {
    if (
      typeof entry !== "object" ||
      entry === null ||
      !("depth" in entry) ||
      !("source" in entry) ||
      !("target" in entry)
    )
      return false;
    const { depth, source, target } = entry;
    if (
      typeof depth !== "number" ||
      !Number.isInteger(depth) ||
      depth < 0 ||
      depth > MAX_REVISION_ID ||
      !Array.isArray(source) ||
      !Array.isArray(target) ||
      !source.every(validSlot) ||
      !target.every(validSlot) ||
      source.length === 0 ||
      source.length !== target.length
    )
      return false;
    return (
      new Set(source.map(slotKey)).size === source.length &&
      new Set(target.map(slotKey)).size === target.length &&
      source.every((slot, index) => slot.space === target.at(index)?.space) &&
      atDepth({ records: node.content, depth, source })
    );
  };
  return joins.retainedAfter.every(validEntry);
};

/**
 * A range boundary standing on its own in a list, held by no record, or a
 * pending deletion a rejection kept holding only such boundaries.
 */
const isStandingBoundary = (node: InlineNode | undefined): boolean =>
  node !== undefined && isKeptBoundaryCarrier(node);

/**
 * How many range boundaries kept records stand for: a pending deletion
 * holding only kept ones stands for those it holds, so a count recorded
 * while it is pending still names them once rejecting it leaves them
 * standing on their own.
 */
const keptBoundaryCount = (nodes: readonly InlineNode[]): number =>
  nodes.reduce(
    (sum, node) =>
      sum + (node.type === "deletion" ? keptBoundaryCount(node.content) : 1),
    0,
  );

/**
 * Kept markers standing at a seam: the earliest revision they were kept from
 * and how many boundaries they stand for.
 */
type KeptAtSeam = { from: string; count: number };

/** Kept records standing in a row, and the boundaries they stand for. */
type KeptRun = { records: number; boundaries: number };
const NO_KEPT_RUN: KeptRun = { records: 0, boundaries: 0 };

/**
 * The kept records standing from `from`, stepping by `step`, that stand for
 * at most `limit` boundaries; `at` reads a position, `undefined` past what
 * may count.
 */
const keptRun = ({
  at,
  from,
  step,
  limit,
}: {
  at: (index: number) => InlineNode | undefined;
  from: number;
  step: 1 | -1;
  limit: number;
}): KeptRun => {
  let records = 0;
  let boundaries = 0;
  for (;;) {
    const node = at(from + step * records);
    if (node === undefined || !isStandingBoundary(node)) break;
    const more = keptBoundaryCount([node]);
    if (boundaries + more > limit) break;
    boundaries += more;
    records += 1;
  }
  return { records, boundaries };
};

/**
 * The content an acceptance leaves in a record that is no tracked change:
 * when it took everything there but pending insertions, those insertions
 * are marked so rejecting the last of them removes the record too, as
 * accepting that content after rejecting them does.
 */
const withEmptiedHolder = (
  node: InlineNode,
  children: readonly InlineNode[],
  nodes: InlineNode[],
  resolution: Resolution,
): InlineNode[] => {
  const pendingInsertion = (child: InlineNode): boolean =>
    isAddedRevision(child) &&
    !resolution.ids.has(child.info.id) &&
    child.resolutionJoins !== undefined;
  if (
    resolution.decision !== REVISION_DECISIONS.ACCEPT ||
    isTrackedWrapper(node) ||
    nodes.length === 0 ||
    !nodes.every(pendingInsertion) ||
    children.every(pendingInsertion)
  )
    return nodes;
  return nodes.map((child) => {
    if (
      !isAddedRevision(child) ||
      child.resolutionJoins === undefined ||
      child.resolutionJoins.emptiedHolder === true
    )
      return child;
    const marked = withJoins(child, {
      emptiedHolder: true as const,
    });
    carryResolutionState(resolution, child, marked);
    return marked;
  });
};

/**
 * A container that accepted content meets at its `side` edge, the content's
 * insertion joined to nothing there, with the pending changes it holds
 * marked: emptied by resolving them later, it folds into nothing across that
 * edge, as resolving them before the acceptance leaves it. The marks go down
 * the chain of containers at that edge, which a fold would reach through.
 */
const withHolderClosed = (
  record: InlineNode,
  side: SourceOwnerSide,
  resolution: Resolution,
): InlineNode => {
  if (record.type === "run" || isTrackedWrapper(record)) return record;
  const children = childNodes(record);
  if (children === undefined || children.length === 0) return record;
  const edgeAt = side === "after" ? children.length - 1 : 0;
  let changed = false;
  const marked = children.map((child, at) => {
    if (isTrackedWrapper(child)) {
      const joins = child.resolutionJoins;
      if (
        resolution.ids.has(child.info.id) ||
        joins === undefined ||
        joins.closedHolder?.includes(side) === true
      )
        return child;
      changed = true;
      const closed = withJoins(child, {
        closedHolder: [...(joins.closedHolder ?? []), side],
      });
      carryResolutionState(resolution, child, closed);
      return closed;
    }
    if (at !== edgeAt) return child;
    const inner = withHolderClosed(child, side, resolution);
    if (inner !== child) changed = true;
    return inner;
  });
  if (!changed) return record;
  const rebuilt = rebuildNode(record, marked);
  carryResolutionState(resolution, record, rebuilt);
  return rebuilt;
};

/** The edges a container's pending changes mark as closed to a fold. */
const closedHolderSides = (
  children: readonly InlineNode[],
): ReadonlySet<SourceOwnerSide> =>
  new Set(
    children.flatMap((child) =>
      isTrackedWrapper(child)
        ? (child.resolutionJoins?.closedHolder ?? [])
        : [],
    ),
  );

/** What has become of a deferred seam's blocker. */
type BlockerFate = "pending" | "accepted" | "removed";

type DeferredRemovalSettlement = {
  fateOf: (blocker: number) => BlockerFate;
  deferredOnlyRemovals?: Resolution["deferredOnlyRemovals"];
  /** What the resolution recorded about each marker, kept on its copies. */
  known?: WeakMap<InlineNode, string>;
};

/**
 * How deep the pending insertions `row`, listed from a seam to the piece it
 * joins, are part of that piece: made at its edge one at another's, each
 * joined toward it. A join to an insertion made earlier counts that one's own
 * wrapper first.
 */
const rowJoinDepth = (
  row: readonly (InlineNode | undefined)[],
  toward: "before" | "after",
): number => {
  let depth = row.length === 0 ? 0 : Number.POSITIVE_INFINITY;
  for (const [at, node] of row.entries()) {
    if (node === undefined || !isTrackedWrapper(node) || !isAddedRevision(node))
      return 0;
    const next = row[at + 1];
    const wrapper =
      next !== undefined &&
      isTrackedWrapper(next) &&
      (next.info.date ?? "") < (node.info.date ?? "")
        ? 1
        : 0;
    depth = Math.min(depth, (node.resolutionJoins?.[toward] ?? 0) - wrapper);
  }
  return Math.max(depth, 0);
};

/**
 * The kept markers beside the blockers of a seam their acceptance retires,
 * left where they stand: those naming both sides as their cut's piece named
 * the seam, and name none once it goes. Those between such a blocker and one
 * another seam still waits on wait with that seam, and keep their name. `out`
 * is changed in place; whether it changed.
 */
const consumeSeamNames = (
  out: InlineNode[],
  { blockers }: DeferredRemovalGroup,
  known: WeakMap<InlineNode, string>,
): boolean => {
  const waitedOn = new Set(
    out.flatMap((node) =>
      isTrackedWrapper(node)
        ? (node.resolutionJoins?.deferredRemove ?? []).flatMap(
            (group) => group.blockers,
          )
        : [],
    ),
  );
  let changed = false;
  for (const [index, node] of out.entries()) {
    if (!isTrackedWrapper(node) || !blockers.includes(node.info.id)) continue;
    for (const step of [-1, 1] as const) {
      const run: number[] = [];
      // Those naming the blocker's own side name a change the acceptance
      // resolves: unless its join toward them takes them into its content,
      // they name nothing once it is accepted.
      const toward = step === -1 ? "before" : "after";
      const ownSide = step === -1 ? "after" : "before";
      const takesOwn = (node.resolutionJoins?.[toward] ?? 0) > 0;
      const ownRun: number[] = [];
      let beyond: InlineNode | undefined;
      for (let at = index + step; at >= 0; at += step) {
        beyond = out[at];
        if (
          beyond === undefined ||
          !keptCutHeldBy(beyond, { side: ownSide, id: node.info.id })
        )
          break;
        const named = keptCutPiece(beyond);
        if (named === ownSide && !takesOwn) ownRun.push(at);
        else if (named !== "both") break;
        else run.push(at);
        beyond = undefined;
      }
      for (const at of ownRun) {
        const marker = out[at];
        if (marker === undefined) continue;
        out[at] = withKeptCutPieceConsumed(marker, known);
        changed = true;
      }
      if (
        beyond !== undefined &&
        isTrackedWrapper(beyond) &&
        waitedOn.has(beyond.info.id)
      )
        continue;
      for (const at of run) {
        const marker = out[at];
        if (marker === undefined) continue;
        out[at] = withKeptCutPieceConsumed(marker, known);
        changed = true;
      }
    }
  }
  return changed;
};

/** Whether `node`, a pending change, is joined to a record on its `side` or across its place. */
const continuesRecord = (
  node: InlineNode | undefined,
  side: SourceOwnerSide,
): boolean =>
  node !== undefined &&
  isTrackedWrapper(node) &&
  ((node.resolutionJoins?.remove ?? 0) > 0 ||
    (node.resolutionJoins?.[side] ?? 0) > 0);

/**
 * The one rule for a deferred seam whose blockers leave the story. An
 * accepted blocker retires the seam; a removed one, rejected or emptied by
 * resolving the changes it held, no longer stands between the pieces, and
 * once none stands the seam joins when its holder is removed.
 */
const settleDeferredRemovals = (
  nodes: readonly InlineNode[],
  options: DeferredRemovalSettlement,
): readonly InlineNode[] => {
  const { fateOf, deferredOnlyRemovals, known = new WeakMap() } = options;
  let changed = false;
  const out: InlineNode[] = [];
  /** Seams whose every blocker is accepted, by key: see placeAcceptedSeamKept. */
  const acceptedKept = new Map<string, DeferredRemovalGroup>();
  /** Accepted removals that held a piece of a seam: see placeKeptBesideRemovedPiece. */
  const removedPieces: { holder: InlineNode; group: DeferredRemovalGroup }[] =
    [];
  // Several deferred groups can name the same sibling list.
  let revisions:
    Map<number, { node: TrackedWrapper; index: number }> | undefined;
  const siblingRevision = (id: number) => {
    if (revisions === undefined) {
      revisions = new Map();
      for (const [index, node] of nodes.entries())
        if (isTrackedWrapper(node))
          revisions.set(node.info.id, { node, index });
    }
    return revisions.get(id);
  };
  /** Whether accepting the insertion continues both sides of the source cut. */
  const joinsAcross = (id: number, depth: number): boolean => {
    const node = siblingRevision(id)?.node;
    const joins =
      node !== undefined && isAddedRevision(node)
        ? node.resolutionJoins
        : undefined;
    return Math.min(joins?.before ?? 0, joins?.after ?? 0) >= depth;
  };
  /**
   * The insertions standing between the insertion `id` and the seam it waits
   * on, and the side of it they stand on, where they are part of one piece
   * the seam joins: each joined toward that piece, the one facing the seam
   * holding its join. Accepted, the insertion's content is that piece's.
   */
  const towardSeam = (
    id: number,
    { blockers, depth }: DeferredRemovalGroup,
  ): { facing: SourceOwnerSide; between: TrackedWrapper[] } | undefined => {
    const at = siblingRevision(id)?.index;
    if (at === undefined) return undefined;
    for (const facing of ["before", "after"] as const) {
      const step = facing === "before" ? -1 : 1;
      const between: TrackedWrapper[] = [];
      for (let index = at + step; index >= 0; index += step) {
        const node = nodes[index];
        if (
          node === undefined ||
          !isTrackedWrapper(node) ||
          !blockers.includes(node.info.id)
        )
          break;
        between.unshift(node);
      }
      if (
        between.at(0)?.resolutionJoins?.[facing] === depth &&
        rowJoinDepth(
          [...between, nodes[at]],
          facing === "before" ? "after" : "before",
        ) >= depth
      )
        return { facing, between };
    }
    return undefined;
  };
  /**
   * The side of the pending insertion `id` the seam's join reaches once the
   * insertions between them, removed, go.
   */
  const inheritsJoin = (
    id: number,
    group: DeferredRemovalGroup,
  ): SourceOwnerSide | undefined => {
    const row = towardSeam(id, group);
    return row?.between.every(({ info }) => fateOf(info.id) === "removed") ===
      true
      ? row.facing
      : undefined;
  };
  /** Whether an accepted blocker, keeping the pieces apart, retires `group`. */
  const retires = (
    group: DeferredRemovalGroup,
    fates: readonly BlockerFate[],
  ): boolean =>
    group.blockers.some(
      (id, at) =>
        fates[at] === "accepted" &&
        !joinsAcross(id, group.depth) &&
        towardSeam(id, group) === undefined,
    );
  for (const [nodeIndex, node] of nodes.entries()) {
    let next = node;
    const removedGroups: DeferredRemovalGroup[] = [];
    if (
      isTrackedWrapper(node) &&
      node.resolutionJoins?.deferredRemove !== undefined
    ) {
      const groups = node.resolutionJoins.deferredRemove;
      if (
        groups.some((group) =>
          group.blockers.some((id) => fateOf(id) !== "pending"),
        )
      ) {
        const joins = Object.assign({}, node.resolutionJoins);
        const remainingGroups: DeferredRemovalGroup[] = [];
        for (const group of groups) {
          const fates = group.blockers.map(fateOf);
          if (fates.every((fate) => fate === "pending")) {
            remainingGroups.push(group);
            continue;
          }
          if (
            fates.every((fate) => fate === "accepted") &&
            joins.openSides !== undefined
          )
            for (const side of joins.openSides)
              joins[side] = Math.max(joins[side], group.depth - 1);
          if (
            group.edge === undefined &&
            (fates.every((fate) => fate === "accepted") ||
              retires(group, fates))
          )
            acceptedKept.set(deferredGroupKey(group), group);
          if (
            group.edge !== undefined &&
            fates.every((fate) => fate === "accepted")
          ) {
            removedGroups.push(group);
            if (
              group.blockers.length === 1 &&
              group.blockers[0] === node.info.id
            ) {
              // The explicit join away from the deferred seam identifies
              // the other surviving piece of this record when the holder goes.
              const left = itemBefore(nodes, nodeIndex);
              const right = nodes.at(nodeIndex + 1);
              const edge = group.edge === "end" ? "before" : "after";
              const joined = recordJoin(node.resolutionJoins, edge);
              if (
                joined > 0 &&
                left !== undefined &&
                right !== undefined &&
                sameKeptContainer(left, right)
              )
                joins.remove = Math.max(
                  joins.remove,
                  Math.min(joined, group.depth, alikeDepth(left, right)),
                );
            }
          }
          // A surviving deletion piece still holds the markers at its edge
          // when the deletion holding the other piece is accepted first.
          const holdsRemainingPiece =
            group.edge !== undefined &&
            isRemovedRevisionNode(node) &&
            fateOf(node.info.id) === "pending" &&
            group.blockers.every((id) => {
              const other = siblingRevision(id)?.node;
              return (
                other !== undefined &&
                (sameStamp(node, other) || isRemovedRevisionNode(other))
              );
            });
          if (
            fates.every((fate) => fate === "accepted") ||
            (!holdsRemainingPiece && retires(group, fates))
          )
            continue;
          const remaining = group.blockers.filter(
            (_, index) => fates[index] === "pending",
          );
          if (remaining.length === 0) {
            // An unjoined insertion held these markers while it stood in front
            // of their source. Its self-blocked cut opens both sides only
            // when it is removed, with its marker-facing side still closed
            // to ordinary records.
            const closed =
              joins.plainSides?.length === 1 ? joins.plainSides[0] : undefined;
            const marker =
              closed === "before"
                ? itemBefore(nodes, nodeIndex)
                : nodes[nodeIndex + 1];
            if (
              isAddedRevision(node) &&
              group.edge === undefined &&
              group.blockers.length === 1 &&
              group.blockers[0] === node.info.id &&
              joins.before === 0 &&
              joins.after === 0 &&
              joins.remove === 0 &&
              closed !== undefined &&
              marker !== undefined &&
              keptCutHeldBy(marker, {
                side: closed === "before" ? "after" : "before",
                id: node.info.id,
              })
            ) {
              joins.before = group.depth;
              joins.after = group.depth;
              continue;
            }
            if (group.edge === "start")
              joins.before = Math.max(joins.before, group.depth);
            else if (group.edge === "end")
              joins.after = Math.max(joins.after, group.depth);
            else joins.remove = Math.max(joins.remove, group.depth);
          } else {
            remainingGroups.push({ ...group, blockers: remaining });
            const facing = inheritsJoin(node.info.id, group);
            if (facing !== undefined && joins[facing] === 0)
              joins[facing] = group.depth;
          }
        }
        delete joins.deferredRemove;
        if (remainingGroups.length > 0)
          joins.deferredRemove = canonicalDeferredGroups(remainingGroups);
        if (
          (node.resolutionJoins.remove === 0 && joins.remove > 0) ||
          deferredOnlyRemovals?.has(node.resolutionJoins) === true
        )
          deferredOnlyRemovals?.add(joins);
        next = Object.assign({}, node, { resolutionJoins: joins });
      }
    }
    const children = childNodes(next);
    const settled =
      children === undefined
        ? children
        : settleDeferredRemovals(children, options);
    if (
      settled !== undefined &&
      children !== undefined &&
      settled !== children
    ) {
      // A cut inside two pieces of a pending deletion can return markers
      // between them. Once acceptance removes all the enclosing record's
      // source content, those markers stand outside it, just as when the
      // deletion is accepted before the markers are returned.
      const emptiesPiece = (child: InlineNode): boolean =>
        isRemovedRevisionNode(child) &&
        fateOf(child.info.id) === "accepted" &&
        child.resolutionJoins?.holdsControlText !== true &&
        child.resolutionJoins?.deferredRemove?.some(
          ({ edge, blockers }) =>
            edge !== undefined &&
            blockers.every((id) => fateOf(id) === "accepted"),
        ) === true;
      if (
        !isTrackedWrapper(next) &&
        children.some(emptiesPiece) &&
        children.some(standsInKeptCut) &&
        children.every((child) => standsInKeptCut(child) || emptiesPiece(child))
      ) {
        out.push(
          rebuildNode(
            next,
            settled.filter((child) => !standsInKeptCut(child)),
          ),
          ...settled.filter(standsInKeptCut),
        );
        changed = true;
        continue;
      }
      next = rebuildNode(next, settled);
    }
    changed ||= next !== node;
    out.push(next);
    for (const group of removedGroups)
      removedPieces.push({ holder: next, group });
  }
  for (const group of acceptedKept.values())
    changed =
      placeAcceptedSeamKept({ out, group, fateOf, known }) ||
      consumeSeamNames(out, group, known) ||
      changed;
  // The placements above and each one here move what stands after them, so a
  // holder is found where it stands when its own placement runs.
  for (const { holder, group } of removedPieces.toReversed()) {
    const index = out.indexOf(holder);
    if (index === -1) continue;
    changed =
      placeKeptBesideRemovedPiece({ out, index, group, fateOf, known }) ||
      changed;
  }
  return changed ? out : nodes;
};

/**
 * A join through an outer record does not take boundaries held together
 * by an inner record with no matching piece on the receiving side.
 */
const heldOutsideJoin = ({
  source,
  receiver,
  edge,
  depth,
  count,
}: {
  source: InlineNode | undefined;
  receiver: InlineNode | undefined;
  edge: "start" | "end";
  depth: number;
  count: number;
}): boolean => {
  if (source === undefined || receiver === undefined || count === 0)
    return false;
  const leaves = leafSpans([source]);
  const markers = leaves.filter(({ node }) => isKeptBoundaryCarrier(node));
  if (markers.length < count) return false;
  const kept =
    edge === "start" ? markers.slice(-count) : markers.slice(0, count);
  const first = kept.at(0);
  if (first === undefined) return false;
  const across = edgeChain(receiver, edge);
  // Resolving an intervening insertion can reunite an authored text run with
  // this record before the markers are placed. Read their own ancestors: a
  // text run at the facing edge need not be the record that held them.
  for (let level = 1; level <= depth; level += 1) {
    const owner = first.ancestors.at(level);
    if (
      owner === undefined ||
      !kept.every((marker) => marker.ancestors.at(level) === owner)
    )
      break;
    const facing = across.at(level);
    if (facing !== undefined && sameOwnFields(owner, facing)) continue;
    if (
      leaves.filter((leaf) => leaf.ancestors.at(level) === owner).length ===
      count
    )
      return true;
  }
  return false;
};

/** The depth at which an insertion at a container edge joins the source record inward from it. */
const insertionAtJoinedEdge = (
  children: readonly InlineNode[],
  edge: "start" | "end",
) => {
  const start = edge === "start";
  const change = start ? children.at(0) : children.at(-1);
  if (
    change === undefined ||
    !isAddedRevision(change) ||
    change.content.length !== 1
  )
    return undefined;
  const joins = change.resolutionJoins;
  const facing = start ? "before" : "after";
  const across = start ? "after" : "before";
  if (
    joins === undefined ||
    joins[facing] !== 0 ||
    joins.acceptance !== undefined
  )
    return undefined;
  const shared = start
    ? alikeDepth(change.content[0], children.at(1))
    : alikeDepth(children.at(-2), change.content[0]);
  const depth = Math.min(recordJoin(joins, across), shared);
  return depth === 0 ? undefined : ({ change, facing, depth } as const);
};

/**
 * A one-sided cut reads the same source edge on both sides. A nested
 * insertion rejected in this batch was never a shared level of that cut.
 * Continue into the record its join meets, as rejecting it separately does.
 */
const pastJoinedEdgeInsertion = ({
  chain,
  edge,
  depth,
  ids,
}: {
  chain: InlineNode[];
  edge: "start" | "end";
  depth: number;
  ids: ReadonlySet<number>;
}) => {
  for (const [level, node] of chain.entries()) {
    if (!isAddedRevision(node) || !ids.has(node.info.id)) continue;
    const parent = itemBefore(chain, level);
    if (parent === undefined) continue;
    const joined = insertionAtJoinedEdge(childNodes(parent) ?? [], edge);
    if (joined?.change !== node) continue;
    const past = edgeChainPastRemoved(chain, level, edge);
    if (past !== undefined)
      return { chain: past, depth: Math.min(depth, level + joined.depth) };
  }
  return { chain, depth };
};

/**
 * A cut reaching inside a surviving container can meet an insertion at its
 * edge. When the insertion joins the source record beyond it, both pieces
 * can hold the markers. Name its closed outside edge so accepting it takes
 * the markers into its content and rejecting it passes them to that record.
 */
const holdAtJoinedEdge =
  (known: WeakMap<InlineNode, string>): PlaceBesideEdgeChange =>
  ({ children, boundaries, depth, edge }) => {
    const joined = insertionAtJoinedEdge(children, edge);
    if (
      joined === undefined ||
      !boundaries.every(
        (marker) =>
          standsInKeptCut(marker) &&
          keptCutPiece(marker) === undefined &&
          (keptCutFrom(marker) ?? "") < (joined.change.info.date ?? ""),
      )
    )
      return undefined;
    const { change, facing } = joined;
    const holder = withJoinClosed(
      change,
      facing,
      Math.min(depth, joined.depth),
    );
    const holders =
      edge === "start" ? { after: change.info.id } : { before: change.info.id };
    const markers = boundaries.map((marker) =>
      withKeptCutHoldersRecorded(marker, holders, known),
    );
    return edge === "start"
      ? [...markers, holder, ...children.slice(1)]
      : [...children.slice(0, -1), holder, ...markers];
  };

/**
 * Kept markers at the edge of an accepted removal away from its seam, naming
 * its side as their cut's piece: the removal held that piece, and once its
 * content goes they meet the piece across the seam, which continues the
 * record the cut split. They go into it at its facing edge, as deep as the
 * seam, as they do when the removal goes with the change holding it. `out`
 * is changed in place; whether it changed.
 */
const placeKeptAcrossRemovedPiece = ({
  out,
  index,
  group,
  fateOf,
  known,
}: {
  out: InlineNode[];
  index: number;
  group: DeferredRemovalGroup;
  fateOf: DeferredRemovalSettlement["fateOf"];
  known: WeakMap<InlineNode, string>;
}): boolean => {
  const holder = out[index];
  if (
    holder === undefined ||
    (holder.type !== "deletion" && holder.type !== "moveFrom") ||
    group.edge === undefined
  )
    return false;
  // The seam is at the holder's `edge`; the markers stand at its other one.
  const atEnd = group.edge === "end";
  const step = atEnd ? -1 : 1;
  const named = atEnd ? "after" : "before";
  let records = 0;
  for (let at = index + step; ; at += step) {
    const node = at < 0 ? undefined : out[at];
    if (
      node === undefined ||
      !standsInKeptCut(node) ||
      keptCutPiece(node) !== named ||
      !keptCutHeldBy(node, { side: named, id: holder.info.id })
    )
      break;
    records += 1;
  }
  if (records === 0) return false;
  const pieceAt = index - step;
  const piece = pieceAt < 0 ? undefined : out[pieceAt];
  const edgeRecord = atEnd ? holder.content.at(-1) : holder.content.at(0);
  if (
    piece === undefined ||
    edgeRecord === undefined ||
    isTrackedWrapper(piece) ||
    isStandingBoundary(piece) ||
    emptiedBy(piece, fateOf) ||
    !sameOwnFields(edgeRecord, piece)
  )
    return false;
  const start = atEnd ? index - records : index + 1;
  const placed = withBoundariesAtEdge(
    piece,
    out
      .slice(start, start + records)
      .map((node) => withKeptCutPieceConsumed(node, known)),
    group.depth,
    atEnd ? "start" : "end",
    holdAtJoinedEdge(known),
  );
  if (placed === undefined) return false;
  // Remove the markers first: they stand on the side away from the piece.
  out.splice(start, records);
  out[atEnd ? pieceAt - records : pieceAt] = placed;
  return true;
};

/**
 * Kept markers beside a pending removal that holds a piece of the cut they
 * stand in, naming its side as their cut's piece, once the removal is
 * accepted: that piece goes, and they go into the piece across from them at
 * its facing edge, as deep as the seam, where it continues the record the
 * cut split, as rejecting the revision they were kept from after the removal
 * places them. `out` is changed in place; whether it changed.
 */
const placeKeptBesideRemovedPiece = ({
  out,
  index,
  group,
  fateOf,
  known,
}: {
  out: InlineNode[];
  index: number;
  group: DeferredRemovalGroup;
  fateOf: DeferredRemovalSettlement["fateOf"];
  known: WeakMap<InlineNode, string>;
}): boolean => {
  const holder = out[index];
  if (
    holder === undefined ||
    (holder.type !== "deletion" && holder.type !== "moveFrom") ||
    group.edge === undefined
  )
    return false;
  const atEnd = group.edge === "end";
  const step = atEnd ? 1 : -1;
  const named = atEnd ? "before" : "after";
  let records = 0;
  for (let at = index + step; ; at += step) {
    const node = at < 0 ? undefined : out[at];
    const piece = node === undefined ? undefined : keptCutPiece(node);
    if (
      node === undefined ||
      !standsInKeptCut(node) ||
      (piece !== named && piece !== "both") ||
      !keptCutHeldBy(node, { side: named, id: holder.info.id })
    )
      break;
    records += 1;
  }
  if (records === 0)
    return placeKeptAcrossRemovedPiece({ out, index, group, fateOf, known });
  const pieceAt = index + step * (records + 1);
  const piece = pieceAt < 0 ? undefined : out[pieceAt];
  const edgeRecord = atEnd ? holder.content.at(-1) : holder.content.at(0);
  const start = atEnd ? index + 1 : pieceAt + 1;
  const standing = out.slice(start, start + records);
  // The piece across goes too: the holder's own join away from the markers
  // continues its record beyond it, and that record holds the cut's piece.
  // They go no deeper than that join.
  const beyondAt = index - step;
  const beyond = beyondAt < 0 ? undefined : out[beyondAt];
  const farRecord = atEnd ? holder.content.at(0) : holder.content.at(-1);
  const joinedBeyond =
    holder.resolutionJoins?.[atEnd ? "before" : "after"] ?? 0;
  if (
    piece !== undefined &&
    emptiedBy(piece, fateOf) &&
    holder.content.length === 1 &&
    joinedBeyond > 0 &&
    beyond !== undefined &&
    farRecord !== undefined &&
    !isTrackedWrapper(beyond) &&
    !isStandingBoundary(beyond) &&
    !emptiedBy(beyond, fateOf) &&
    sameOwnFields(farRecord, beyond)
  ) {
    const placed = withBoundariesAtEdge(
      beyond,
      standing.map((node) => withKeptCutPieceConsumed(node, known)),
      Math.min(group.depth, joinedBeyond),
      atEnd ? "end" : "start",
      holdAtJoinedEdge(known),
    );
    if (placed === undefined) return false;
    out[beyondAt] = placed;
    out.splice(start, records);
    return true;
  }
  if (
    piece === undefined ||
    edgeRecord === undefined ||
    isTrackedWrapper(piece) ||
    isStandingBoundary(piece) ||
    emptiedBy(piece, fateOf) ||
    !sameOwnFields(edgeRecord, piece)
  )
    return false;
  const placed = withBoundariesAtEdge(
    piece,
    standing.map((node) => withKeptCutPieceConsumed(node, known)),
    group.depth,
    atEnd ? "start" : "end",
    holdAtJoinedEdge(known),
  );
  if (placed === undefined) return false;
  out.splice(Math.min(start, pieceAt), records + 1, placed);
  return true;
};

/**
 * Whether resolving as `fateOf` says leaves nothing of `node`: a tracked
 * change whose content goes, or a record or resolved change holding only
 * such changes.
 */
const emptiedBy = (
  node: InlineNode,
  fateOf: DeferredRemovalSettlement["fateOf"],
): boolean => {
  if (isTrackedWrapper(node)) {
    const fate = fateOf(node.info.id);
    if (fate === "pending") return false;
    const goes = isAddedRevision(node)
      ? fate === "removed"
      : fate === "accepted";
    // A resolved change that keeps its content leaves what the changes it
    // holds leave.
    return goes || node.content.every((child) => emptiedBy(child, fateOf));
  }
  const children = childNodes(node);
  return (
    children !== undefined &&
    children.length > 0 &&
    children.every((child) => emptiedBy(child, fateOf))
  );
};

/**
 * Boundaries a seam kept standing beside pending insertions made after the
 * revision they were kept from, once every one of those insertions is
 * accepted: they go into the piece of the cut record they touch, as
 * rejecting that revision after accepting the insertions places them. They
 * are the kept markers beside the blockers naming the blockers' side, or
 * both, as their cut's piece. They stand where they are when no such piece
 * can hold them. `out` is changed in place; whether it changed.
 */
const placeAcceptedSeamKept = ({
  out,
  group,
  fateOf,
  known,
}: {
  out: InlineNode[];
  group: DeferredRemovalGroup;
  fateOf: DeferredRemovalSettlement["fateOf"];
  known: WeakMap<InlineNode, string>;
}): boolean => {
  const blocker = (node: InlineNode | undefined): boolean =>
    node !== undefined &&
    isTrackedWrapper(node) &&
    group.blockers.includes(node.info.id);
  const indices = out.flatMap((node, index) => (blocker(node) ? [index] : []));
  const first = indices.at(0);
  const last = indices.at(-1);
  if (first === undefined || last === undefined) return false;
  /**
   * How many kept markers from `from`, stepping by `step`, name `piece` or
   * both as their cut's piece.
   */
  const namedFrom = (
    from: number,
    step: 1 | -1,
    piece: SourceOwnerSide,
  ): number => {
    const adjacent = out[from - step];
    const holder =
      adjacent !== undefined && isTrackedWrapper(adjacent)
        ? adjacent
        : undefined;
    const toward = step === 1 ? "after" : "before";
    const depth = holder?.resolutionJoins?.[toward] ?? 0;
    const claimsOwn =
      holder !== undefined &&
      holder.resolutionJoins?.plainSides?.includes(toward) === true &&
      depth > 0 &&
      depth < group.depth;
    let records = 0;
    for (let index = from; ; index += step) {
      const node = index < 0 ? undefined : out[index];
      const named = node === undefined ? undefined : keptCutPiece(node);
      if (
        node === undefined ||
        !standsInKeptCut(node) ||
        (named !== piece && named !== "both")
      )
        return records;
      // Leave a named marker to the shallower join in the accepted insertion.
      // The surrounding seam would place it deeper than its recorded edge.
      if (
        claimsOwn &&
        named === piece &&
        keptCutHeldBy(node, { side: piece, id: holder.info.id })
      )
        return records;
      records += 1;
    }
  };
  // The boundaries stand just after the blockers before the seam, or just
  // before those after it.
  const preceding = namedFrom(first - 1, -1, "after");
  const forward = (index: number) => ({
    index,
    records: namedFrom(index, 1, "before"),
  });
  const placed = [
    forward(last + 1),
    { index: first - preceding, records: preceding },
    ...indices.map((index) => forward(index + 1)),
  ].find(
    ({ index, records }) =>
      records > 0 &&
      (blocker(itemBefore(out, index)) || blocker(out.at(index + records))),
  );
  if (placed === undefined) return false;
  const { index: start, records } = placed;
  // The cut's piece across the blockers must stand once they are resolved:
  // with nothing left of it, the cut has one side and they stand beside it,
  // as resolving its emptying first leaves them.
  // Kept markers standing between it and the blockers are no piece.
  const step = start < first ? 1 : -1;
  let farAt = start < first ? last + 1 : first - 1;
  for (let node = out[farAt]; ; node = out[farAt]) {
    if (farAt < 0 || node === undefined || !standsInKeptCut(node)) break;
    farAt += step;
  }
  const far = farAt < 0 ? undefined : out[farAt];
  if (far === undefined || emptiedBy(far, fateOf)) return false;
  // The accepted blocker beside them stays between the pieces. Rejecting the
  // revision after accepting it puts them into the piece only when the
  // blocker's record facing them is alike the piece, or when the blocker's
  // own join there reaches deeper than the cut, so that it continues the
  // record the cut split; otherwise they stand beside it.
  const blockerBefore = blocker(itemBefore(out, start));
  const beside = out.at(blockerBefore ? start - 1 : start + records);
  const piece = out.at(blockerBefore ? start + records : start - 1);
  const edgeRecord =
    beside === undefined
      ? undefined
      : childNodes(beside)?.at(blockerBefore ? -1 : 0);
  const besideJoins =
    beside !== undefined && isTrackedWrapper(beside)
      ? beside.resolutionJoins
      : undefined;
  const ownJoin =
    (blockerBefore ? besideJoins?.after : besideJoins?.before) ?? 0;
  const standing = out.slice(start, start + records);
  // A later insertion joined away from the seam belongs to the far piece.
  // Alike containers across the seam alone cannot claim the earlier marker.
  const joinsAway =
    ownJoin === 0 &&
    beside !== undefined &&
    isTrackedWrapper(beside) &&
    (besideJoins?.[blockerBefore ? "before" : "after"] ?? 0) > group.depth &&
    standing.every(
      (marker) => (keptCutFrom(marker) ?? "") < (beside.info.date ?? ""),
    );
  const continuesPiece =
    ownJoin > group.depth ||
    isStandingBoundary(edgeRecord) ||
    (edgeRecord !== undefined &&
      piece !== undefined &&
      !joinsAway &&
      sameOwnFields(edgeRecord, piece));
  // Blockers on one side of them only, joined to the seam, name both sides
  // of those kept from beyond the record the insertion was made in: they
  // stood in the cut itself, and go into its piece beyond them.
  const stoodInCut =
    ownJoin > 0 &&
    standing.every((node) => keptCutPiece(node) === "both") &&
    !blocker(piece) &&
    piece !== undefined &&
    childNodes(piece) !== undefined &&
    sameOwnFields(far, piece);
  if (!continuesPiece && !stoodInCut) return false;
  const keptFrom = standing
    .flatMap((node) => keptCutFrom(node) ?? [])
    .toSorted()
    .at(0);
  const boundaries = standing.map((node) =>
    withKeptCutPieceConsumed(node, known),
  );
  // A piece still held in a pending removal, or content made after the
  // revision they were kept from, is no piece that takes them.
  const takes = (node: InlineNode | undefined): node is InlineNode =>
    node !== undefined &&
    !blocker(node) &&
    !isStandingBoundary(node) &&
    !(node.type === "deletion" || node.type === "moveFrom") &&
    !(
      isAddedRevision(node) &&
      keptFrom !== undefined &&
      (node.info.date ?? "") > keptFrom
    );
  const after = out.at(start + records);
  const before = itemBefore(out, start);
  const intoAfter = takes(after)
    ? withBoundariesAtEdge(after, boundaries, group.depth, "start")
    : undefined;
  if (intoAfter !== undefined) {
    out.splice(start, records + 1, intoAfter);
    return true;
  }
  const intoBefore = takes(before)
    ? withBoundariesAtEdge(before, boundaries, group.depth, "end")
    : undefined;
  if (intoBefore === undefined) return false;
  out.splice(start - 1, records + 1, intoBefore);
  return true;
};

/** What `resolution` does to each revision. */
const fateIn =
  (resolution: Resolution): DeferredRemovalSettlement["fateOf"] =>
  (id) => {
    if (!resolution.ids.has(id)) return "pending";
    return resolution.decision === REVISION_DECISIONS.ACCEPT
      ? "accepted"
      : "removed";
  };

/** Update an explicit pending seam before removing any of its blocking revisions. */
const prepareDeferredRemovals = (
  nodes: readonly InlineNode[],
  resolution: Resolution,
): readonly InlineNode[] =>
  settleDeferredRemovals(nodes, {
    deferredOnlyRemovals: resolution.deferredOnlyRemovals,
    known: resolution.relocated.nodes,
    fateOf: fateIn(resolution),
  });

type CutEdges = { first?: number; last?: number };
/** A handoff waiting for the record `levels` above the list to be emptied. */
type EnclosingHandoff = { levels: number; transfer: RetainedIdentity };

type ResolvedList = {
  nodes: InlineNode[];
  changed: boolean;
  edges?: CutEdges;
  /** Handoffs naming records above this list. */
  enclosing?: EnclosingHandoff[];
};

/** Comment ids whose complete range belongs to selected content being removed. */
const removedCommentRangeIds = (
  nodes: readonly InlineNode[],
  resolution: Resolution,
): ReadonlySet<number> => {
  const ids = new Set<number>();
  const visit = (
    items: readonly InlineNode[],
    removedWithAncestor = false,
  ): void => {
    for (const node of items) {
      const removedHere =
        removedWithAncestor ||
        (isTrackedWrapper(node) &&
          resolution.ids.has(node.info.id) &&
          removesContent(node, resolution.decision));
      if (isTrackedWrapper(node) && resolution.ids.has(node.info.id)) {
        if (removesContent(node, resolution.decision)) {
          const starts = new Set<number>();
          const ends = new Set<number>();
          const scan = (children: readonly InlineNode[]): void => {
            for (const child of children) {
              if (child.type === "commentRangeStart") starts.add(child.id);
              if (child.type === "commentRangeEnd") ends.add(child.id);
              scan(childNodes(child) ?? []);
            }
          };
          scan(node.content);
          for (const id of starts) if (ends.has(id)) ids.add(id);
        }
      }
      visit(childNodes(node) ?? [], removedHere);
    }
  };
  visit(nodes);
  return ids;
};

const withoutCommentAnchors = (
  nodes: readonly InlineNode[],
  removedIds: ReadonlySet<number>,
): readonly InlineNode[] => {
  if (removedIds.size === 0) return nodes;
  return nodes.flatMap((node) => {
    if (
      (node.type === "commentRangeStart" || node.type === "commentRangeEnd") &&
      removedIds.has(node.id)
    )
      return [];
    const children = childNodes(node);
    if (children === undefined) return [node];
    const filtered = withoutCommentAnchors(children, removedIds);
    return [filtered === children ? node : rebuildNode(node, filtered)];
  });
};

/**
 * A list with its tracked changes resolved. Where a change was resolved,
 * the records left meeting are merged as far as they are alike.
 */
/** The records a resolution emptied, with the edges closed to their fold. */
const emptiedIn = (resolution: Resolution): Emptied => ({
  has: (node) => resolution.emptied.has(node),
  closed: resolution.closedEmptied,
});

/** What a resolution knows about `from`, now about `to`, its rebuilt copy. */
const carryResolutionState = (
  resolution: Resolution,
  from: InlineNode,
  to: InlineNode,
): void => {
  const edges = resolution.cutEdges.get(from);
  if (edges !== undefined) resolution.cutEdges.set(to, edges);
  if (resolution.emptied.has(from)) resolution.emptied.add(to);
  for (const side of ["before", "after"] as const)
    if (resolution.closedEmptied[side].has(from))
      resolution.closedEmptied[side].add(to);
  if (resolution.acceptedClosed.first.has(from))
    resolution.acceptedClosed.first.add(to);
  if (resolution.acceptedClosed.last.has(from))
    resolution.acceptedClosed.last.add(to);
};

type SourceOwnerSide = "before" | "after";

/**
 * How deep `joins` join the record on `side`: a join on a side closed to
 * records (`plainSides`) takes only the kept boundaries that name it.
 */
const recordJoin = (
  joins: NonNullable<TrackedWrapper["resolutionJoins"]>,
  side: SourceOwnerSide,
): number => (joins.plainSides?.includes(side) === true ? 0 : joins[side]);

/**
 * Whether a join of `joins` is one a seam recorded by a change made before
 * its holder handed it: that change's join keeps the markers standing at the
 * seam, where content made inside the record takes them otherwise.
 */
const joinHandedFromOlder = (
  joins: NonNullable<TrackedWrapper["resolutionJoins"]>,
): boolean =>
  joins.handedFrom?.before === "older" || joins.handedFrom?.after === "older";

/**
 * `node`, a pending removal whose content holds the piece kept markers on
 * `side` of it name, joined to them `depth` levels deep: rejecting it keeps
 * that piece, which takes them as deep as the content they were kept from
 * was made inside it.
 */
const withRemovalJoinToward = (
  node: InlineNode,
  side: SourceOwnerSide,
  depth: number,
): InlineNode => {
  if (depth === 0 || !isRemovedRevisionNode(node)) return node;
  const joins = node.resolutionJoins ?? { before: 0, after: 0, remove: 0 };
  if (joins[side] >= depth) return node;
  return withJoins(node, sideJoin(side, depth));
};

/**
 * A recorded join on one side identifies the surviving piece of this cut, as
 * does a removal cut that meets no piece on its other side (see
 * {@link withPayloadEdgesClosed}).
 */
const oneSidedKeptPiece = (
  joins: TrackedWrapper["resolutionJoins"],
): SourceOwnerSide | undefined => {
  if (joins === undefined) return undefined;
  const before = recordJoin(joins, "before");
  const after = recordJoin(joins, "after");
  if (before === 0 && after > 0) return "after";
  if (after === 0 && before > 0) return "before";
  const plain = joins.plainSides ?? [];
  if (joins.remove === 0 || plain.length !== 1) return undefined;
  return plain.includes("after") ? "before" : "after";
};

/**
 * Whether the join of `node` on `side` is the one a seam waiting on it handed
 * it, as part of the piece on its other side, and not one it was made with.
 */
const holdsSeamJoin = (node: TrackedWrapper, side: SourceOwnerSide): boolean =>
  node.resolutionJoins?.deferredRemove?.some(
    ({ depth, edge, handedSide }) =>
      edge === undefined &&
      depth === node.resolutionJoins?.[side] &&
      handedSide === side,
  ) === true;

/**
 * The content an accepted insertion leaves, with a pending change at an edge
 * the insertion joins to nothing marked as meeting no piece there when its
 * removal cut records levels: the change was made inside the content, where
 * nothing stood beyond that edge, so its cut stops there. Removing it later
 * joins nothing across the edge and keeps its boundaries in the piece on its
 * other side, as removing it before the acceptance does.
 */
const withPayloadEdgesClosed = (
  content: readonly InlineNode[],
  joins: TrackedWrapper["resolutionJoins"],
  resolution: Resolution,
): readonly InlineNode[] => {
  if (joins === undefined) return content;
  const closed = (
    node: InlineNode | undefined,
    side: SourceOwnerSide,
  ): InlineNode | undefined => {
    if (
      node === undefined ||
      !isTrackedWrapper(node) ||
      resolution.ids.has(node.info.id) ||
      node.resolutionJoins === undefined ||
      node.resolutionJoins.remove === 0 ||
      node.resolutionJoins.plainSides?.includes(side) === true
    )
      return undefined;
    return withPlainSide(node, side);
  };
  let out: InlineNode[] | undefined;
  const first =
    joins.openSides?.includes("before") !== true &&
    recordJoin(joins, "before") === 0
      ? closed(content.at(0), "before")
      : undefined;
  if (first !== undefined) {
    out = [...content];
    out[0] = first;
  }
  const lastAt = content.length - 1;
  const last =
    joins.openSides?.includes("after") !== true &&
    recordJoin(joins, "after") === 0
      ? closed((out ?? content).at(lastAt), "after")
      : undefined;
  if (last !== undefined) {
    out ??= [...content];
    out[lastAt] = last;
  }
  return out ?? content;
};
type SourceOwnerRoute = { owner: SourceOwner; depth: number };
type SourceOwnerRoutes = Record<SourceOwnerSide, SourceOwnerRoute | undefined>;
type SourceOwnerState =
  | { type: "source" }
  | { type: "merged"; into: SourceOwner }
  | {
      type: "removed";
      routes: SourceOwnerRoutes;
      /** The occurrences either side as the list held them, never rerouted. */
      adjacent: Record<SourceOwnerSide, SourceOwner | undefined>;
    };
type SourceOwner = { state: SourceOwnerState };
/** A record in a resolved list and the source occurrence it came from. */
type SourceOccurrence = {
  node: InlineNode;
  owner: SourceOwner | undefined;
  /**
   * The record the list held before this resolution: for content a resolved
   * wrapper left in its place, that wrapper.
   */
  source?: InlineNode;
  /** Content of an added revision this resolution accepts: new, not source. */
  payload?: true;
};

/**
 * A deep join recorded on the text cannot identify an authored empty
 * container across it. A resolved insertion that held an empty piece can
 * still identify it by its own facing join.
 */
const emptyBesideAcceptedContent = (
  empty: SourceOccurrence | undefined,
  payload: SourceOccurrence | undefined,
  facing: SourceOwnerSide,
  resolution: Resolution,
): boolean => {
  if (
    empty === undefined ||
    !isEmptyContainer(empty.node) ||
    resolution.emptied.has(empty.node)
  )
    return false;
  const piece = empty.source;
  if (
    piece !== undefined &&
    isTrackedWrapper(piece) &&
    (piece.resolutionJoins?.[facing] ?? 0) > 0
  )
    return false;
  const added = payload?.source;
  if (added === undefined || !isAddedRevision(added)) return false;
  const content =
    facing === "after" ? added.content.at(0) : added.content.at(-1);
  return content !== undefined && !isEmptyContainer(content);
};

/** `node` in the place of `occurrence`, from the same source. */
const occurrenceOf = (
  node: InlineNode,
  occurrence: SourceOccurrence | undefined,
): SourceOccurrence => ({
  node,
  owner: occurrence?.owner,
  ...(occurrence?.source !== undefined && { source: occurrence.source }),
  ...(occurrence?.payload === true && { payload: true as const }),
});

const sourceOwnerRoot = (owner: SourceOwner): SourceOwner => {
  let root = owner;
  while (root.state.type === "merged") {
    root = root.state.into;
  }
  let current = owner;
  while (current.state.type === "merged") {
    const next = current.state.into;
    current.state = { type: "merged", into: root };
    current = next;
  }
  return root;
};

const sourceOwnerDepthAt = ({
  owner,
  source,
  side,
  depth,
}: {
  owner: SourceOwner | undefined;
  source: SourceOwner | undefined;
  side: SourceOwnerSide;
  depth: number;
}): number | undefined => {
  if (owner === undefined || source === undefined) return undefined;
  const ownerRoot = sourceOwnerRoot(owner);
  const visited = new Set<SourceOwner>();
  let current: SourceOwner | undefined = source;
  const path: { owner: SourceOwner; depth: number }[] = [];
  const compress = (target: SourceOwner): number => {
    let routeDepth = Number.POSITIVE_INFINITY;
    for (const entry of path.toReversed()) {
      routeDepth = Math.min(routeDepth, entry.depth);
      if (entry.owner.state.type !== "removed")
        panic("Only removed source owners have directional routes.");
      entry.owner.state.routes[side] = { owner: target, depth: routeDepth };
    }
    return routeDepth;
  };
  while (current !== undefined) {
    if (visited.has(current))
      panic("Directional source-owner routes are acyclic.");
    if (sourceOwnerRoot(current) === ownerRoot) {
      return Math.min(depth, compress(current));
    }
    visited.add(current);
    if (current.state.type !== "removed") {
      compress(current);
      return undefined;
    }
    const route: SourceOwnerRoute | undefined = current.state.routes[side];
    if (route === undefined) {
      compress(current);
      return undefined;
    }
    // A removed occurrence between two others the resolution removes was cut
    // into content that goes with it; its depth measured that content, not
    // the content the route reaches, so it does not limit the route.
    const { adjacent } = current.state;
    const enclosed =
      adjacent.before?.state.type === "removed" &&
      adjacent.after?.state.type === "removed";
    path.push({
      owner: current,
      depth: enclosed ? Number.POSITIVE_INFINITY : route.depth,
    });
    current = route.owner;
  }
  return undefined;
};

/** The record `node` holds at `edge`, past tracked changes. */
const recordAt = (
  node: InlineNode | undefined,
  edge: "start" | "end",
): InlineNode | undefined => {
  let record = node;
  while (record !== undefined && isTrackedWrapper(record))
    record = edge === "start" ? record.content.at(0) : record.content.at(-1);
  return record;
};

/**
 * Whether `node`, a pending insertion joined to nothing on either side,
 * holds at `edge` a container alike to the record `piece` holds facing it:
 * new content made beside the record `piece` is a piece of, not inside it.
 * A join of that record handed to it would merge its container into the
 * piece, which resolving both at once does not.
 */
const besideAlikeRecord = (
  node: InlineNode | undefined,
  edge: "start" | "end",
  piece: InlineNode | undefined,
): boolean =>
  node !== undefined &&
  isTrackedWrapper(node) &&
  isAddedRevision(node) &&
  node.resolutionJoins !== undefined &&
  node.resolutionJoins.before === 0 &&
  node.resolutionJoins.after === 0 &&
  sameKeptContainer(
    recordAt(piece, edge === "start" ? "end" : "start"),
    recordAt(node, edge),
  );

/**
 * Whether `node` holds at its `side` edge a container alike to the record
 * `across` holds facing it: a piece of that record, its join there its own
 * cut, not one handed to content made beside the record.
 */
const alikeAcross = (
  node: InlineNode,
  side: SourceOwnerSide,
  across: InlineNode | undefined,
): boolean =>
  sameKeptContainer(
    recordAt(across, side === "before" ? "end" : "start"),
    recordAt(node, side === "before" ? "start" : "end"),
  );

const sameKeptContainer = (
  left: InlineNode | undefined,
  right: InlineNode | undefined,
): boolean =>
  left !== undefined &&
  right !== undefined &&
  childNodes(left) !== undefined &&
  !isTrackedWrapper(left) &&
  sameOwnFields(left, right);

/** Two tracked changes of one kind, author and date: pieces of one change. */
const sameStamp = (left: TrackedWrapper, right: TrackedWrapper): boolean =>
  left.type === right.type &&
  structurallyEqual({ ...left.info, id: 0 }, { ...right.info, id: 0 });

/** Every tracked change in `nodes`, at any depth. */
const trackedWithin = (nodes: readonly InlineNode[]): TrackedWrapper[] =>
  nodes.flatMap((node) => [
    ...(isTrackedWrapper(node) ? [node] : []),
    ...trackedWithin(childNodes(node) ?? []),
  ]);

type DeferredRemovalGroup = NonNullable<
  NonNullable<TrackedWrapper["resolutionJoins"]>["deferredRemove"]
>[number];

/** Whether a change can hold a deferred seam: see {@link seamHolderIds}. */
const canHoldSeam = (node: TrackedWrapper): boolean =>
  node.resolutionJoins !== undefined;

/**
 * The ids of the pending changes in `nodes`, at any depth, that can hold a
 * deferred seam: the only records a deferred seam may name as its blockers.
 * An insertion holds one it stands in; a deletion or move source holds one at
 * the edge where a piece it holds meets the seam.
 */
const seamHolderIds = (nodes: readonly InlineNode[]): Set<number> =>
  new Set(
    trackedWithin(nodes).flatMap((node) =>
      canHoldSeam(node) ? [node.info.id] : [],
    ),
  );

const holdsUsableJoins = (
  node: InlineNode,
  isHeld: (id: number) => boolean,
): boolean =>
  validRetainedIdentities(node) &&
  (!isTrackedWrapper(node) ||
    ((node.resolutionJoins?.acceptance === undefined ||
      node.resolutionJoins.acceptance ===
        INSERTION_SEAM_POLICIES.MERGE_PLAIN_RUNS) &&
      (node.resolutionJoins?.deferredRemove === undefined ||
        node.resolutionJoins.deferredRemove.every((group) =>
          group.blockers.every(isHeld),
        ))));

/**
 * Drop the resolution joins in one story's paragraphs that no resolution could
 * use: they name records or seams the story does not hold. A file edited or
 * damaged elsewhere may carry them; the change each annotated stays and
 * resolves as one without joins. Returns how many were dropped.
 *
 * Changes the records in place: for a reader, before it hands the document on.
 */
export const dropUnusableResolutionJoins = (
  paragraphs: readonly Paragraph[],
): number => {
  const carriers = trackedWithin(
    paragraphs.flatMap(({ content }) => content),
  ).filter(({ resolutionJoins }) => resolutionJoins !== undefined);
  // How many carriers hold a seam under each id, and which name it a blocker.
  const holders = new Map<number, number>();
  const dependents = new Map<number, TrackedWrapper[]>();
  for (const node of carriers) {
    if (canHoldSeam(node))
      holders.set(node.info.id, (holders.get(node.info.id) ?? 0) + 1);
    for (const { blockers } of node.resolutionJoins?.deferredRemove ?? [])
      for (const id of blockers) {
        const named = dependents.get(id);
        if (named === undefined) dependents.set(id, [node]);
        else named.push(node);
      }
  }
  const unusable = carriers.filter(
    (node) => !holdsUsableJoins(node, (id) => holders.has(id)),
  );
  let dropped = 0;
  for (let node = unusable.pop(); node !== undefined; node = unusable.pop()) {
    if (node.resolutionJoins === undefined) continue;
    const held = canHoldSeam(node) ? holders.get(node.info.id) : undefined;
    delete node.resolutionJoins;
    dropped += 1;
    if (held === undefined) continue;
    // A change without joins holds no seam, so the last one to go under an id
    // leaves every change that names it naming nobody.
    holders.set(node.info.id, held - 1);
    if (held !== 1) continue;
    for (const named of dependents.get(node.info.id) ?? [])
      unusable.push(named);
  }
  return dropped;
};

/**
 * The ids a seam join retires, each with the id that takes its place: where
 * `left` and `right` met as `merged`, a tracked piece on the right's facing
 * edge merged into the left's piece at its level, whose id the merge kept.
 */
const rejoinedPieceIds = ({
  left,
  right,
  merged,
}: {
  left: InlineNode;
  right: InlineNode;
  merged: readonly InlineNode[];
}): [number, number][] => {
  const kept = new Set(trackedWithin(merged).map((node) => node.info.id));
  const leftChain = edgeChain(left, "end");
  return edgeChain(right, "start").flatMap((piece, level) => {
    const into = leftChain.at(level);
    return isTrackedWrapper(piece) &&
      into !== undefined &&
      isTrackedWrapper(into) &&
      piece.info.id !== into.info.id &&
      !kept.has(piece.info.id) &&
      kept.has(into.info.id)
      ? [[piece.info.id, into.info.id]]
      : [];
  });
};

/**
 * `nodes` once seam joins retired the ids `retired` maps to the ids that took
 * their place: a deferred seam naming a retired piece names the piece it
 * merged into, as the validation of a later resolution reads blockers. A
 * piece merged into a record that can hold no seam blocks none.
 */
const withRejoinedBlockers = ({
  nodes,
  retired,
  resolution,
}: {
  nodes: readonly InlineNode[];
  retired: ReadonlyMap<number, number>;
  resolution?: Resolution;
}): InlineNode[] => {
  const successor = (id: number): number => {
    let current = id;
    for (let next = retired.get(current); next !== undefined;) {
      current = next;
      next = retired.get(current);
    }
    return current;
  };
  const holders = seamHolderIds(nodes);
  const renamed = (
    groups: readonly DeferredRemovalGroup[],
  ): DeferredRemovalGroup[] =>
    groups.flatMap((group) => {
      const blockers = [
        ...new Set(
          group.blockers.flatMap((id) => {
            const into = successor(id);
            return into === id || holders.has(into) ? [into] : [];
          }),
        ),
      ];
      return blockers.length === 0 ? [] : [{ ...group, blockers }];
    });
  const rewrite = (node: InlineNode): InlineNode => {
    const children = childNodes(node);
    const rewritten = children?.map(rewrite);
    let next =
      rewritten === undefined ||
      rewritten.every((child, index) => child === children?.at(index))
        ? node
        : rebuildNode(node, rewritten);
    if (isTrackedWrapper(next) && next.resolutionJoins !== undefined) {
      const own = next.resolutionJoins.deferredRemove ?? [];
      const held = canonicalDeferredGroups(renamed(own));
      if (!structurallyEqual(held, own)) {
        const joins = Object.assign({}, next.resolutionJoins);
        delete joins.deferredRemove;
        if (held.length > 0) joins.deferredRemove = held;
        next = Object.assign({}, next, { resolutionJoins: joins });
      }
    }
    if (children === undefined)
      next = withKeptCutHoldersRenamed(next, successor);
    if (next !== node && resolution !== undefined)
      carryResolutionState(resolution, node, next);
    return next;
  };
  return nodes.map(rewrite);
};

type CutReach = {
  /** The cut's levels that stay once the resolution is done. */
  levels: number;
  /** Records each side's edge goes through to the deepest level that stays. */
  before: number;
  after: number;
  /** One edge passes through a deletion or move source this rejection lifts. */
  liftedRemoval?: true;
  /**
   * Set where it ends at pieces of one change the resolution removes, or at
   * a removed change that was all its container held.
   */
  gone?: true;
};

/**
 * Two records meeting at a cut recorded `depth` levels deep, folded as
 * {@link foldAtSeam} folds an emptied piece into the piece across from it.
 * The cut split the containers on its facing edges down to that depth, so
 * one of them holding nothing is a piece a rejection emptied: this
 * resolution (one `emptied` holds) or an earlier one, which left it beside
 * the change that cut it. Read from the pieces themselves rather than from
 * the resolution that emptied them, the fold is the same whichever pass
 * emptied the piece, so rejecting a run's revisions at once and in any order
 * leave the same records.
 */
const foldAtCut = ({
  left,
  right,
  depth,
  emptied,
}: {
  left: InlineNode;
  right: InlineNode;
  depth: number;
  emptied: Emptied;
}): InlineNode[] => {
  const pieces = new Set<InlineNode>();
  const before = edgeChain(left, "end");
  const after = edgeChain(right, "start");
  for (let level = 0; level < depth; level += 1) {
    const near = before.at(level);
    const far = after.at(level);
    if (near === undefined || far === undefined || near.type === "run") break;
    const nearChildren = childNodes(near);
    const farChildren = childNodes(far);
    if (
      nearChildren === undefined ||
      farChildren === undefined ||
      !sameOwnFields(near, far)
    )
      break;
    if (nearChildren.length === 0) pieces.add(near);
    if (farChildren.length === 0) pieces.add(far);
  }
  return foldAtSeam(left, right, {
    ...emptied,
    has: (node) => emptied.has(node) || pieces.has(node),
  });
};

/**
 * Where a cut recorded `depth` levels deep reaches, once `resolution` is
 * done, into the records either side of it, given as the chains of records
 * at their edges facing the cut, as the list held them before the
 * resolution. The levels a cut counts are the containers it split: their
 * pieces stand on both sides of it and are alike, as the pieces a join
 * merges are, a tracked change's pieces sharing its kind, author and date.
 * The reach ends where the two sides differ. A tracked change on one side
 * only came
 * after the cut, or never held it, and is no level of it; nor is one that
 * also holds a piece of `spanning`, the content that made the cut, as a
 * deletion made over the cut does. Such a change this resolution removes
 * with its content is read past: the record beside it inside the same
 * container meets the cut once it is gone. So the reach is the same whichever
 * changes earlier resolutions removed and whichever later edits wrapped a
 * piece: a cut level the resolution resolves away leaves its content a level
 * up, and one whose content goes takes the position with it.
 */
const cutReach = ({
  before,
  after,
  depth,
  spanning,
  resolution,
}: {
  before: readonly InlineNode[];
  after: readonly InlineNode[];
  depth: number;
  spanning: readonly TrackedWrapper[];
  resolution: Resolution;
}): CutReach => {
  const reach: CutReach = { levels: depth, before: 0, after: 0 };
  const open = { before: true, after: true };
  const chains = { before: [...before], after: [...after] };
  /**
   * Reads one side's edge past a tracked change there that no record across
   * from it matches and this resolution removes with its content: the
   * record it stood in front of is what then meets the cut. Whether
   * resolved at once or before the cut's own change, the cut reaches the
   * same records.
   */
  const pastRemoved = (side: "before" | "after", index: number): boolean => {
    const node = chains[side][index];
    if (
      node === undefined ||
      !isTrackedWrapper(node) ||
      !resolution.ids.has(node.info.id) ||
      !removesContent(node, resolution.decision)
    )
      return false;
    const chain = edgeChainPastRemoved(
      chains[side],
      index,
      side === "before" ? "end" : "start",
    );
    if (chain === undefined) {
      // Removed as all its container held, it empties a piece that folds
      // into the piece beyond: the cut goes on into the record it meets.
      const parent = chains[side][index - 1];
      if (parent !== undefined && childNodes(parent)?.length === 1)
        reach.gone = true;
      return false;
    }
    chains[side] = chain;
    return true;
  };
  /** How a record on one side's edge counts once the resolution is done. */
  const pass = (
    side: "before" | "after",
    node: InlineNode,
  ): "stays" | "lifted" | "gone" => {
    if (isTrackedWrapper(node) && resolution.ids.has(node.info.id)) {
      if (!removesContent(node, resolution.decision)) {
        if (isRemovedRevisionNode(node)) reach.liftedRemoval = true;
        return "lifted";
      }
      open[side] = false;
      return "gone";
    }
    if (open[side]) reach[side] += 1;
    return "stays";
  };
  let nearIndex = 0;
  let farIndex = 0;
  let counted = 0;
  let staying = 0;
  while (counted < depth) {
    const near = chains.before[nearIndex];
    const far = chains.after[farIndex];
    if (near === undefined || far === undefined) break;
    const piecesOfOne =
      isTrackedWrapper(near) && isTrackedWrapper(far)
        ? sameStamp(near, far) &&
          !spanning.some((change) => sameStamp(change, near))
        : !isTrackedWrapper(near) &&
          !isTrackedWrapper(far) &&
          childNodes(near) !== undefined &&
          childNodes(far) !== undefined &&
          sameOwnFields(near, far);
    if (!piecesOfOne && isTrackedWrapper(near)) {
      if (pastRemoved("before", nearIndex)) continue;
      pass("before", near);
      nearIndex += 1;
      continue;
    }
    if (!piecesOfOne && isTrackedWrapper(far)) {
      if (pastRemoved("after", farIndex)) continue;
      pass("after", far);
      farIndex += 1;
      continue;
    }
    if (!piecesOfOne) break;
    // Pieces of one deletion going with their content, one of them joined to
    // the record beyond it: that record holds the cut's piece on its side,
    // as it does when that piece's removal is resolved first.
    const joinedBeyond = (side: "before" | "after"): boolean => {
      const node = side === "before" ? near : far;
      return (
        isTrackedWrapper(node) &&
        isRemovedRevisionNode(node) &&
        resolution.ids.has(node.info.id) &&
        removesContent(node, resolution.decision) &&
        (node.resolutionJoins?.[side] ?? 0) > 0
      );
    };
    if (joinedBeyond("after") && pastRemoved("after", farIndex)) {
      pass("before", near);
      nearIndex += 1;
      continue;
    }
    if (joinedBeyond("before") && pastRemoved("before", nearIndex)) {
      pass("after", far);
      farIndex += 1;
      continue;
    }
    counted += 1;
    const outcome = pass("before", near);
    pass("after", far);
    if (outcome === "gone") {
      reach.gone = true;
      reach.levels = staying;
      break;
    }
    if (outcome === "lifted") reach.levels -= 1;
    else staying += 1;
    nearIndex += 1;
    farIndex += 1;
  }
  return reach;
};

/**
 * Each kept marker of `pending` whose run the changes `resolution` removes
 * with their content leave with no record on one side, with the sides that
 * go. A piece named on a side that goes is consumed with the change that
 * took the seam: removing those changes with the revision the markers were
 * kept from, or after it, records the same cut.
 */
const keptRunsEmptiedBeside = (
  pending: readonly InlineNode[],
  resolution: Resolution,
): Map<InlineNode, KeptRunSides> => {
  const runs = new Map<InlineNode, KeptRunSides>();
  const resolved = (node: InlineNode | undefined): boolean =>
    node !== undefined &&
    isTrackedWrapper(node) &&
    resolution.ids.has(node.info.id);
  const inRun = (node: InlineNode | undefined): node is InlineNode =>
    node !== undefined && standsInKeptCut(node) && !resolved(node);
  const goes = (node: InlineNode | undefined): boolean =>
    node !== undefined &&
    resolved(node) &&
    isTrackedWrapper(node) &&
    !standsInKeptCut(node) &&
    removesContent(node, resolution.decision);
  let start = 0;
  while (start < pending.length) {
    if (!inRun(pending[start])) {
      start += 1;
      continue;
    }
    let end = start + 1;
    while (inRun(pending[end])) end += 1;
    let beforeAt = start - 1;
    while (goes(pending[beforeAt])) beforeAt -= 1;
    let afterAt = end;
    while (goes(pending[afterAt])) afterAt += 1;
    const gone = { before: beforeAt < start - 1, after: afterAt > end };
    if (
      (gone.before && beforeAt < 0) ||
      (gone.after && afterAt >= pending.length)
    )
      for (const node of pending.slice(start, end)) runs.set(node, gone);
    start = end;
  }
  return runs;
};

type ResolveListOptions = {
  nodes: readonly InlineNode[];
  resolution: Resolution;
  path: readonly number[];
};

/** Joins that record only where a piece meets its neighbours. */
const PLAIN_JOIN_FIELDS: ReadonlySet<string> = new Set([
  "before",
  "after",
  "remove",
  "handedFrom",
]);

/**
 * `nodes` with the pieces of one rejected insertion met again where only
 * kept markers stand between them: two pieces of one change, each joined to
 * the other, that this resolution removes. The markers stand in the record
 * the pieces form (they never go inside a pending change, so they waited
 * beside its pieces); removing the pieces as one keeps them as that
 * record's own, so they land where rejecting it before the cut between its
 * pieces lands them. So do pieces with only content made inside them and
 * keeping nothing between them, where this resolution removes it too:
 * removing that content first meets them as deep as it cut them.
 */
const withRemovedPiecesMet = (
  nodes: readonly InlineNode[],
  resolution: Resolution,
): readonly InlineNode[] => {
  if (resolution.decision !== REVISION_DECISIONS.REJECT) return nodes;
  const plainPiece = (node: InlineNode | undefined): node is TrackedWrapper =>
    node !== undefined &&
    isTrackedWrapper(node) &&
    isAddedRevision(node) &&
    node.resolutionJoins !== undefined &&
    node.resolutionJoins.remove === 0 &&
    Object.keys(node.resolutionJoins).every((key) =>
      PLAIN_JOIN_FIELDS.has(key),
    ) &&
    // Positions inside it stay as recorded: it holds no other change.
    trackedWithin(node.content).length === 0;
  const removedPiece = (node: InlineNode | undefined): node is TrackedWrapper =>
    plainPiece(node) && resolution.ids.has(node.info.id);
  let out: InlineNode[] | undefined;
  let index = 0;
  const source = (): readonly InlineNode[] => out ?? nodes;
  /** How deep `node`, made inside `piece` and keeping nothing, cut it. */
  const emptyCutInside = (
    node: InlineNode | undefined,
    piece: TrackedWrapper,
  ): number =>
    node !== undefined &&
    isTrackedWrapper(node) &&
    isAddedRevision(node) &&
    resolution.ids.has(node.info.id) &&
    (node.info.date ?? "") > (piece.info.date ?? "") &&
    Object.keys(node.resolutionJoins ?? {}).every((key) =>
      PLAIN_JOIN_FIELDS.has(key),
    ) &&
    trackedWithin(node.content).length === 0 &&
    paragraphRemains(node.content).length === 0
      ? (node.resolutionJoins?.remove ?? 0)
      : 0;
  while (index < source().length) {
    const first = source()[index];
    const next = source()[index + 1];
    if (
      first === undefined ||
      !isAddedRevision(first) ||
      (!resolution.ids.has(first.info.id) &&
        (next === undefined ||
          !isAddedRevision(next) ||
          !resolution.ids.has(next.info.id))) ||
      !plainPiece(first)
    ) {
      index += 1;
      continue;
    }
    const across = source()[index + 2];
    const cut = emptyCutInside(next, first);
    // A later insertion can split the cut itself. If the middle record has
    // already been accepted, the two halves of the cut disappear around it.
    // Hand the surviving record's join to the outer pieces as if the halves
    // had been rejected before accepting the record.
    if (cut > 1) {
      let center = index + 2;
      while (emptyCutInside(source()[center], first) === cut) center += 1;
      const middle = source()[center];
      let right = center + 1;
      let at = center - 1;
      while (at > index) {
        const before = source()[at];
        const after = source()[right];
        if (
          before === undefined ||
          after === undefined ||
          !isTrackedWrapper(before) ||
          !isTrackedWrapper(after) ||
          !sameStamp(before, after) ||
          emptyCutInside(after, first) !== cut
        )
          break;
        at -= 1;
        right += 1;
      }
      const last = source()[right];
      if (
        at === index &&
        middle !== undefined &&
        !isTrackedWrapper(middle) &&
        plainPiece(last) &&
        sameStamp(first, last) &&
        alikeDepth(first.content.at(-1), middle) >= cut - 1 &&
        alikeDepth(middle, last.content.at(0)) >= cut - 1 &&
        trackedWithin([middle]).length === 0
      ) {
        const before = handJoin({
          node: first,
          side: "after",
          depth: cut,
          origin: "later",
        }).node;
        const after = handJoin({
          node: last,
          side: "before",
          depth: cut,
          origin: "later",
        }).node;
        carryResolutionState(resolution, first, before);
        carryResolutionState(resolution, last, after);
        out ??= [...nodes];
        out.splice(index, right - index + 1, before, middle, after);
        index += 2;
        continue;
      }
    }
    if (!resolution.ids.has(first.info.id)) {
      index += 1;
      continue;
    }
    if (cut > 0 && removedPiece(across) && sameStamp(first, across)) {
      const content =
        mergeLists(first.content, across.content, cut - 1, {
          mode: "asFarAsAlike",
        }) ?? panic("An as-far-as-alike merge always returns its records.");
      const met = Object.assign({}, rebuildNode(first, content), {
        resolutionJoins: {
          before: first.resolutionJoins?.before ?? 0,
          after: across.resolutionJoins?.after ?? 0,
          remove: 0,
        },
      });
      carryResolutionState(resolution, first, met);
      out ??= [...nodes];
      out.splice(index, 3, met);
      continue;
    }
    if ((first.resolutionJoins?.after ?? 0) === 0) {
      index += 1;
      continue;
    }
    const keptAt = (at: number): boolean => {
      const node = source()[at];
      return node !== undefined && standsInKeptCut(node);
    };
    let end = index + 1;
    while (keptAt(end)) end += 1;
    const second = source()[end];
    if (
      !removedPiece(second) ||
      (second.resolutionJoins?.before ?? 0) === 0 ||
      !sameStamp(first, second)
    ) {
      index += 1;
      continue;
    }
    // The pieces' records meet as deep as each joins the other, the markers
    // inside the record they form.
    const depth =
      Math.min(
        first.resolutionJoins?.after ?? 0,
        second.resolutionJoins?.before ?? 0,
      ) - 1;
    // The pieces their cut waited on go: the markers keep no piece of it, so
    // removing the record they now stand in records the cut removing them
    // with the revision they were kept from leaves.
    const markers = source()
      .slice(index + 1, end)
      .map((node) =>
        withKeptCutBesideRemoved(node, {
          gone: { before: true, after: true },
          known: resolution.relocated.nodes,
        }),
      );
    const seam = withSeamBoundariesInside({
      left: first.content,
      right: [...markers, ...second.content],
      depth,
    });
    const content =
      mergeLists(seam.left, seam.right, depth, { mode: "asFarAsAlike" }) ??
      panic("An as-far-as-alike merge always returns its records.");
    const met = Object.assign({}, rebuildNode(first, content), {
      resolutionJoins: {
        before: first.resolutionJoins?.before ?? 0,
        after: second.resolutionJoins?.after ?? 0,
        remove: 0,
      },
    });
    carryResolutionState(resolution, first, met);
    out ??= [...nodes];
    out.splice(index, end - index + 1, met);
  }
  return out ?? nodes;
};

/**
 * Payload pieces on both sides of an opened pasted seam, merged before their
 * accepted wrappers disappear. The carried join depth places any standing
 * range boundaries inside the container it rejoins, as accepting the pasted
 * break before the copied cut does.
 */
const withAcceptedOpenSeams = (
  nodes: readonly InlineNode[],
  resolution: Resolution,
): readonly InlineNode[] => {
  if (resolution.decision !== REVISION_DECISIONS.ACCEPT) return nodes;
  let opened: InlineNode[] | undefined;
  for (let index = 0; index + 1 < nodes.length; index += 1) {
    const current = opened ?? nodes;
    const left = current[index];
    const right = current[index + 1];
    if (
      left === undefined ||
      right === undefined ||
      !isAddedRevision(left) ||
      !isAddedRevision(right) ||
      !isTrackedWrapper(left) ||
      !isTrackedWrapper(right) ||
      !resolution.ids.has(left.info.id) ||
      !resolution.ids.has(right.info.id) ||
      left.resolutionJoins?.openSides?.includes("after") !== true ||
      right.resolutionJoins?.openSides?.includes("before") !== true
    )
      continue;
    const depth = Math.min(
      left.resolutionJoins.after,
      right.resolutionJoins.before,
    );
    if (depth === 0) continue;
    const seam = withSeamBoundariesInside({
      left: left.content,
      right: right.content,
      depth,
    });
    const merged = mergeLists(seam.left, seam.right, depth, {
      mode: "asFarAsAlike",
    });
    if (merged === undefined) continue;
    opened ??= [...nodes];
    const rebuiltLeft = rebuildNode(left, merged);
    const rebuiltRight = rebuildNode(right, []);
    carryResolutionState(resolution, left, rebuiltLeft);
    carryResolutionState(resolution, right, rebuiltRight);
    opened[index] = rebuiltLeft;
    opened[index + 1] = rebuiltRight;
  }
  return opened ?? nodes;
};

/** The join a pending added neighbour `across` records facing `side`. */
const pendingJoinFacing = (
  across: InlineNode | undefined,
  side: SourceOwnerSide,
  resolution: Resolution,
): number =>
  across !== undefined &&
  isTrackedWrapper(across) &&
  isAddedRevision(across) &&
  !resolution.ids.has(across.info.id) &&
  across.resolutionJoins !== undefined
    ? recordJoin(across.resolutionJoins, side === "before" ? "after" : "before")
    : 0;

/** The join left after retiring the removed neighbours one after the other. */
const withEffectiveRemovedJoins = (
  nodes: readonly InlineNode[],
  resolution: Resolution,
  hasKept: (index: number, node: TrackedWrapper) => boolean,
): {
  nodes: readonly InlineNode[];
  effectiveJoin: (
    index: number,
    side: SourceOwnerSide,
    fallback: number,
  ) => number;
} => {
  if (resolution.decision !== REVISION_DECISIONS.REJECT)
    return {
      nodes,
      effectiveJoin: (_index, _side, fallback) => fallback,
    };
  let rewritten: InlineNode[] | undefined;
  const keptCache = new Map<number, boolean>();
  const keeps = (index: number, node: TrackedWrapper): boolean => {
    let kept = keptCache.get(index);
    if (kept === undefined) keptCache.set(index, (kept = hasKept(index, node)));
    return kept;
  };
  const sweep = (side: SourceOwnerSide): Map<number, number> => {
    const effectiveMap = new Map<number, number>();
    const stack: [date: string, reach: number, markers: boolean][] = [];
    const start = side === "before" ? 0 : nodes.length - 1;
    const end = side === "before" ? nodes.length : -1;
    const step = side === "before" ? 1 : -1;
    for (let index = start; index !== end; index += step) {
      const node = nodes[index];
      if (node === undefined || standsInKeptCut(node)) continue;
      if (!isTrackedWrapper(node) || !isAddedRevision(node)) {
        stack.length = 0;
        continue;
      }
      const date = node.info.date ?? "";
      const joins = node.resolutionJoins;
      if (
        !resolution.ids.has(node.info.id) ||
        !removesContent(node, resolution.decision)
      ) {
        // Side-local half of isBesideContent: a join on the far side can belong
        // to a neighbour this same batch removes.
        if (
          node.type !== "insertion" ||
          joins === undefined ||
          recordJoin(joins, side) > 0 ||
          joins.remove > 0 ||
          node.content.every(isKeptBoundaryCarrier)
        ) {
          stack.length = 0;
        } else {
          while (stack.length > 0 && (stack.at(-1)?.[0] ?? "") >= date)
            stack.pop();
          stack.push([date, -1, false]);
        }
        continue;
      }
      for (let last = stack.at(-1); last !== undefined; last = stack.at(-1)) {
        if (last[1] < 0 ? last[0] <= date : last[0] < date) break;
        stack.pop();
      }
      const raw = joins === undefined ? 0 : recordJoin(joins, side);
      const top = stack.at(-1);
      const active = top !== undefined && top[1] >= 0 ? top : undefined;
      const effective =
        active === undefined ? raw : Math.max(0, Math.min(raw - 1, active[1]));
      if (joins !== undefined && active !== undefined && effective < raw) {
        effectiveMap.set(index, effective);
        if (joins.remove === 0 && !active[2]) {
          rewritten ??= [...nodes];
          const current = rewritten[index];
          if (
            current !== undefined &&
            isTrackedWrapper(current) &&
            current.resolutionJoins !== undefined
          ) {
            const currentJoins = current.resolutionJoins;
            const nextJoins = { ...currentJoins, [side]: effective };
            if (resolution.deferredOnlyRemovals.has(currentJoins))
              resolution.deferredOnlyRemovals.add(nextJoins);
            const updated: InlineNode = {
              ...current,
              resolutionJoins: nextJoins,
            };
            carryResolutionState(resolution, current, updated);
            rewritten[index] = updated;
          }
        }
      }
      stack.push([
        date,
        Math.max(
          effective,
          pendingJoinFacing(nodes[index - step], side, resolution),
        ),
        (active?.[2] ?? false) || keeps(index, node),
      ]);
    }
    return effectiveMap;
  };
  const before = sweep("before");
  const after = sweep("after");
  const effectiveJoin = (
    index: number,
    side: SourceOwnerSide,
    fallback: number,
  ): number => {
    const bounded = (side === "before" ? before : after).get(index);
    return bounded === undefined ? fallback : Math.min(bounded, fallback);
  };
  return { nodes: rewritten ?? nodes, effectiveJoin };
};

const resolveList = ({
  nodes: listed,
  resolution,
  path,
}: ResolveListOptions): ResolvedList => {
  const keptBoundaries = (
    node: TrackedWrapper,
    removed: readonly InlineNode[],
    index: number,
    ownedCommentRanges: ReadonlySet<number>,
    relocated: RelocatedBoundaries = resolution.relocated,
  ): InlineNode[] =>
    removedContentBoundaries({
      nodes: removed,
      rejecting: resolution.decision === REVISION_DECISIONS.REJECT,
      // Endpoints follow keptPaths; a range deletion removes an enclosed
      // comment reference as deleting that range directly does.
      pairedComments:
        node.type === "deletion" && node.resolutionJoins !== undefined
          ? NO_COMMENT_RANGES
          : resolution.pairedComments,
      ownedCommentRanges,
      relocated,
      revisionDate: node.info.date ?? "",
      leavesPending: (revisionId) => !resolution.ids.has(revisionId),
      keptPaths: resolution.keptDeletionPaths,
      path: [...path, index],
      keepAutomaticMark: (run) =>
        automaticNoteMarkRuns([run]).map((mark) =>
          resolveRun(mark, resolution),
        ),
    });
  const { nodes, effectiveJoin } = withEffectiveRemovedJoins(
    withAcceptedOpenSeams(withRemovedPiecesMet(listed, resolution), resolution),
    resolution,
    (index, node) => {
      const removed = rejectCopyOriginAncestorsInNodes(node.content, 1);
      return (
        keptBoundaries(
          node,
          removed,
          index,
          resolution.pairedComments.size > 0
            ? pairedCommentRanges(removed)
            : NO_COMMENT_RANGES,
          { ranges: new Set(), nodes: new WeakMap() },
        ).length > 0
      );
    },
  );
  const out: SourceOccurrence[] = [];
  const seams: number[] = [];
  const plainSeams = new Set<number>();
  const exactSeams = new Map<number, number>();
  const sourceEdges = new Map<number, number>();
  const pending = [...nodes];
  const sourceOwners = nodes.map((): SourceOwner => ({
    state: { type: "source" },
  }));
  const appendSource = (
    node: InlineNode,
    index: number,
    payload = false,
  ): void => {
    const source = pending.at(index);
    out.push({
      node,
      owner:
        sourceOwners.at(index) ?? panic("A source occurrence has an owner."),
      ...(source !== undefined && { source }),
      ...(payload && { payload: true as const }),
    });
  };
  /** A cut at a paragraph edge can end inside the one insertion it split. */
  const cutsEdgeOfRemovedInsertion = (
    node: TrackedWrapper,
    index: number,
  ): boolean => {
    const cut = node.resolutionJoins;
    if (cut?.remove !== 1 || cut.before !== 0 || cut.after !== 0) return false;
    if (index !== 0 && index !== pending.length - 1) return false;
    const piece = pending[index === 0 ? 1 : index - 1];
    return (
      piece !== undefined &&
      isAddedRevision(piece) &&
      isTrackedWrapper(piece) &&
      resolution.ids.has(piece.info.id) &&
      removesContent(piece, resolution.decision) &&
      (piece.info.date ?? "") < (node.info.date ?? "") &&
      piece.resolutionJoins?.before === 0 &&
      piece.resolutionJoins.after === 0 &&
      piece.resolutionJoins.remove === 0
    );
  };
  /**
   * How many levels of the cut `node` recorded for its removal remain once
   * this resolution is done, read against the records either side of it as
   * the list held them: a container it split that this resolution resolves
   * away is a level of it no more, and one whose content goes takes the cut
   * with it. The one reading of a recorded removal cut, for a change this
   * resolution removes and for one it leaves pending alike, so the cut joins
   * the same records whichever resolution removes the pieces it split.
   */
  const cutLevelsOnceResolved = (node: InlineNode, index: number): number => {
    if (!isTrackedWrapper(node)) return 0;
    const joins = node.resolutionJoins;
    const depth = joins?.remove ?? 0;
    if (depth === 0) return 0;
    if (cutsEdgeOfRemovedInsertion(node, index)) return 0;
    // A change this resolution removes that holds no record either side
    // (its joins on keeping are 0) cut only the records beyond the changes
    // later edits put beside it; those go with this resolution too, so the
    // cut is read against what then meets at its seam.
    const reachesPast =
      resolution.ids.has(node.info.id) &&
      removesContent(node, resolution.decision) &&
      joins?.before === 0 &&
      joins.after === 0;
    const goes = (
      candidate: InlineNode | undefined,
    ): candidate is TrackedWrapper =>
      reachesPast &&
      candidate !== undefined &&
      isTrackedWrapper(candidate) &&
      resolution.ids.has(candidate.info.id) &&
      removesContent(candidate, resolution.decision);
    // A change cut the records its own pieces stand between: an insertion
    // made after it, inside its content or beside it, is no piece of them.
    // One this resolution removes with the change leaves the cut to those
    // standing between its pieces until both go.
    const removed = resolution.ids.has(node.info.id);
    const besideCut = (candidate: InlineNode | undefined): boolean =>
      candidate !== undefined &&
      isAddedRevision(candidate) &&
      (sameStamp(candidate, node) ||
        (!(removed && resolution.ids.has(candidate.info.id)) &&
          (candidate.info.date ?? "") > (node.info.date ?? "")));
    const past = (candidate: InlineNode | undefined): boolean =>
      goes(candidate) || besideCut(candidate);
    let beforeIndex = index - 1;
    while (beforeIndex >= 0 && past(pending.at(beforeIndex))) beforeIndex -= 1;
    let afterIndex = index + 1;
    while (afterIndex < pending.length && past(pending.at(afterIndex)))
      afterIndex += 1;
    // A removal of a piece of the cut going with this resolution, its content
    // joined to the record beyond it, leaves that record the piece on its
    // side: the cut reaches it, as resolving the removal first leaves it.
    const joinedBeyond = (at: number, side: SourceOwnerSide): number => {
      const piece = pending.at(at);
      const step = side === "before" ? -1 : 1;
      const beyond = at + step >= 0 ? pending.at(at + step) : undefined;
      return !removed &&
        piece !== undefined &&
        isTrackedWrapper(piece) &&
        isRemovedRevisionNode(piece) &&
        resolution.ids.has(piece.info.id) &&
        removesContent(piece, resolution.decision) &&
        (piece.resolutionJoins?.[side] ?? 0) > 0 &&
        beyond !== undefined &&
        !isTrackedWrapper(beyond) &&
        childNodes(beyond) !== undefined
        ? at + step
        : at;
    };
    const joinedBefore = joinedBeyond(beforeIndex, "before");
    const joinedAfter = joinedBeyond(afterIndex, "after");
    // Read so, the cut reaches no deeper than that record meets its piece.
    const readBeyond = {
      before: joinedBefore !== beforeIndex,
      after: joinedAfter !== afterIndex,
    };
    beforeIndex = joinedBefore;
    afterIndex = joinedAfter;
    let before = beforeIndex >= 0 ? pending.at(beforeIndex) : undefined;
    let after = pending.at(afterIndex);
    // Removing another piece of this change leaves its own recorded cut
    // intact. Only other removed changes can take a source level with them.
    const piecesGo = pending
      .slice(beforeIndex + 1, afterIndex)
      .some(
        (candidate) =>
          candidate !== node && goes(candidate) && !sameStamp(candidate, node),
      );
    // When every piece on one side goes too, the cut ends there. A later
    // insertion leaves it reaching the list's edge, as does another piece of
    // this change: it is no piece of the record the change cut.
    const pieceGoes = (from: number, to: number): boolean =>
      pending
        .slice(from, to)
        .some(
          (candidate) =>
            goes(candidate) &&
            isTrackedWrapper(candidate) &&
            !sameStamp(candidate, node) &&
            (candidate.info.date ?? "") <= (node.info.date ?? ""),
        );
    // A going piece joined to nothing beyond it holds the whole of its side
    // of the cut, where the list ends on the other side (a later split took
    // that piece): the record past it is no piece, as the list's edge is not.
    const closedAt = (at: number, side: "before" | "after"): boolean => {
      const piece = pending.at(at);
      return (
        piece !== undefined &&
        goes(piece) &&
        isTrackedWrapper(piece) &&
        (piece.info.date ?? "") <= (node.info.date ?? "") &&
        (piece.resolutionJoins?.[side] ?? 0) === 0
      );
    };
    if (
      ((before === undefined ||
        (after === undefined && closedAt(beforeIndex + 1, "before"))) &&
        pieceGoes(beforeIndex + 1, index)) ||
      ((after === undefined ||
        (before === undefined && closedAt(afterIndex - 1, "after"))) &&
        pieceGoes(index + 1, afterIndex))
    )
      return 0;
    // An insertion made before the change, holding a piece of its cut, had
    // the change made inside it: rejected, it takes the piece and every level
    // of the cut, whatever accepted content stands on the other side.
    const takesCut = (candidate: InlineNode | undefined): boolean =>
      candidate !== undefined &&
      isAddedRevision(candidate) &&
      ((resolution.ids.has(candidate.info.id) &&
        removesContent(candidate, resolution.decision)) ||
        (resolution.decision === REVISION_DECISIONS.REJECT &&
          candidate.content.length > 0 &&
          candidate.content.every((child) =>
            emptiedBy(child, fateIn(resolution)),
          ))) &&
      (candidate.info.date ?? "") < (node.info.date ?? "");
    if (before === undefined || after === undefined)
      return !removed && (takesCut(before) || takesCut(after)) ? 0 : depth;
    if (takesCut(before) || takesCut(after)) return 0;
    // Insertions made after the change that this resolution removes with it
    // stand between it and such an insertion: it takes the cut through them,
    // as removing them first leaves the change beside it.
    const laterGoing = (candidate: InlineNode | undefined): boolean =>
      removed &&
      candidate !== undefined &&
      isAddedRevision(candidate) &&
      resolution.ids.has(candidate.info.id) &&
      removesContent(candidate, resolution.decision) &&
      (candidate.info.date ?? "") > (node.info.date ?? "");
    let takerBefore = beforeIndex;
    while (takerBefore >= 0 && laterGoing(pending.at(takerBefore)))
      takerBefore -= 1;
    let takerAfter = afterIndex;
    while (takerAfter < pending.length && laterGoing(pending.at(takerAfter)))
      takerAfter += 1;
    if (
      (takerBefore >= 0 && takesCut(pending.at(takerBefore))) ||
      takesCut(pending.at(takerAfter))
    )
      return 0;
    // New content joined to nothing either side that goes too can stand
    // between the change and the pieces it cut, which its own content
    // continues: where such pieces stand beyond it on both sides, the cut
    // reaches them.
    const joinedToNothing = (candidate: InlineNode | undefined): boolean =>
      candidate !== undefined &&
      isTrackedWrapper(candidate) &&
      isAddedRevision(candidate) &&
      resolution.ids.has(candidate.info.id) &&
      removesContent(candidate, resolution.decision) &&
      candidate.resolutionJoins !== undefined &&
      candidate.resolutionJoins.before === 0 &&
      candidate.resolutionJoins.after === 0 &&
      candidate.resolutionJoins.remove === 0;
    let pastBefore = beforeIndex;
    while (pastBefore >= 0 && joinedToNothing(pending.at(pastBefore)))
      pastBefore -= 1;
    let pastAfter = afterIndex;
    while (pastAfter < pending.length && joinedToNothing(pending.at(pastAfter)))
      pastAfter += 1;
    const beyondBefore = pastBefore >= 0 ? pending.at(pastBefore) : undefined;
    const beyondAfter = pending.at(pastAfter);
    const first = node.content.at(0);
    const last = node.content.at(-1);
    if (
      (pastBefore !== beforeIndex || pastAfter !== afterIndex) &&
      beyondBefore !== undefined &&
      beyondAfter !== undefined &&
      first !== undefined &&
      last !== undefined &&
      !isTrackedWrapper(beyondBefore) &&
      !isTrackedWrapper(beyondAfter) &&
      sameOwnFields(beyondBefore, first) &&
      sameOwnFields(last, beyondAfter)
    ) {
      before = beyondBefore;
      after = beyondAfter;
    }
    const reach = (left: InlineNode, right: InlineNode): CutReach =>
      cutReach({
        before: edgeChain(left, "end"),
        after: edgeChain(right, "start"),
        depth,
        spanning: trackedWithin(node.content),
        resolution,
      });
    const surviving = reach(before, after);
    if (!piecesGo)
      return Math.min(
        surviving.levels,
        readBeyond.before ? surviving.before : surviving.levels,
        readBeyond.after ? surviving.after : surviving.levels,
      );
    // Where the pieces it cut go with it, the records left beyond them meet
    // only as far as they are alike, and no deeper than the pieces it was
    // made inside leave once they go: no level of the cut is left to join
    // past that, as removing the pieces first leaves the change between them.
    const madeBefore = (candidate: InlineNode | undefined): boolean =>
      candidate !== undefined &&
      isTrackedWrapper(candidate) &&
      (candidate.info.date ?? "") < (node.info.date ?? "");
    const nearBefore = itemBefore(pending, index);
    const nearAfter = pending.at(index + 1);
    const besideLevels =
      nearBefore !== undefined &&
      nearAfter !== undefined &&
      madeBefore(nearBefore) &&
      madeBefore(nearAfter)
        ? reach(nearBefore, nearAfter).levels
        : surviving.levels;
    if (isTrackedWrapper(before) || isTrackedWrapper(after))
      return Math.min(surviving.levels, besideLevels);
    // A selected deletion can still hold one of the source records. Read
    // through the wrapper that rejection lifts, just as a separate rejection
    // exposes that record before this seam is resolved.
    const alike = alikeDepth(before, after);
    const matched =
      surviving.liftedRemoval === true
        ? Math.max(alike, Math.min(surviving.before, surviving.after))
        : alike;
    return Math.min(surviving.levels, besideLevels, matched);
  };
  /**
   * The cut a pending insertion recorded, once this resolution is done (see
   * {@link cutLevelsOnceResolved}). Kept as it was, a later resolution of the
   * insertion would read the cut one level deeper than resolving both at once
   * does. `undefined` when the cut stays as recorded.
   */
  const remainingCut = (
    node: InlineNode,
    index: number,
  ): number | undefined => {
    if (!isAddedRevision(node) || resolution.ids.has(node.info.id))
      return undefined;
    const levels = cutLevelsOnceResolved(node, index);
    return levels < (node.resolutionJoins?.remove ?? 0) ? levels : undefined;
  };
  /**
   * The piece of the record the pending insertion at `index` was made
   * inside that stays once this resolution removes the piece on its other
   * side: a removal beside it going now, whose facing record is that
   * record's piece, while the record across keeps content. The insertion
   * keeps its cut toward the piece that stays, closed on the side that goes,
   * so rejecting it later places the boundaries it keeps in that piece, as
   * rejecting it before the removal goes does. `undefined` when no single
   * piece stays.
   */
  const remainingOneSidedCut = (
    node: TrackedWrapper,
    index: number,
  ): { depth: number; side: SourceOwnerSide } | undefined => {
    const recorded = node.resolutionJoins?.remove ?? 0;
    if (recorded === 0 || node.resolutionJoins?.plainSides !== undefined)
      return undefined;
    const pieceGoing = (
      candidate: InlineNode | undefined,
      edge: "start" | "end",
    ): InlineNode | undefined => {
      if (
        candidate === undefined ||
        !isTrackedWrapper(candidate) ||
        !isRemovedRevisionNode(candidate) ||
        !resolution.ids.has(candidate.info.id) ||
        !removesContent(candidate, resolution.decision)
      )
        return undefined;
      return edge === "start"
        ? candidate.content.at(0)
        : candidate.content.at(-1);
    };
    const standingPiece = (
      candidate: InlineNode | undefined,
      going: InlineNode | undefined,
    ): boolean =>
      candidate !== undefined &&
      going !== undefined &&
      !isTrackedWrapper(candidate) &&
      !isTrackedWrapper(going) &&
      childNodes(candidate) !== undefined &&
      !emptiedBy(candidate, fateIn(resolution)) &&
      sameOwnFields(going, candidate);
    const before = itemBefore(pending, index);
    const after = pending.at(index + 1);
    const goneBefore = pieceGoing(before, "end");
    if (standingPiece(after, goneBefore)) {
      const depth = Math.min(recorded, alikeDepth(goneBefore, after));
      return depth === 0 ? undefined : { depth, side: "after" };
    }
    const goneAfter = pieceGoing(after, "start");
    // A cut inside a deletion splits that deletion into two pieces. When
    // both go, a piece consisting of just the cut record can still join the
    // record beyond it. Keep the same edge as placeKeptBesideRemovedPiece
    // uses when the insertion is rejected first.
    if (
      recorded > 1 &&
      goneBefore !== undefined &&
      goneAfter !== undefined &&
      before !== undefined &&
      after !== undefined &&
      isRemovedRevisionNode(before) &&
      isRemovedRevisionNode(after) &&
      sameStamp(before, after)
    ) {
      const remaining = (
        piece: TrackedWrapper,
        side: SourceOwnerSide,
        beyond: InlineNode | undefined,
      ) => {
        const record = piece.content.at(0);
        if (piece.content.length !== 1 || !standingPiece(beyond, record))
          return 0;
        return Math.min(
          recorded - 1,
          piece.resolutionJoins?.[side] ?? 0,
          side === "before"
            ? alikeDepth(beyond, record)
            : alikeDepth(record, beyond),
        );
      };
      const left = remaining(before, "before", pending[index - 2]);
      const right = remaining(after, "after", pending[index + 2]);
      if (left > 0 && right === 0) return { depth: left, side: "before" };
      if (right > 0 && left === 0) return { depth: right, side: "after" };
    }
    if (standingPiece(before, goneAfter)) {
      const depth = Math.min(recorded, alikeDepth(before, goneAfter));
      return depth === 0 ? undefined : { depth, side: "before" };
    }
    return undefined;
  };
  /**
   * The cut of the record the change at `index` was made inside, when this
   * resolution removes that record's pieces either side of it: the
   * boundaries the change keeps stand inside the record, and go with its
   * cut, or into the piece its one-sided join names (`side`), as rejecting
   * the change first and the record after places them. A depth of zero
   * means that the enclosing cut goes with its pieces in this resolution.
   * `undefined` means no such record encloses the change.
   */
  const enclosingRecordCut = (
    node: TrackedWrapper,
    index: number,
  ): { depth: number; side?: SourceOwnerSide } | undefined => {
    // At a paragraph's edge, a split made after the record took its piece
    // there: the piece left stands for both, as a split rejected first
    // leaves them side by side.
    const atEdge = path.length === 0;
    const sideAt = (at: number, across: number): number | undefined => {
      // Text inserted later at the cut can stand between a boundary
      // and the piece it split. Follow its join back to that piece.
      const step = at < index ? -1 : 1;
      const side = step === 1 ? "after" : "before";
      const next = pending[at];
      if (
        next !== undefined &&
        (node.resolutionJoins?.remove ?? 0) > 0 &&
        isAddedRevision(next) &&
        (next.info.date ?? "") > (node.info.date ?? "") &&
        (next.resolutionJoins?.[side] ?? 0) > 0 &&
        pending[at + step] !== undefined
      )
        return at + step;
      if (next !== undefined) return at;
      return atEdge ? across : undefined;
    };
    const beforeAt = sideAt(index - 1, index + 1);
    const afterAt = sideAt(index + 1, index - 1);
    const before = beforeAt === undefined ? undefined : pending[beforeAt];
    const after = afterAt === undefined ? undefined : pending[afterAt];
    if (
      before === undefined ||
      after === undefined ||
      !isTrackedWrapper(before) ||
      !isTrackedWrapper(after) ||
      !sameStamp(before, after) ||
      ![before, after].every(
        (piece) =>
          resolution.ids.has(piece.info.id) &&
          removesContent(piece, resolution.decision),
      )
    )
      return undefined;
    if ((before.info.date ?? "") >= (node.info.date ?? "")) return undefined;
    const depth = Math.min(
      before.resolutionJoins?.remove ?? 0,
      after.resolutionJoins?.remove ?? 0,
    );
    if (depth > 0)
      return {
        depth: Math.min(
          cutLevelsOnceResolved(before, beforeAt ?? index - 1),
          cutLevelsOnceResolved(after, afterAt ?? index + 1),
        ),
      };
    // A seam one of them still waits on takes what they keep instead.
    if (
      [before, node, after].some(
        (change) => change.resolutionJoins?.deferredRemove !== undefined,
      )
    )
      return undefined;
    // A pending insertion beyond a piece, made after it and joined into it,
    // holds that piece once it goes (see `cutInsideAcross` in
    // {@link retireFacingJoins}).
    const heldFromBeyond = (
      piece: TrackedWrapper,
      side: SourceOwnerSide,
    ): number => {
      const beyond = pending[side === "before" ? index - 2 : index + 2];
      const toward = side === "before" ? "after" : "before";
      if (
        beyond === undefined ||
        !isTrackedWrapper(beyond) ||
        !isAddedRevision(beyond) ||
        resolution.ids.has(beyond.info.id) ||
        beyond.resolutionJoins === undefined ||
        (beyond.info.date ?? "") <= (piece.info.date ?? "")
      )
        return 0;
      return Math.max(0, recordJoin(beyond.resolutionJoins, toward) - 1);
    };
    // A pending insertion beyond a piece only holds that piece when the
    // enclosing pieces have no own join on either side (`reaches === 0` in
    // `cutInsideAcross` of {@link retireFacingJoins}).
    const own = {
      before: before.resolutionJoins?.before ?? 0,
      after: after.resolutionJoins?.after ?? 0,
      remove: 0,
    };
    const outer =
      own.before === 0 && own.after === 0
        ? {
            before: heldFromBeyond(before, "before"),
            after: heldFromBeyond(after, "after"),
            remove: 0,
          }
        : own;
    const side = oneSidedKeptPiece(outer);
    return side === undefined ? undefined : { depth: outer[side], side };
  };
  /**
   * Whether the pieces the removed change at `index` was made between are of
   * one insertion of new content, joined to nothing, that goes with it: no
   * record beyond them is a piece of its cut. Where the list ends on one
   * side, a later split took that piece: the one left stands for both.
   */
  const madeInNewContent = (node: TrackedWrapper, index: number): boolean => {
    const made = node.info.date ?? "";
    const piece = (step: 1 | -1): TrackedWrapper | "edge" | undefined => {
      for (let at = index + step; ; at += step) {
        const candidate = at < 0 ? undefined : pending[at];
        if (candidate === undefined) return "edge";
        if (!isAddedRevision(candidate)) return undefined;
        if ((candidate.info.date ?? "") < made)
          return isTrackedWrapper(candidate) ? candidate : undefined;
      }
    };
    const before = piece(-1);
    const after = piece(1);
    if (before === undefined || after === undefined) return false;
    const pieces = [before, after].filter(
      (side): side is TrackedWrapper => side !== "edge",
    );
    const [first, second] = pieces;
    return (
      first !== undefined &&
      (second === undefined || sameStamp(first, second)) &&
      pieces.every(
        ({ info, resolutionJoins }) =>
          resolution.ids.has(info.id) &&
          resolutionJoins?.before === 0 &&
          resolutionJoins.after === 0 &&
          resolutionJoins.remove === 0,
      )
    );
  };
  /**
   * A record this resolution empties away, or a deletion it accepts, held at
   * its edge (`first`, `last`) a piece of a record a pending insertion beside
   * it cut, the other piece standing across the insertion: that cut is left
   * with one piece. The insertion is marked as
   * meeting no piece on the emptied side, so rejecting it later joins
   * nothing there and keeps its boundaries in the piece across, as
   * rejecting it before the resolution rejoins the pieces around them.
   */
  const closeCutsAtEmptiedPiece = (
    { first, last }: { first: InlineNode; last: InlineNode },
    index: number,
    goes: "emptied" | "deleted",
  ): void => {
    const alike = (
      side: SourceOwnerSide,
      across: InlineNode | undefined,
      record: InlineNode | undefined,
    ): boolean =>
      (side === "before"
        ? alikeDepth(record, across)
        : alikeDepth(across, record)) > 0;
    const closed = (
      node: InlineNode | undefined,
      side: SourceOwnerSide,
      across: InlineNode | undefined,
    ): InlineNode | undefined => {
      if (
        node === undefined ||
        !isAddedRevision(node) ||
        resolution.ids.has(node.info.id) ||
        node.resolutionJoins === undefined ||
        node.resolutionJoins.remove === 0 ||
        node.resolutionJoins.plainSides?.includes(side) === true
      )
        return undefined;
      // A deleted piece leaves the records beyond it: one of them can be a
      // piece of the record the insertion cut, which then still meets it.
      const beyond = side === "before" ? out.at(-1)?.node : pending[index + 1];
      const opposite = side === "before" ? "after" : "before";
      // Another deletion can hold the opposite source piece of a cut that
      // keeps unwrapped boundaries. That piece can close even while the
      // removals inside the boundary's insertion are still pending.
      const bareBoundaries =
        goes === "deleted" &&
        node.content.some(isStandingBoundary) &&
        node.content.every(
          (child) => isStandingBoundary(child) || isRemovedRevisionNode(child),
        );
      const deleted = pending[index];
      // A deleted piece joined to the record beyond it leaves that record
      // the piece on its side: the cut still meets it there.
      if (
        goes === "deleted" &&
        deleted !== undefined &&
        isTrackedWrapper(deleted) &&
        (deleted.resolutionJoins?.[side] ?? 0) > 0 &&
        beyond !== undefined &&
        !isTrackedWrapper(beyond)
      )
        return undefined;
      // A deletion across accepted with this one goes too: the record its own
      // join continues into beyond it is the piece that meets the cut there.
      const goesWith =
        goes === "deleted" &&
        across !== undefined &&
        isRemovedRevisionNode(across) &&
        resolution.ids.has(across.info.id) &&
        (across.resolutionJoins?.[opposite] ?? 0) > 0;
      const joinedAcross =
        side === "before" ? pending[index + 3] : out.at(-3)?.node;
      const heldAcross =
        bareBoundaries &&
        across !== undefined &&
        isRemovedRevisionNode(across) &&
        deleted !== undefined &&
        isRemovedRevisionNode(deleted) &&
        !sameStamp(deleted, across)
          ? recordAt(across, side === "before" ? "start" : "end")
          : across;
      const acrossRecord = goesWith ? joinedAcross : heldAcross;
      if (
        (!alike(side, acrossRecord, side === "before" ? last : first) &&
          !(
            bareBoundaries &&
            node.resolutionJoins.plainSides?.includes(opposite) === true
          )) ||
        (goes === "deleted" &&
          alike(
            side,
            acrossRecord,
            recordAt(beyond, side === "before" ? "end" : "start"),
          ))
      )
        return undefined;
      const marked = withPlainSide(node, side);
      carryResolutionState(resolution, node, marked);
      return marked;
    };
    const next = closed(pending[index + 1], "before", pending[index + 2]);
    if (next !== undefined) pending[index + 1] = next;
    const previous = out.at(-1);
    const before = closed(previous?.node, "after", out.at(-2)?.node);
    if (previous !== undefined && before !== undefined)
      out[out.length - 1] = occurrenceOf(before, previous);
  };
  const appendUnowned = (items: readonly InlineNode[]): void => {
    out.push(...items.map((node) => ({ node, owner: undefined })));
  };
  // A later insertion at the cut can outlive the piece it joined.
  // Its remaining join leads to the record that takes the marker.
  const joinsPastMarker = (
    change: InlineNode | undefined,
    side: SourceOwnerSide,
    from: string | undefined,
  ): change is TrackedWrapper =>
    change !== undefined &&
    isAddedRevision(change) &&
    from !== undefined &&
    (change.info.date ?? "") > from &&
    change.resolutionJoins !== undefined &&
    change.resolutionJoins.remove === 0 &&
    change.resolutionJoins[side === "before" ? "after" : "before"] === 0 &&
    recordJoin(change.resolutionJoins, side) > 0;

  /**
   * The kept markers `out` holds from `start` to `end` naming `piece` as the
   * side whose record is a piece of their cut: a pending change there took
   * their seam. A marker already naming a piece keeps it: the first change
   * to take its seam holds it. Whether any marker took the name.
   */
  const nameKeptPiece = (
    start: number,
    end: number,
    holders: KeptCutHolders | undefined,
  ): boolean => {
    if (holders === undefined) return false;
    let named = false;
    for (let index = start; index < end; index += 1) {
      const occurrence = out[index];
      if (occurrence === undefined) continue;
      const next = withKeptCutHoldersRecorded(
        occurrence.node,
        holders,
        resolution.relocated.nodes,
      );
      if (next === occurrence.node) continue;
      out[index] = occurrenceOf(next, occurrence);
      named = true;
    }
    return named;
  };
  type PlaceOneSidedKeptOptions = {
    /** The removed insertion's place in `pending`. */
    index: number;
    piece: "before" | "after";
    depth: number;
    /** How many boundaries it kept, the last ones `out` holds. */
    kept: number;
    /** How many of them, nearest the piece, belong inside it. */
    inside: number;
    /** The removed content's record at the piece's edge. */
    edge: InlineNode | undefined;
  };
  /**
   * Whether the rejected insertion at `index` meets, on `side`, a join an
   * earlier change still holds toward it: an insertion made before it, or a
   * removal, pending or given back by this rejection. The boundaries the
   * rejection keeps stay at its seam then, naming no piece and going into
   * none, whichever of them is resolved first: resolving that change hands
   * its join to the rejected content's place.
   */
  const heldAcross = (index: number, side: SourceOwnerSide): boolean => {
    const node = pending[index];
    if (node === undefined || !isTrackedWrapper(node)) return false;
    const date = node.info.date ?? "";
    const step = side === "before" ? -1 : 1;
    let at = index + step;
    for (
      let beside = pending[at];
      beside !== undefined && standsInKeptCut(beside);
      beside = pending[at]
    )
      at += step;
    const across = at < 0 ? undefined : pending[at];
    if (across === undefined || !isTrackedWrapper(across)) return false;
    const facing = side === "before" ? "after" : "before";
    if ((across.resolutionJoins?.[facing] ?? 0) === 0) return false;
    const resolved = resolution.ids.has(across.info.id);
    if (isAddedRevision(across))
      return !resolved && (across.info.date ?? "") < date;
    return (
      isRemovedRevisionNode(across) &&
      (!resolved || resolution.decision === REVISION_DECISIONS.REJECT)
    );
  };
  /**
   * The boundaries a removed one-sided insertion kept, moved into the source
   * piece its join names: the record after it, not yet resolved, or the one
   * `out` holds before them. They stay standing where that record is a
   * tracked change or no piece of the record the edge one is; content that
   * held boundaries only has no edge record to differ from it. Their cuts go
   * with them, naming no piece: settling the list keeps a cut only while a
   * pending change still stands beside them, as placing them by accepting
   * that piece later does. Whether they moved.
   */
  const placeOneSidedKept = ({
    index,
    piece,
    depth,
    kept,
    inside,
    edge,
  }: PlaceOneSidedKeptOptions): boolean => {
    const following = piece === "after";
    // A join held on its other side keeps them at the seam.
    if (heldAcross(index, following ? "before" : "after")) return false;
    const first = out.length - kept;
    const previous = following ? undefined : itemBefore(out, first);
    const receiver = following ? pending.at(index + 1) : previous?.node;
    if (
      receiver === undefined ||
      isTrackedWrapper(receiver) ||
      childNodes(receiver) === undefined ||
      (edge !== undefined && !sameOwnFields(edge, receiver))
    )
      return false;
    const receiverEdge = following ? "start" : "end";
    if (
      heldOutsideJoin({
        source: edge,
        receiver,
        edge: receiverEdge,
        depth,
        count: inside,
      })
    )
      return false;
    const boundaryAt = following ? out.length - inside : first;
    const boundaries = out
      .slice(boundaryAt, boundaryAt + inside)
      .map(({ node }) =>
        withKeptCutPieceConsumed(node, resolution.relocated.nodes),
      );
    const placed = withBoundariesAtEdge(
      receiver,
      boundaries,
      depth,
      receiverEdge,
    );
    if (placed === undefined) return false;
    if (previous === undefined) pending[index + 1] = placed;
    else {
      carryResolutionState(resolution, receiver, placed);
      out[first - 1] = occurrenceOf(placed, previous);
    }
    out.splice(boundaryAt, inside);
    return true;
  };
  /**
   * What pending change, if any, is the one-sided `piece` of the insertion
   * at `index` this rejection removes, `kept` boundaries kept from it last
   * in `out`: an insertion, or a removal not resolved with it. A cut the
   * insertion records across its place leaves no one-sided piece.
   */
  const pendingOneSidedPiece = ({
    index,
    piece,
    joins,
    kept,
  }: {
    index: number;
    piece: SourceOwnerSide | undefined;
    joins: TrackedWrapper["resolutionJoins"];
    kept: number;
  }): "insertion" | "removal" | undefined => {
    if (piece === undefined || (joins?.remove ?? 0) > 0) return undefined;
    const record =
      piece === "after"
        ? pending[index + 1]
        : itemBefore(out, out.length - kept)?.node;
    if (record === undefined || !isTrackedWrapper(record)) return undefined;
    if (isAddedRevision(record)) return "insertion";
    return isRemovedRevisionNode(record) && !resolution.ids.has(record.info.id)
      ? "removal"
      : undefined;
  };
  /**
   * Boundaries a rejection kept from new content joined to nothing, standing
   * beside a pending insertion whose join there cuts a record the content
   * holds or was made in: that join takes them, as of the revision they were
   * kept from. One made before the content cut the record the content was
   * made in, which holds every boundary the content kept; one made later,
   * inside the content's record at that edge, cut only that record, which
   * holds the boundaries kept from inside it, nearest the seam. They name
   * its side as their cut's piece, as a seam meeting such an insertion does
   * (see {@link handJoin}), so accepting the insertion later places them
   * inside that record, as accepting it before this rejection does. The
   * record ends where the content does: a later insertion's join takes them
   * and nothing beyond, a level less deep for the rejected wrapper, and none
   * where the content kept none from that record.
   */
  const handKeptToFacingJoins = ({
    index,
    kept,
    standing,
    inEdgeRecords,
    removedEdgeRecords,
    boundariesOnly,
    cuts,
  }: {
    /** The removed content's place in `pending`. */
    index: number;
    /**
     * The date of the revision they were kept from, and how many boundaries
     * they stand for.
     */
    kept: KeptAtSeam;
    /** How many records the kept boundaries are, the last ones `out` holds. */
    standing: number;
    /**
     * How many of the kept boundaries nearest each edge of the removed
     * content its record at that edge held.
     */
    inEdgeRecords: Record<"first" | "last", number>;
    removedEdgeRecords: Record<"first" | "last", InlineNode | undefined>;
    /** Whether the removed content held nothing but boundaries. */
    boundariesOnly: boolean;
    /** Whether the removed content cut the record it was made in. */
    cuts: boolean;
  }): void => {
    const previousAt = out.length - standing - 1;
    const facing = (
      node: InlineNode | undefined,
      side: "before" | "after",
    ):
      | { join: number; kept: KeptAtSeam; made: "earlier" | "later" }
      | undefined => {
      // An insertion this rejection removes too, not yet reached, takes them
      // as it does when this content is rejected first: its own removal then
      // hands them on or consumes their name.
      if (
        node === undefined ||
        !isTrackedWrapper(node) ||
        !isAddedRevision(node) ||
        (resolution.ids.has(node.info.id) && side === "after")
      )
        return undefined;
      const join = node.resolutionJoins?.[side] ?? 0;
      const date = node.info.date ?? "";
      if (join === 0 || holdsSeamJoin(node, side)) return undefined;
      if (date < kept.from) {
        // An earlier insertion whose piece facing them lies in a pending
        // removal holds a join of that removal's: they stay at the seam, as
        // they do once accepting the insertion leaves the removal there.
        const edgeRecord =
          side === "before" ? node.content.at(0) : node.content.at(-1);
        if (
          (cuts &&
            (!boundariesOnly ||
              node.resolutionJoins?.plainSides?.includes(side) !== true)) ||
          (edgeRecord !== undefined && isRemovedRevisionNode(edgeRecord))
        )
          return undefined;
        return { join, kept, made: "earlier" };
      }
      if (date === kept.from) return undefined;
      const acrossNode =
        side === "before" ? out[previousAt]?.node : pending[index + 1];
      const facingSide = side === "before" ? "after" : "before";
      const acrossJoin =
        acrossNode !== undefined &&
        isAddedRevision(acrossNode) &&
        !resolution.ids.has(acrossNode.info.id)
          ? {
              depth: acrossNode.resolutionJoins?.[facingSide] ?? 0,
              date: acrossNode.info.date ?? "",
            }
          : { depth: 0, date: "" };
      // An earlier insertion still owns its facing join. Once accepted it
      // hands the join to the rejected record, so this marker stays at the
      // seam whichever is resolved first.
      if (acrossJoin.depth > 0 && acrossJoin.date < kept.from) return undefined;
      if (heldAcross(index, side)) return undefined;
      // Made inside the content's record at that edge, it takes the
      // boundaries kept from inside it, unless an insertion made inside that
      // record before it faces them too: they stand between the two then.
      const sourceEdge = side === "before" ? "last" : "first";
      const receiver =
        side === "before" ? node.content.at(0) : node.content.at(-1);
      const count =
        (acrossJoin.depth > 1 && acrossJoin.date < date) ||
        (join > 1 &&
          heldOutsideJoin({
            source: removedEdgeRecords[sourceEdge],
            receiver,
            edge: side === "before" ? "start" : "end",
            depth: join - 1,
            count: inEdgeRecords[sourceEdge],
          }))
          ? 0
          : inEdgeRecords[sourceEdge];
      if (cuts && count === 0) return undefined;
      return { join, kept: { from: kept.from, count }, made: "later" };
    };
    /**
     * `node`, made inside the removed content, whose join on `side` takes the
     * boundaries kept from its record, `inside` of them, and nothing beyond:
     * the content itself was joined to nothing there.
     */
    const closedToward = (
      node: InlineNode,
      side: SourceOwnerSide,
      inside: number,
    ): InlineNode => {
      assertFacingChange(node);
      const join = node.resolutionJoins[side];
      if (boundariesOnly && join > 1) return node;
      const depth = join - 1;
      if (inside === 0 || depth === 0) return withJoinRetired(node, side, 0);
      return withJoinClosed(node, side, depth);
    };
    /** How many records the `count` kept boundaries nearest an edge are. */
    const recordsFrom = (from: number, step: 1 | -1, count: number): number =>
      keptRun({ at: (at) => out[at]?.node, from, step, limit: count }).records;
    // Content made beside the record after the kept boundaries were, joined
    // to nothing, leaves the join beyond it facing them: rejecting it first
    // would leave them side by side.
    const besideKept = (node: InlineNode | undefined): boolean =>
      isBesideContent(node) &&
      !resolution.ids.has(node.info.id) &&
      (node.info.date ?? "") > kept.from;
    let nextAt = index + 1;
    while (besideKept(pending[nextAt])) nextAt += 1;
    if (facing(pending[nextAt], "before") === undefined) nextAt = index + 1;
    let holderAt = previousAt;
    while (besideKept(out[holderAt]?.node)) holderAt -= 1;
    if (facing(out[holderAt]?.node, "after") === undefined)
      holderAt = previousAt;
    const next = pending[nextAt];
    const nextFacing = facing(next, "before");
    const previous = out[holderAt];
    const previousFacing = facing(previous?.node, "after");
    const markersOnlyFor = (
      target: InlineNode,
      sideFacing: NonNullable<typeof nextFacing>,
    ): boolean =>
      sideFacing.kept.count > 0 &&
      (sideFacing.made === "earlier"
        ? cuts && boundariesOnly
        : isTrackedWrapper(target) &&
          (target.resolutionJoins?.remove ?? 0) > 0);
    if (
      next !== undefined &&
      nextFacing !== undefined &&
      handJoin({
        node: next,
        side: "before",
        depth: nextFacing.join,
        markersOnly: markersOnlyFor(next, nextFacing),
      }).takesKept
    ) {
      nameKeptPiece(
        out.length - recordsFrom(out.length - 1, -1, nextFacing.kept.count),
        out.length,
        keptCutHolders({ after: changeAtEdge(next, "start") }),
      );
      if (nextFacing.made === "later")
        pending[nextAt] = closedToward(next, "before", nextFacing.kept.count);
    }
    if (
      previous !== undefined &&
      previousFacing !== undefined &&
      handJoin({
        node: previous.node,
        side: "after",
        depth: previousFacing.join,
        markersOnly: markersOnlyFor(previous.node, previousFacing),
      }).takesKept
    ) {
      nameKeptPiece(
        previousAt + 1,
        previousAt +
          1 +
          recordsFrom(previousAt + 1, 1, previousFacing.kept.count),
        keptCutHolders({ before: changeAtEdge(previous.node, "end") }),
      );
      if (previousFacing.made === "later") {
        const closed = closedToward(
          previous.node,
          "after",
          previousFacing.kept.count,
        );
        carryResolutionState(resolution, previous.node, closed);
        out[holderAt] = occurrenceOf(closed, previous);
      }
    }
    // An earlier insertion whose piece facing them lies in a pending removal
    // leaves them at the seam (see `facing`), naming its side all the same:
    // accepting it hands their name to that removal, as rejecting them after
    // the acceptance names it, and rejecting the removal first leaves the
    // piece to the insertion.
    const facingOverRemoval = (
      node: InlineNode | undefined,
      side: SourceOwnerSide,
    ): node is TrackedWrapper => {
      if (
        cuts ||
        node === undefined ||
        !isTrackedWrapper(node) ||
        !isAddedRevision(node) ||
        resolution.ids.has(node.info.id) ||
        (node.info.date ?? "") >= kept.from
      )
        return false;
      const joins = node.resolutionJoins;
      if (
        joins === undefined ||
        joins[side] === 0 ||
        joins.acceptance !== undefined ||
        joins.plainSides?.includes(side) === true ||
        holdsSeamJoin(node, side)
      )
        return false;
      const edgeRecord =
        side === "before" ? node.content.at(0) : node.content.at(-1);
      return (
        edgeRecord !== undefined &&
        isRemovedRevisionNode(edgeRecord) &&
        !resolution.ids.has(edgeRecord.info.id)
      );
    };
    // Content made beside the record after them, joined to nothing toward
    // them, that holds the record's join handed to it on its far side holds
    // their piece: rejecting it takes them into that record.
    const handedBeside = (
      node: InlineNode | undefined,
      side: SourceOwnerSide,
      across: InlineNode | undefined,
    ): node is TrackedWrapper => {
      const far = side === "after" ? "before" : "after";
      // Its content is no piece of the record across: the join there was
      // handed to it, not its own cut.
      return (
        node !== undefined &&
        !alikeAcross(node, far, across) &&
        isTrackedWrapper(node) &&
        isAddedRevision(node) &&
        !resolution.ids.has(node.info.id) &&
        (node.info.date ?? "") > kept.from &&
        node.resolutionJoins !== undefined &&
        node.resolutionJoins[side] === 0 &&
        node.resolutionJoins.remove === 0 &&
        node.resolutionJoins.handedFrom?.[far] !== undefined &&
        recordJoin(node.resolutionJoins, far) > 0
      );
    };
    const previousBeside = out[previousAt]?.node;
    if (
      previousFacing === undefined &&
      handedBeside(previousBeside, "after", out[previousAt - 1]?.node)
    )
      nameKeptPiece(
        previousAt + 1,
        previousAt + 1 + recordsFrom(previousAt + 1, 1, inEdgeRecords.first),
        keptCutHolders({ before: previousBeside.info.id }),
      );
    const nextBeside = pending[index + 1];
    if (
      nextFacing === undefined &&
      handedBeside(nextBeside, "before", pending[index + 2])
    )
      nameKeptPiece(
        out.length - recordsFrom(out.length - 1, -1, inEdgeRecords.last),
        out.length,
        keptCutHolders({ after: nextBeside.info.id }),
      );
    if (facingOverRemoval(next, "before"))
      nameKeptPiece(
        out.length - recordsFrom(out.length - 1, -1, kept.count),
        out.length,
        keptCutHolders({ after: next.info.id }),
      );
    const previousNode = previous?.node;
    if (facingOverRemoval(previousNode, "after"))
      nameKeptPiece(
        previousAt + 1,
        previousAt + 1 + recordsFrom(previousAt + 1, 1, kept.count),
        keptCutHolders({ before: previousNode.info.id }),
      );
  };
  /**
   * The boundaries a removed insertion kept, the last `kept` records `out`
   * holds, where a seam that waited on it still waits on an insertion beside
   * them: that insertion's side is their cut's piece, or both sides where one
   * stands on each.
   */
  const nameKeptWaitedOn = (
    groups: readonly DeferredRemovalGroup[],
    kept: number,
    index: number,
  ): void => {
    const first = out.length - kept;
    const waitedOn = (
      node: InlineNode | undefined,
      facing: SourceOwnerSide,
    ): boolean =>
      node !== undefined &&
      isTrackedWrapper(node) &&
      isAddedRevision(node) &&
      node.resolutionJoins?.[facing] === 0 &&
      groups.some(({ blockers }) => blockers.includes(node.info.id));
    const left = itemBefore(out, first)?.node;
    const right = pending[index + 1];
    nameKeptPiece(
      first,
      out.length,
      keptCutHolders({
        before: waitedOn(left, "after") ? changeAtEdge(left, "end") : undefined,
        after: waitedOn(right, "before")
          ? changeAtEdge(right, "start")
          : undefined,
      }),
    );
  };
  /**
   * The boundaries a removed insertion kept, the last `kept` records `out`
   * holds, beside a pending insertion holding a seam that waits on it, across
   * its own place, between the removed content and what stands beyond it:
   * the removed content was that seam's piece on their side. They stand at
   * the seam, which takes them when the insertion goes, so they name its
   * side as their cut's piece, and the seam meets no record on theirs.
   */
  const nameKeptAtWaitingSeam = (kept: number, index: number): void => {
    const first = out.length - kept;
    const holdsSeam = (
      node: InlineNode | undefined,
      facing: SourceOwnerSide,
    ): node is TrackedWrapper =>
      node !== undefined &&
      isTrackedWrapper(node) &&
      isAddedRevision(node) &&
      !resolution.ids.has(node.info.id) &&
      node.resolutionJoins?.[facing] === 0 &&
      (node.resolutionJoins.deferredRemove ?? []).some(
        ({ blockers, edge }) =>
          edge === undefined && blockers.includes(node.info.id),
      );
    const right = pending[index + 1];
    if (
      holdsSeam(right, "before") &&
      nameKeptPiece(first, out.length, keptCutHolders({ after: right.info.id }))
    )
      pending[index + 1] = withPlainSide(right, "before");
    const leftAt = first - 1;
    const left = out[leftAt];
    if (
      left !== undefined &&
      holdsSeam(left.node, "after") &&
      nameKeptPiece(
        first,
        out.length,
        keptCutHolders({ before: left.node.info.id }),
      )
    ) {
      const closed = withPlainSide(left.node, "after");
      carryResolutionState(resolution, left.node, closed);
      out[leftAt] = occurrenceOf(closed, left);
    }
  };
  /** Update markers beside a revision when its edge passes to another. */
  const handKeptBeside = ({
    index,
    side,
    from,
    to,
  }: {
    index: number;
    side: SourceOwnerSide;
    from: number;
    to: number;
  }): void => {
    const markerSide = side === "before" ? "after" : "before";
    const transfer = { side: markerSide, from, to } as const;
    if (side === "before") {
      for (let at = out.length - 1; at >= 0; at -= 1) {
        const occurrence = out[at];
        if (
          occurrence === undefined ||
          !keptCutHeldBy(occurrence.node, { side: markerSide, id: from })
        )
          break;
        const next = withKeptCutHolderHandedOver(
          occurrence.node,
          transfer,
          resolution.relocated.nodes,
        );
        out[at] = occurrenceOf(next, occurrence);
      }
      return;
    }
    for (let at = index + 1; at < pending.length; at += 1) {
      const marker = pending[at];
      if (
        marker === undefined ||
        !keptCutHeldBy(marker, { side: markerSide, id: from })
      )
        break;
      pending[at] = withKeptCutHolderHandedOver(
        marker,
        transfer,
        resolution.relocated.nodes,
      );
    }
  };
  /**
   * Accepting the insertion at `index` whose join on `side` faces, across
   * pending content made beside its record later and joined to nothing,
   * kept markers that name it as their cut's piece: that content takes the
   * join, as an older change's, and the markers' name. Rejecting it then
   * takes them into the accepted piece; accepting it leaves them beyond it.
   */
  const handHoldAcrossBeside = (
    index: number,
    node: TrackedWrapper,
    side: SourceOwnerSide,
  ): void => {
    const depth = node.resolutionJoins?.[side] ?? 0;
    if (depth === 0) return;
    const markerSide = side === "after" ? "before" : "after";
    const besideAt = side === "after" ? index + 1 : out.length - 1;
    const beside = side === "after" ? pending[besideAt] : out[besideAt]?.node;
    if (
      beside === undefined ||
      !isBesideContent(beside) ||
      !isTrackedWrapper(beside) ||
      resolution.ids.has(beside.info.id) ||
      (beside.info.date ?? "") <= (node.info.date ?? "")
    )
      return;
    const step = side === "after" ? 1 : -1;
    const at = (position: number) =>
      side === "after" ? pending[position] : out[position]?.node;
    const held = { side: markerSide, id: node.info.id } as const;
    const heldAt = (position: number): boolean => {
      const marker = at(position);
      return marker !== undefined && keptCutHeldBy(marker, held);
    };
    if (!heldAt(besideAt + step)) return;
    // Text joining only plain runs refuses the join: the seam waits on its
    // rejection instead, closed toward the markers, as a later insertion
    // interrupting a source cut does (see placeNamedKeptAcross).
    const offered = handJoin({
      node: beside,
      side: markerSide,
      depth,
      origin: "older",
    });
    const besideJoins = beside.resolutionJoins;
    if (besideJoins === undefined) return;
    const handed = offered.takesKept
      ? offered.node
      : withJoins(withPlainSide(beside, markerSide), {
          deferredRemove: canonicalDeferredGroups([
            ...(besideJoins.deferredRemove ?? []),
            { depth, blockers: [beside.info.id] },
          ]),
        });
    const transfer = {
      side: markerSide,
      from: node.info.id,
      to: beside.info.id,
    } as const;
    for (let position = besideAt + step; heldAt(position); position += step) {
      if (side === "after") {
        const marker = pending[position];
        if (marker !== undefined)
          pending[position] = withKeptCutHolderHandedOver(
            marker,
            transfer,
            resolution.relocated.nodes,
          );
      } else {
        const occurrence = out[position];
        if (occurrence !== undefined)
          out[position] = occurrenceOf(
            withKeptCutHolderHandedOver(
              occurrence.node,
              transfer,
              resolution.relocated.nodes,
            ),
            occurrence,
          );
      }
    }
    if (side === "after") pending[besideAt] = handed;
    else {
      const occurrence = out[besideAt];
      if (occurrence === undefined) return;
      carryResolutionState(resolution, beside, handed);
      out[besideAt] = occurrenceOf(handed, occurrence);
    }
  };
  /**
   * Kept markers beside the rejected insertion at `index` that name it as
   * their cut's piece go to `beside`, pending content made after it beside
   * its record that carries, on its far side, a join handed to it from
   * content made inside that record: rejecting it takes them into that
   * record, as rejecting it after this content goes does.
   */
  /**
   * Whether `node`, text joining only plain runs, holds on `side` a seam
   * that waits on its own rejection: it refused the join there, closed
   * toward that side.
   */
  const waitsOnOwnRejection = (
    node: TrackedWrapper,
    side: SourceOwnerSide,
  ): boolean =>
    node.resolutionJoins?.plainSides?.includes(side) === true &&
    (node.resolutionJoins.deferredRemove ?? []).some(
      ({ blockers }) => blockers.length === 1 && blockers[0] === node.info.id,
    );
  const handKeptAcrossBeside = (
    index: number,
    node: TrackedWrapper,
    beside: InlineNode | undefined,
    side: SourceOwnerSide,
  ): void => {
    const far = side === "after" ? "before" : "after";
    if (
      beside === undefined ||
      !isTrackedWrapper(beside) ||
      !isAddedRevision(beside) ||
      resolution.ids.has(beside.info.id) ||
      beside.resolutionJoins === undefined ||
      beside.resolutionJoins[side] !== 0 ||
      beside.resolutionJoins.remove !== 0 ||
      ((beside.resolutionJoins.handedFrom?.[far] === undefined ||
        recordJoin(beside.resolutionJoins, far) === 0) &&
        !waitsOnOwnRejection(beside, far)) ||
      (beside.info.date ?? "") <= (node.info.date ?? "")
    )
      return;
    handKeptBeside({ index, side, from: node.info.id, to: beside.info.id });
  };
  /**
   * Rejecting an insertion cancels a pending insertion's join facing it:
   * that of an earlier insertion the rejected content was made inside a
   * piece of (joined to it on that side), and, when the rejection keeps
   * nothing there, that of later content made inside a piece of the
   * rejected one. Accepting the joined insertion first leaves its join
   * nothing to take once the other content goes; rejecting that content
   * first must not leave the join to reach past its place, so the result
   * does not depend on the order. Boundaries the rejection keeps are a
   * piece the later content's join still takes, unless that join counts the
   * rejected wrapper alone (`laterInWrapper`): they stood inside it.
   */
  const retireFacingJoins = (
    index: number,
    node: TrackedWrapper,
    made: "earlier" | "later" | "laterInWrapper",
  ): KeptRunSides => {
    const joins = node.resolutionJoins;
    const date = node.info.date ?? "";
    const facesNode = (
      neighbour: InlineNode | undefined,
      side: "before" | "after",
    ): neighbour is TrackedWrapper => {
      if (
        neighbour === undefined ||
        !isTrackedWrapper(neighbour) ||
        !isAddedRevision(neighbour) ||
        resolution.ids.has(neighbour.info.id) ||
        (neighbour.resolutionJoins?.[side] ?? 0) === 0 ||
        holdsSeamJoin(neighbour, side)
      )
        return false;
      const neighbourDate = neighbour.info.date ?? "";
      if (made === "later") return neighbourDate > date;
      // A join closed to records there counts no wrapper: it takes the kept
      // boundaries that name its side.
      if (made === "laterInWrapper")
        return (
          neighbourDate > date &&
          neighbour.resolutionJoins?.[side] === 1 &&
          neighbour.resolutionJoins.plainSides?.includes(side) !== true
        );
      const toward = side === "after" ? "before" : "after";
      const own = joins?.[toward] ?? 0;
      if (neighbourDate >= date || own === 0) return false;
      // An asymmetric source cut joins its own deeper piece on the far
      // side. Removing the insertion made in that piece exposes the
      // original cut again. A handed-over join belongs to a later edit.
      const source = neighbour.resolutionJoins;
      return !(
        source !== undefined &&
        source[side] === source.remove &&
        source[toward] > source.remove &&
        source.handedFrom === undefined &&
        own > source[toward]
      );
    };
    // Content made inside the rejected one stands in the record it was joined
    // to beyond it, and keeps that join, without the rejected one's wrapper.
    // That join can be recorded by the pending insertion beyond it, made
    // inside that record, toward the rejected one.
    const fromBeyond = {
      before: pendingJoinFacing(out.at(-1)?.node, "before", resolution),
      after: pendingJoinFacing(pending[index + 1], "after", resolution),
    };
    const beyond = (
      neighbour: TrackedWrapper,
      side: SourceOwnerSide,
    ): number =>
      made === "later"
        ? Math.min(
            (neighbour.resolutionJoins?.[side] ?? 0) - 1,
            Math.max(
              joins === undefined ? 0 : recordJoin(joins, side),
              fromBeyond[side],
            ),
          )
        : 0;
    // A pending insertion across the rejected content, made inside its record
    // and cutting it, keeps boundaries once rejected that stand inside that
    // record: rejected first, its boundaries go into the piece this content
    // holds, and this rejection then hands them to the join facing it. The
    // join stays to take them, closed to records.
    const cutInsideAcross = (side: SourceOwnerSide): boolean => {
      if (made !== "later") return false;
      const across = side === "before" ? out.at(-1)?.node : pending[index + 1];
      const toward = side === "before" ? "after" : "before";
      return (
        across !== undefined &&
        isTrackedWrapper(across) &&
        isAddedRevision(across) &&
        (across.info.date ?? "") > date &&
        across.resolutionJoins !== undefined &&
        across.resolutionJoins[toward] === 0 &&
        across.resolutionJoins.remove > 0 &&
        heldRangeBoundaries(across.content).length > 0
      );
    };
    // Kept markers beyond it naming its side hold a piece of their cut that
    // its join there, closed to records, takes. Content made inside it holds
    // a piece of that record too: it takes the join, closed the same way,
    // and the markers' name, as accepting it after this content goes keeps
    // them in its piece.
    const handed = { before: false, after: false };
    const retiredFacing = (
      neighbour: TrackedWrapper,
      side: SourceOwnerSide,
    ): InlineNode => {
      const depth =
        made === "later" && joins !== undefined && namesSide(index, side)
          ? Math.min((neighbour.resolutionJoins?.[side] ?? 0) - 1, joins[side])
          : 0;
      if (depth <= 0) {
        // Its join still reaches the record past the rejected content: the
        // markers that content held a piece for name its side now, as they
        // do when they are kept after the rejection.
        const farMarker =
          side === "before" ? out.at(-1)?.node : pending[index + 1];
        // An older insertion still wraps the record beyond this one. Its
        // wrapper replaces this wrapper in the facing join until it too goes.
        const through = beyond(neighbour, side);
        const reaches =
          through > 0 &&
          farMarker !== undefined &&
          isAddedRevision(farMarker) &&
          (farMarker.info.date ?? "") < date &&
          (joins?.[side] ?? 0) > through
            ? through + 1
            : through;
        if (
          reaches > 0 &&
          farMarker !== undefined &&
          keptCutHeldBy(farMarker, {
            side: side === "before" ? "after" : "before",
            id: node.info.id,
          })
        ) {
          handKeptBeside({
            index,
            side,
            from: node.info.id,
            to: neighbour.info.id,
          });
          handed[side] = true;
        }
        const closedDepth = (neighbour.resolutionJoins?.[side] ?? 0) - 1;
        if (reaches === 0 && closedDepth > 0 && cutInsideAcross(side))
          return withJoinClosed(neighbour, side, closedDepth);
        const retired = withJoinRetired(neighbour, side, reaches);
        // The join reaching past the rejected content is that content's, an
        // older change's, now handed to the content made inside it. Content
        // beyond made after the rejected one stands beside its record, not in
        // it: the join keeps that origin to pass it by.
        if (
          reaches === 0 ||
          farMarker === undefined ||
          !isTrackedWrapper(farMarker) ||
          (farMarker.info.date ?? "") <= date ||
          !isTrackedWrapper(retired) ||
          retired.resolutionJoins === undefined
        )
          return retired;
        return withJoins(retired, {
          handedFrom: Object.assign({}, retired.resolutionJoins.handedFrom, {
            [side]: "older",
          }),
        });
      }
      handKeptBeside({
        index,
        side,
        from: node.info.id,
        to: neighbour.info.id,
      });
      handed[side] = true;
      return withJoinClosed(neighbour, side, depth);
    };
    // A join can still face the removed revision across markers that
    // name it. Retire it against the source record, before the pending
    // insertion could use that join to absorb the markers into its payload.
    let before = out.length - 1;
    let after = index + 1;
    if (made === "later") {
      for (
        let marker = out[before]?.node;
        marker !== undefined &&
        keptCutHeldBy(marker, { side: "after", id: node.info.id });
        marker = out[before]?.node
      )
        before -= 1;
      for (
        let marker = pending[after];
        marker !== undefined &&
        keptCutHeldBy(marker, { side: "before", id: node.info.id });
        marker = pending[after]
      )
        after += 1;
    }
    // Content made beside the rejected one's record after it, joined to
    // nothing, leaves the join facing it across that content: rejecting the
    // content first would leave them side by side.
    const besideAfterIt = (beside: InlineNode | undefined): boolean =>
      made === "later" &&
      isBesideContent(beside) &&
      !resolution.ids.has(beside.info.id) &&
      (beside.info.date ?? "") > date;
    // A join made after that content faces the content, not the rejected one
    // beyond it.
    const facesAcross = (
      neighbour: InlineNode | undefined,
      side: SourceOwnerSide,
      between: readonly (InlineNode | undefined)[],
    ): boolean =>
      facesNode(neighbour, side) &&
      between.every(
        (beside) =>
          beside !== undefined &&
          isTrackedWrapper(beside) &&
          (beside.info.date ?? "") > (neighbour.info.date ?? ""),
      );
    let facingBefore = before;
    while (besideAfterIt(out[facingBefore]?.node)) facingBefore -= 1;
    if (
      !facesAcross(
        out[facingBefore]?.node,
        "after",
        out.slice(facingBefore + 1, before + 1).map((entry) => entry?.node),
      )
    )
      facingBefore = before;
    let facingAfter = after;
    while (besideAfterIt(pending[facingAfter])) facingAfter += 1;
    if (
      !facesAcross(
        pending[facingAfter],
        "before",
        pending.slice(after, facingAfter),
      )
    )
      facingAfter = after;
    const previous = out[facingBefore];
    const previousNode = previous?.node;
    const previousFaces = facesNode(previousNode, "after");
    if (previous !== undefined && previousFaces) {
      const retired = retiredFacing(previousNode, "after");
      carryResolutionState(resolution, previousNode, retired);
      out[facingBefore] = occurrenceOf(retired, previous);
    } else handKeptAcrossBeside(index, node, out[before]?.node, "after");
    const next = pending[facingAfter];
    const nextFaces = facesNode(next, "before");
    if (nextFaces) pending[facingAfter] = retiredFacing(next, "before");
    else handKeptAcrossBeside(index, node, next, "before");
    if (made !== "later") return handed;
    const crossingBefore = crossingJoin({
      index,
      side: "after",
      facing: previousFaces,
    });
    const crossedAt =
      crossingBefore === undefined
        ? undefined
        : before - crossingBefore.between;
    const crossed = crossedAt === undefined ? undefined : out[crossedAt];
    if (
      crossedAt !== undefined &&
      crossed !== undefined &&
      isTrackedWrapper(crossed.node) &&
      crossed.node.info.id === crossingBefore?.id
    ) {
      const retired = withJoinRetired(crossed.node, "after", 0);
      carryResolutionState(resolution, crossed.node, retired);
      out[crossedAt] = occurrenceOf(retired, crossed);
    }
    const crossingAfter = crossingJoin({
      index,
      side: "before",
      facing: nextFaces,
    });
    const crossingAt =
      crossingAfter === undefined
        ? undefined
        : index + 1 + crossingAfter.between;
    const crossing = crossingAt === undefined ? undefined : pending[crossingAt];
    if (crossingAt !== undefined && crossing !== undefined)
      pending[crossingAt] = withJoinRetired(crossing, "before", 0);
    return handed;
  };
  type CrossingJoinOptions = {
    /** The rejected content's place in `nodes`. */
    index: number;
    /** The side of the insertion whose join faces the content. */
    side: SourceOwnerSide;
    /** Whether the insertion beside the content took that join as facing. */
    facing: boolean;
  };
  /**
   * The pending insertion whose join on `side` reaches the place of content
   * a rejection removes, keeping nothing: beside it, where the join does not
   * face it as a piece the insertion was made inside, or past insertions
   * made after it and joined to nothing toward it, which stand inside its
   * join. Once the content goes the join meets what lies across its place;
   * where that is nothing but more such insertions up to the edge of the
   * list, it meets no record, as it meets none when they are resolved first.
   * Its revision id, and how many insertions stand between it and the
   * content.
   */
  const crossingJoin = ({
    index,
    side,
    facing,
  }: CrossingJoinOptions): { id: number; between: number } | undefined => {
    const toward = side === "before" ? "after" : "before";
    const outward = side === "before" ? 1 : -1;
    // The side not yet resolved reads as it stands now; the resolved side
    // as it stood, where a change this resolution removes stops the search.
    const standing = (at: number): InlineNode | undefined =>
      at > index ? pending[at] : nodes[at];
    const unresolved = (
      candidate: InlineNode | undefined,
    ): candidate is TrackedWrapper =>
      candidate !== undefined &&
      isTrackedWrapper(candidate) &&
      isAddedRevision(candidate) &&
      !resolution.ids.has(candidate.info.id);
    // Markers such an insertion keeps once rejected stand at the join's
    // place, and the join still takes them.
    const keepsNothing = (candidate: TrackedWrapper): boolean =>
      heldRangeBoundaries(candidate.content).length === 0;
    let at = index + outward;
    let earliest: string | undefined;
    for (
      let candidate = standing(at);
      unresolved(candidate) &&
      keepsNothing(candidate) &&
      candidate.resolutionJoins?.[toward] === 0 &&
      ((at === index + outward && facing) ||
        candidate.resolutionJoins[side] === 0);
      candidate = standing(at)
    ) {
      const when = candidate.info.date ?? "";
      if (earliest === undefined || when < earliest) earliest = when;
      at += outward;
    }
    const node = standing(at);
    if (
      (at === index + outward && facing) ||
      !unresolved(node) ||
      (node.resolutionJoins?.[side] ?? 0) === 0 ||
      holdsSeamJoin(node, side)
    )
      return undefined;
    const since = node.info.date ?? "";
    if (earliest !== undefined && earliest <= since) return undefined;
    let acrossAt = index - outward;
    for (
      let candidate = standing(acrossAt);
      unresolved(candidate) &&
      (candidate.info.date ?? "") > since &&
      candidate.resolutionJoins?.[toward] === 0 &&
      keepsNothing(candidate);
      candidate = standing(acrossAt)
    )
      acrossAt -= outward;
    return standing(acrossAt) === undefined
      ? { id: node.info.id, between: Math.abs(at - index) - 1 }
      : undefined;
  };
  /**
   * Whether the removed insertion at `index` holds, by its join on `side`
   * closed to records, the piece of the kept markers standing there: they
   * name its side.
   */
  const namesSide = (index: number, side: SourceOwnerSide): boolean => {
    const node = pending[index];
    if (node === undefined || !isTrackedWrapper(node)) return false;
    const joins = node.resolutionJoins;
    if (
      joins === undefined ||
      joins[side] === 0 ||
      joins.plainSides?.includes(side) !== true
    )
      return false;
    const marker = side === "before" ? out.at(-1)?.node : pending[index + 1];
    return (
      marker !== undefined &&
      standsInKeptCut(marker) &&
      keptCutPiece(marker) === (side === "before" ? "after" : "before") &&
      keptCutHeldBy(marker, {
        side: side === "before" ? "after" : "before",
        id: node.info.id,
      })
    );
  };
  /**
   * The kept markers whose piece the rejected insertion at `index` holds by
   * its join on one side, closed to records, moved into the record standing
   * across it that its join on the other side reaches, as deep as both
   * joins go: that record holds a piece of their cut too. Rejecting the
   * insertion before that record's own insertion was accepted hands their
   * name to it (see {@link retireFacingJoins}), and accepting it then
   * places them there. The sides whose markers moved.
   */
  const placeNamedKeptAcross = (index: number): KeptRunSides => {
    const placed = { before: false, after: false };
    const node = pending[index];
    if (node === undefined || !isTrackedWrapper(node)) return placed;
    const joins = node.resolutionJoins;
    if (joins === undefined) return placed;
    const names = (
      marker: InlineNode | undefined,
      piece: "before" | "after",
    ): boolean =>
      marker !== undefined &&
      standsInKeptCut(marker) &&
      keptCutPiece(marker) === piece &&
      keptCutHeldBy(marker, { side: piece, id: node.info.id });
    const holds = (record: InlineNode | undefined): record is InlineNode =>
      record !== undefined &&
      !isTrackedWrapper(record) &&
      !isStandingBoundary(record) &&
      childNodes(record) !== undefined;
    const consumed = (markers: readonly InlineNode[]) =>
      markers.map((marker) =>
        withKeptCutPieceConsumed(marker, resolution.relocated.nodes),
      );
    // A surviving insertion across the removed holder can own the join
    // toward it. Accepting that insertion first would hand the join to the
    // holder, so its kept markers would go across into the accepted record.
    const handAcross = (side: SourceOwnerSide): void => {
      if (!namesSide(index, side)) return;
      const before = side === "before";
      const other = before ? pending[index + 1] : out.at(-1)?.node;
      const marker = before ? out.at(-1)?.node : pending[index + 1];
      if (
        other === undefined ||
        !isAddedRevision(other) ||
        marker === undefined ||
        other.resolutionJoins === undefined
      )
        return;
      const when = other.info.date ?? "";
      const keptFrom = keptCutFrom(marker);
      if (keptFrom === undefined || when <= keptFrom) return;
      const far = before ? "after" : "before";
      const across = recordJoin(joins, far);
      const nextJoin = other.resolutionJoins;
      const holderDate = node.info.date ?? "";
      const meetingDepth = (receiver: InlineNode | undefined) =>
        before
          ? alikeDepth(node.content.at(-1), receiver)
          : alikeDepth(receiver, node.content.at(0));
      let handed: InlineNode;
      if (when > holderDate) {
        // A later insertion joined to nothing interrupts the source cut. Its
        // acceptance leaves the markers where they stand. Removing it lets
        // its two sides meet again, as far as the surviving record matches.
        if (
          across === 0 ||
          nextJoin.before !== 0 ||
          nextJoin.after !== 0 ||
          nextJoin.remove !== 0 ||
          nextJoin.deferredRemove !== undefined
        )
          return;
        const step = before ? 1 : -1;
        const at = (offset: number) =>
          before ? pending[offset] : out[offset]?.node;
        let beyondAt = before ? index + 2 : out.length - 2;
        let beyond = at(beyondAt);
        while (
          beyond !== undefined &&
          isTrackedWrapper(beyond) &&
          resolution.ids.has(beyond.info.id) &&
          removesContent(beyond, resolution.decision)
        ) {
          beyondAt += step;
          beyond = at(beyondAt);
        }
        const facingEdge = before ? 0 : -1;
        const receiver =
          beyond !== undefined && isAddedRevision(beyond)
            ? beyond.content.at(facingEdge)
            : beyond;
        const depth = Math.min(joins[side], across, meetingDepth(receiver));
        if (depth === 0) return;
        const deferred = resolution.ids.has(other.info.id)
          ? { before: depth, after: depth }
          : { deferredRemove: [{ depth, blockers: [other.info.id] }] };
        handed = Object.assign({}, other, {
          resolutionJoins: { ...nextJoin, plainSides: [side], ...deferred },
        });
      } else {
        if (when === holderDate || resolution.ids.has(other.info.id)) return;
        const facing = recordJoin(nextJoin, side);
        const shared = meetingDepth(
          before ? other.content.at(0) : other.content.at(-1),
        );
        const depth = Math.min(
          joins[side],
          Math.max(facing, across),
          shared === 0 ? across : shared,
        );
        if (depth === 0) return;
        handed = withJoinClosed(other, side, depth);
      }
      handKeptBeside({ index, side, from: node.info.id, to: other.info.id });
      if (before) pending[index + 1] = handed;
      else {
        const previous = out.at(-1);
        if (previous !== undefined) {
          carryResolutionState(resolution, other, handed);
          out[out.length - 1] = occurrenceOf(handed, previous);
        }
      }
      placed[side] = true;
    };
    handAcross("before");
    handAcross("after");
    if (namesSide(index, "before") && recordJoin(joins, "after") > 0) {
      const record = pending[index + 1];
      let start = out.length;
      while (names(out[start - 1]?.node, "after")) start -= 1;
      const into = holds(record)
        ? withBoundariesAtEdge(
            record,
            consumed(out.slice(start).map(({ node: marker }) => marker)),
            Math.min(joins.before, joins.after),
            "start",
          )
        : undefined;
      if (into !== undefined) {
        pending[index + 1] = into;
        out.splice(start);
        placed.before = true;
      } else if (
        record !== undefined &&
        isTrackedWrapper(record) &&
        resolution.ids.has(record.info.id) &&
        removesContent(record, resolution.decision)
      ) {
        // Pass the markers to the next removal even when it has no join
        // to close. Its removal then routes them as in separate decisions.
        handKeptBeside({
          index,
          side: "before",
          from: node.info.id,
          to: record.info.id,
        });
        if (record.resolutionJoins !== undefined)
          pending[index + 1] = withJoinClosed(record, "before", joins.before);
        placed.before = true;
      }
    }
    // The record before it may be content this resolution accepted, whose
    // own join toward it recorded the seam they meet at.
    const joinedBefore = Math.max(
      recordJoin(joins, "before"),
      exactSeams.get(out.length) ?? 0,
    );
    if (namesSide(index, "after") && joinedBefore > 0) {
      const previous = out.at(-1);
      const record = previous?.node;
      let end = index + 1;
      while (names(pending[end], "before")) end += 1;
      const into = holds(record)
        ? withBoundariesAtEdge(
            record,
            consumed(pending.slice(index + 1, end)),
            Math.min(joinedBefore, joins.after),
            "end",
          )
        : undefined;
      if (previous !== undefined && into !== undefined) {
        carryResolutionState(resolution, previous.node, into);
        out[out.length - 1] = occurrenceOf(into, previous);
        for (let at = index + 1; at < end; at += 1) placedInside.add(at);
        placed.after = true;
      }
    }
    return placed;
  };
  /**
   * The pending insertion at `index`, emptied by this resolution of the
   * changes it held while it stays pending, hands its joins on as accepting
   * it does: a pending insertion beside it, of the record it was made in,
   * takes its join toward the other side, a level less deep for its own
   * wrapper, where something there joins it.
   */
  const handEmptiedJoin = (index: number): void => {
    const node = pending[index];
    const joins =
      node !== undefined && isTrackedWrapper(node)
        ? node.resolutionJoins
        : undefined;
    if (joins === undefined) return;
    const takes = (beside: InlineNode | undefined): beside is TrackedWrapper =>
      beside !== undefined &&
      isTrackedWrapper(beside) &&
      isAddedRevision(beside) &&
      beside.resolutionJoins !== undefined &&
      !resolution.ids.has(beside.info.id);
    const next = pending[index + 1];
    const throughAfter = Math.min(recordJoin(joins, "before"), joins.after - 1);
    if (takes(next) && throughAfter > 0)
      pending[index + 1] = handJoin({
        node: next,
        side: "before",
        depth: throughAfter,
      }).node;
    const previous = out.at(-1);
    const throughBefore = Math.min(
      recordJoin(joins, "after"),
      joins.before - 1,
    );
    if (previous !== undefined && takes(previous.node) && throughBefore > 0) {
      const handed = handJoin({
        node: previous.node,
        side: "after",
        depth: throughBefore,
      }).node;
      carryResolutionState(resolution, previous.node, handed);
      out[out.length - 1] = occurrenceOf(handed, previous);
    }
  };
  /**
   * The rejected insertion at `index`, holding no boundaries, joined on both
   * sides where the record on one side is no pending insertion: resolving
   * that content handed it the join there (no facing join keeps it, see
   * {@link retireFacingJoins}). The change on its other side takes the join
   * across its place, as resolving that content after this rejection hands
   * it on.
   */
  /**
   * The join a removed insertion joined on one side only carries to kept
   * markers on its other side that name it as their cut's piece: they stood
   * inside the record that join belongs to, across content made beside it.
   */
  const heldAcrossJoin = (
    node: TrackedWrapper,
    index: number,
    joins: NonNullable<TrackedWrapper["resolutionJoins"]>,
    before: InlineNode | undefined,
    after: InlineNode | undefined,
  ): number => {
    if (
      recordJoin(joins, "after") === 0 &&
      after !== undefined &&
      keptCutHeldBy(after, { side: "before", id: node.info.id })
    )
      return effectiveJoin(index, "before", recordJoin(joins, "before"));
    if (
      recordJoin(joins, "before") === 0 &&
      before !== undefined &&
      keptCutHeldBy(before, { side: "after", id: node.info.id })
    )
      return effectiveJoin(index, "after", recordJoin(joins, "after"));
    return 0;
  };
  /**
   * Removed content joined to nothing on one side whose join on the other was
   * handed to it, from content of a record it was made beside, passes that
   * join on to the pending piece of the record beyond it: the join is the
   * record's, and rejecting the content leaves the two to meet.
   */
  const handHandedJoinOn = (
    index: number,
    node: TrackedWrapper,
    joins: NonNullable<TrackedWrapper["resolutionJoins"]>,
  ): void => {
    const handedSide = (["before", "after"] as const).find(
      (side) =>
        joins[side === "before" ? "after" : "before"] === 0 &&
        joins.handedFrom?.[side] === "older",
    );
    if (handedSide === undefined) return;
    const depth = recordJoin(joins, handedSide);
    if (depth === 0) return;
    const receiver =
      handedSide === "before" ? pending[index + 1] : out.at(-1)?.node;
    if (
      receiver === undefined ||
      !isTrackedWrapper(receiver) ||
      !isAddedRevision(receiver) ||
      (resolution.ids.has(receiver.info.id) &&
        (handedSide === "after" ||
          resolution.decision !== REVISION_DECISIONS.REJECT)) ||
      receiver.resolutionJoins === undefined ||
      (receiver.info.date ?? "") > (node.info.date ?? "") ||
      alikeAcross(
        node,
        handedSide,
        handedSide === "before" ? out.at(-1)?.node : pending[index + 1],
      )
    )
      return;
    const handed = handJoin({ node: receiver, side: handedSide, depth }).node;
    carryResolutionState(resolution, receiver, handed);
    if (handedSide === "before") pending[index + 1] = handed;
    else {
      const occurrence = out.at(-1);
      if (occurrence !== undefined)
        out[out.length - 1] = occurrenceOf(handed, occurrence);
    }
  };
  const handRemovedJoinOn = (index: number): void => {
    const node = pending[index];
    if (node === undefined || !isTrackedWrapper(node)) return;
    const joins = node.resolutionJoins;
    if (joins === undefined || joins.remove !== 0) return;
    const depth = Math.min(
      recordJoin(joins, "before"),
      recordJoin(joins, "after"),
    );
    if (depth === 0) {
      handHandedJoinOn(index, node, joins);
      return;
    }
    const takes = (beside: InlineNode | undefined): beside is TrackedWrapper =>
      beside !== undefined &&
      isTrackedWrapper(beside) &&
      isAddedRevision(beside) &&
      beside.resolutionJoins !== undefined &&
      !resolution.ids.has(beside.info.id);
    const previous = out.at(-1);
    const next = pending[index + 1];
    if (previous === undefined || next === undefined) return;
    // Content made after it beside its record takes none of that record's
    // join (see {@link besideAlikeRecord}).
    const madeBesideAlike = (
      beside: InlineNode,
      edge: "start" | "end",
      piece: InlineNode,
    ): boolean =>
      isTrackedWrapper(beside) &&
      (beside.info.date ?? "") > (node.info.date ?? "") &&
      besideAlikeRecord(beside, edge, piece);
    // Kept markers beyond it naming its side as their cut's piece go to a
    // pending removal across its place holding a piece of that record, with
    // the join toward them, as they do when they are kept after it goes.
    const pendingRemoval = (
      beside: InlineNode | undefined,
    ): beside is TrackedWrapper =>
      beside !== undefined &&
      isRemovedRevisionNode(beside) &&
      !resolution.ids.has(beside.info.id);
    if (
      pendingRemoval(previous.node) &&
      keptCutHeldBy(next, { side: "before", id: node.info.id })
    ) {
      handKeptBeside({
        index,
        side: "after",
        from: node.info.id,
        to: previous.node.info.id,
      });
      const joined = withRemovalJoinToward(previous.node, "after", depth);
      carryResolutionState(resolution, previous.node, joined);
      out[out.length - 1] = occurrenceOf(joined, previous);
      return;
    }
    if (
      pendingRemoval(next) &&
      keptCutHeldBy(previous.node, { side: "after", id: node.info.id })
    ) {
      handKeptBeside({
        index,
        side: "before",
        from: node.info.id,
        to: next.info.id,
      });
      pending[index + 1] = withRemovalJoinToward(next, "before", depth);
      return;
    }
    // An insertion this rejection removes too, not yet reached, takes it as
    // well: the boundaries its removal keeps go into the piece before them.
    const removedWithIt =
      isTrackedWrapper(next) &&
      isAddedRevision(next) &&
      next.resolutionJoins !== undefined &&
      resolution.ids.has(next.info.id);
    if (!takes(previous.node) && (takes(next) || removedWithIt)) {
      if (madeBesideAlike(next, "start", previous.node)) return;
      const handed = handJoin({ node: next, side: "before", depth }).node;
      carryResolutionState(resolution, next, handed);
      pending[index + 1] = handed;
      return;
    }
    if (takes(previous.node) && !takes(next)) {
      if (madeBesideAlike(previous.node, "end", next)) return;
      const handed = handJoin({
        node: previous.node,
        side: "after",
        depth,
      }).node;
      carryResolutionState(resolution, previous.node, handed);
      out[out.length - 1] = occurrenceOf(handed, previous);
    }
  };
  /**
   * The sides of the removed deletion at `index` whose kept markers name it
   * as their cut's piece and face, across its place, a pending insertion
   * joined toward its content: that insertion holds a piece of the record
   * the deleted content was, and keeps their name, as it does when the
   * deletion goes with the insertion holding it.
   */
  const namedKeptFacedAcross = (index: number): KeptRunSides => {
    const faced = { before: false, after: false };
    const node = pending[index];
    if (node === undefined || !isTrackedWrapper(node)) return faced;
    const joinedToward = (
      across: InlineNode | undefined,
      side: SourceOwnerSide,
    ): across is TrackedWrapper =>
      across !== undefined &&
      isTrackedWrapper(across) &&
      isAddedRevision(across) &&
      !resolution.ids.has(across.info.id) &&
      (across.resolutionJoins?.[side] ?? 0) > 0;
    const names = (marker: InlineNode | undefined, side: SourceOwnerSide) =>
      marker !== undefined &&
      keptCutPiece(marker) === side &&
      keptCutHeldBy(marker, { side, id: node.info.id });
    const before = out.at(-1)?.node;
    const after = pending[index + 1];
    if (names(before, "after") && joinedToward(after, "before")) {
      handKeptBeside({
        index,
        side: "before",
        from: node.info.id,
        to: after.info.id,
      });
      faced.before = true;
    }
    if (names(after, "before") && joinedToward(before, "after")) {
      handKeptBeside({
        index,
        side: "after",
        from: node.info.id,
        to: before.info.id,
      });
      faced.after = true;
    }
    return faced;
  };
  const recordExactSeam = (index: number, depth: number): void => {
    if (depth > 0)
      exactSeams.set(index, Math.max(exactSeams.get(index) ?? 0, depth));
  };
  /** Seams a removed revision recorded between the source pieces around it. */
  const removalSeams = new Set<number>();
  /**
   * Seams where accepted editor text joins, by its own join, the piece of a
   * record it continues: it merges with that piece as far as they are alike,
   * its plain runs included, as the direct edit does.
   */
  const payloadJoinSeams = new Set<number>();
  /**
   * Each insertion a seam handed a join, as the seams found it: a join
   * handed on one side is the record's, and leaves the insertion the
   * content made beside that record it was on the other.
   */
  const seamFound = new Map<number, TrackedWrapper>();
  /** Seams a kept revision's own joins recorded at its edges. */
  const keptJoinSeams = new Set<number>();
  /** The date of the earliest kept revision whose join recorded each seam. */
  const keptJoinDates = new Map<number, string>();
  /**
   * Seams whose kept revision's join there an older change handed it: the
   * record it joins was cut before that revision was made.
   */
  const keptJoinsHandedFromOlder = new Set<number>();
  const recordKeptJoin = (
    seam: number,
    node: TrackedWrapper,
    side: SourceOwnerSide,
  ): void => {
    keptJoinSeams.add(seam);
    if (node.resolutionJoins?.handedFrom?.[side] === "older")
      keptJoinsHandedFromOlder.add(seam);
    const date = node.info.date ?? "";
    const known = keptJoinDates.get(seam);
    if (known === undefined || date < known) keptJoinDates.set(seam, date);
  };
  /**
   * Of those a rejected deletion or move source recorded, the seams with its
   * own content just before them (its join after) or just after them (its
   * join before). That content is authored, not boundaries an earlier
   * rejection kept at the seam. (An accepted insertion's join can be one a
   * seam handed over to it, which its content stands inside.)
   */
  const ownContentBefore = new Set<number>();
  const ownContentAfter = new Set<number>();
  /** Those of them a removed insertion or move destination recorded. */
  const addedRemovalSeams = new Set<number>();
  /** The date of the earliest removed insertion that recorded each of them. */
  const removalDates = new Map<number, string>();
  /** Removal wrappers nested inside a removed insertion at each seam. */
  const seamInnerRemovals = new Map<number, TrackedWrapper[]>();
  const collectInnerRemovals = (
    items: readonly InlineNode[],
    found: TrackedWrapper[],
  ): void => {
    for (const child of items) {
      if (isRemovedRevisionNode(child)) {
        found.push(child);
        continue;
      }
      const nested = childNodes(child);
      if (nested !== undefined) collectInnerRemovals(nested, found);
    }
  };
  /** When the earliest removed change whose cut a seam records was made. */
  const cutDates = new Map<number, string>();
  /** The joins of the last removed insertion that recorded each of them. */
  const removalJoins = new Map<
    number,
    Record<SourceOwnerSide, number> & { type: "cut" | "carriedJoin" }
  >();
  const recordSourceSeam = (index: number, depth: number): void => {
    recordExactSeam(index, depth);
    if (depth > 0)
      sourceEdges.set(index, Math.max(sourceEdges.get(index) ?? 0, depth));
  };
  /** Seams beside an emptied container, where only its fold happens. */
  const folds: number[] = [];
  /**
   * The earliest revision the kept markers `out` holds from `start` to `end`
   * were kept from, as their cuts record it.
   */
  const keptFromIn = (start: number, end: number): string | undefined =>
    out
      .slice(Math.max(0, start), Math.max(0, end))
      .flatMap(({ node }) => keptCutFrom(node) ?? [])
      .toSorted()
      .at(0);
  /** The revision a kept marker `out` holds at `index` was kept from. */
  const keptFromAt = (index: number): string | undefined =>
    index < 0 || !isStandingBoundary(out[index]?.node)
      ? undefined
      : keptFromIn(index, index + 1);
  /**
   * Boundaries an earlier rejection kept standing at a seam this resolution
   * joins, by the seam's position: the date of the revision they were kept
   * from, how many of those standing there they are, and, where a kept
   * revision's own join takes the seam, the side of it that revision's
   * content is on, a piece of the record the rejection cut.
   */
  const exactKept = new Map<
    number,
    {
      from: string;
      count?: number;
      before?: number;
      after?: number;
      piece?: "before" | "after";
    }
  >();
  /**
   * The kept markers standing in a row from `from`, stepping by `step`, that
   * name `piece` as the side taking them: the earliest revision they were
   * kept from and how many boundaries they stand for.
   */
  const keptByPiece = (
    at: (index: number) => InlineNode | undefined,
    from: number,
    step: 1 | -1,
    { side, id }: { side: SourceOwnerSide; id: number },
  ): { from: string; count: number } | undefined => {
    const dates: string[] = [];
    let count = 0;
    for (let index = from; ; index += step) {
      const node = at(index);
      if (
        node === undefined ||
        !standsInKeptCut(node) ||
        keptCutPiece(node) !== side ||
        !keptCutHeldBy(node, { side, id })
      )
        break;
      const date = keptCutFrom(node);
      if (date !== undefined) dates.push(date);
      count += keptBoundaryCount([node]);
    }
    const earliest = dates.toSorted().at(0);
    return earliest === undefined ? undefined : { from: earliest, count };
  };
  /**
   * The kept markers standing beside the removed change at `index` that name
   * its side, or both sides, as their cut's piece: those `out` holds before
   * `before` and those after it in `pending`. Its removal consumes the name;
   * the earliest revision they were kept from and how many boundaries they
   * stand for. Those on a side whose name content made inside the change
   * took over (`handed`) keep it.
   */
  const takeKeptBeside = ({
    index,
    before,
    takesSeam,
    handed,
  }: {
    index: number;
    /** Where the markers `out` holds before the change end. */
    before: number;
    takesSeam: boolean;
    handed: KeptRunSides;
  }):
    | {
        from: string;
        count: number;
        before: number;
        after: number;
        piece?: SourceOwnerSide;
      }
    | undefined => {
    const holder = pending[index];
    if (holder === undefined || !isTrackedWrapper(holder)) return undefined;
    const dates: string[] = [];
    let count = 0;
    const counted = { before: 0, after: 0 };
    const boundaries = { before: 0, after: 0 };
    const take = (
      at: (position: number) => InlineNode | undefined,
      from: number,
      step: 1 | -1,
      piece: SourceOwnerSide,
      put: (position: number, node: InlineNode) => void,
      heir?: number,
    ): void => {
      const across = piece === "before" ? "after" : "before";
      let runEnd: number | undefined;
      let runFrom: string | undefined;
      for (let position = from; ; position += step) {
        const node = at(position);
        if (node === undefined || !standsInKeptCut(node)) return;
        const named = keptCutPiece(node);
        if (!keptCutHeldBy(node, { side: piece, id: holder.info.id })) return;
        if (named !== piece && (named !== "both" || !takesSeam)) return;
        // A marker already kept when its piece goes waits on the
        // insertion across it, just as when the piece went first.
        const cutFrom = keptCutFrom(node);
        // `put` only rewrites nodes already passed, never those ahead, so the
        // remembered run end stays valid until passed or `cutFrom` changes.
        if (
          runEnd === undefined ||
          (step === 1 ? position >= runEnd : position <= runEnd) ||
          cutFrom !== runFrom
        ) {
          let nextAt = position + step;
          while (true) {
            const candidate = at(nextAt);
            if (
              candidate === undefined ||
              !standsInKeptCut(candidate) ||
              !keptCutHeldBy(candidate, { side: piece, id: holder.info.id }) ||
              keptCutFrom(candidate) !== cutFrom
            )
              break;
            nextAt += step;
          }
          runEnd = nextAt;
          runFrom = cutFrom;
        }
        const next = at(runEnd);
        if (
          !takesSeam &&
          named === piece &&
          joinsPastMarker(next, across, cutFrom) &&
          !resolution.ids.has(next.info.id) &&
          next.resolutionJoins?.handedFrom?.[piece] === "older"
        ) {
          put(
            position,
            withKeptCutHoldersRecorded(
              withKeptCutPieceConsumed(node, resolution.relocated.nodes),
              across === "before"
                ? { before: next.info.id }
                : { after: next.info.id },
              resolution.relocated.nodes,
            ),
          );
          continue;
        }
        if (heir !== undefined) {
          put(
            position,
            withKeptCutHoldersRenamed(node, (id) =>
              id === holder.info.id ? heir : id,
            ),
          );
          continue;
        }
        const date = keptCutFrom(node);
        if (date !== undefined) dates.push(date);
        const boundaryCount = keptBoundaryCount([node]);
        count += boundaryCount;
        counted[piece] += 1;
        boundaries[piece === "after" ? "before" : "after"] += boundaryCount;
        put(
          position,
          withKeptCutPieceConsumed(node, resolution.relocated.nodes),
        );
      }
    };
    if (!handed.before)
      take(
        (position) => out[position]?.node,
        before - 1,
        -1,
        "after",
        (position, node) => {
          const occurrence = out[position];
          if (occurrence !== undefined)
            out[position] = occurrenceOf(node, occurrence);
        },
      );
    // A seam this insertion waited on with the one before it still waits on
    // that one: the markers it held at the seam pass to it.
    const left = itemBefore(out, before)?.node;
    const heir =
      !takesSeam &&
      left !== undefined &&
      isTrackedWrapper(left) &&
      isAddedRevision(left) &&
      !resolution.ids.has(left.info.id) &&
      (holder.resolutionJoins?.deferredRemove ?? []).some(
        ({ blockers, edge }) =>
          edge === undefined && blockers.includes(left.info.id),
      )
        ? left.info.id
        : undefined;
    if (!handed.after)
      take(
        (position) => pending[position],
        index + 1,
        1,
        "before",
        (position, node) => {
          pending[position] = node;
        },
        heir,
      );
    const earliest = dates.toSorted().at(0);
    if (earliest === undefined) return undefined;
    // Markers on one side only, whose holder's join across it was handed
    // to it by content made inside the record: that record's piece beyond
    // takes them, as it does once that content is accepted after them.
    const joins = holder.resolutionJoins;
    const piece = (["before", "after"] as const).find(
      (side) =>
        counted[side] > 0 &&
        counted[side === "before" ? "after" : "before"] === 0 &&
        joins !== undefined &&
        (joins.handedFrom?.[side] === "later" ||
          joinsPastMarker(holder, side, earliest)) &&
        recordJoin(joins, side) > 0,
    );
    return piece === undefined
      ? {
          from: earliest,
          count,
          before: boundaries.before,
          after: boundaries.after,
        }
      : {
          from: earliest,
          count,
          before: boundaries.before,
          after: boundaries.after,
          piece,
        };
  };
  /**
   * Boundaries kept from removed content just before a seam, and its depth.
   * They float as of the earliest revision their cuts record they were kept
   * from.
   */
  const floating = new Map<
    number,
    {
      count: number;
      depth: number;
      before: SourceOwner | undefined;
      after: SourceOwner | undefined;
      /** The tracked changes the removed content held. */
      spanning: readonly TrackedWrapper[];
      /** Kept markers held inside the removed insertion's records at each edge. */
      inEdgeRecords?: Record<"first" | "last", number>;
      /** Source containers of the removed insertion's edge records. */
      edgeContainers?: Record<"first" | "last", InlineNode | undefined>;
      /**
       * The side whose record is a piece of the record the removed content
       * cut by its own join: it takes them across from any record.
       */
      piece?: "before" | "after";
      /**
       * How deep the removed content's own join reaches into `piece`: the
       * piece holds them no deeper, whatever else the cut split.
       */
      pieceJoin?: number;
      /**
       * Set where the removal's cut came only from a seam deferred on it:
       * that seam joins the pieces either side only where they are alike,
       * and only then do they take the boundaries, as resolving the
       * deferring change after the removal leaves them standing.
       */
      cut?: "deferred";
      /**
       * Set where the cut goes on through pieces this resolution removes, as
       * deep as they cut the records it leaves: those records take them.
       */
      through?: true;
    }
  >();
  const emptiedBeside = keptRunsEmptiedBeside(pending, resolution);
  /**
   * The kept markers between the removal at `index`, joining nothing across
   * its place, and another piece of it, both accepted: the seam that waited
   * on the pieces goes with them, and the markers name none. The record the
   * pieces held was where they stood, so where it was itself a piece of the
   * record on one side they go into that one, as an insertion left standing
   * between the pieces keeps its boundaries once rejected.
   */
  const placeBetweenRemovedPieces = (
    node: TrackedWrapper,
    index: number,
  ): void => {
    let otherAt = index - 1;
    for (
      let between = pending[otherAt];
      between !== undefined && standsInKeptCut(between);
      between = pending[otherAt]
    )
      otherAt -= 1;
    const other = itemBefore(pending, otherAt + 1);
    if (
      other === undefined ||
      !isTrackedWrapper(other) ||
      !sameStamp(other, node) ||
      !resolution.ids.has(other.info.id) ||
      !removesContent(other, resolution.decision)
    )
      return;
    let count = 0;
    for (
      let last = out.at(-1);
      last !== undefined &&
      standsInKeptCut(last.node) &&
      (keptCutPiece(last.node) === "both" ||
        (count < index - otherAt - 1 &&
          keptCutPiece(last.node) === undefined &&
          (node.resolutionJoins?.before ?? 0) > 0 &&
          (keptCutFrom(last.node) ?? "") > (node.info.date ?? "")));
      last = itemBefore(out, out.length - count)
    ) {
      count += 1;
      out[out.length - count] = occurrenceOf(
        withKeptCutPieceConsumed(last.node, resolution.relocated.nodes),
        last,
      );
    }
    if (count === 0) return;
    const outer = {
      before: other.resolutionJoins?.before ?? 0,
      after: node.resolutionJoins?.after ?? 0,
      remove: 0,
    };
    const side = oneSidedKeptPiece(outer);
    if (side === undefined) return;
    floating.set(out.length, {
      count,
      depth: outer[side],
      before: side === "before" ? itemBefore(sourceOwners, otherAt) : undefined,
      after: side === "after" ? sourceOwners.at(index + 1) : undefined,
      spanning: [],
      piece: side,
    });
    folds.push(out.length);
  };
  const boundaryInsertionJoins = (node: InlineNode | undefined) => {
    if (
      node === undefined ||
      !isAddedRevision(node) ||
      resolution.ids.has(node.info.id) ||
      !node.content.every(isStandingBoundary)
    )
      return undefined;
    const joins = node.resolutionJoins;
    return joins !== undefined &&
      joins.before === 0 &&
      joins.after === 0 &&
      joins.openSides === undefined &&
      (joins.deferredRemove?.length ?? 0) === 0
      ? joins
      : undefined;
  };
  /**
   * Whether content put in later cut a removal this rejection restores, on
   * `side` of `node`, so that its join there is the outer edge's: the piece
   * carries the one its other piece holds toward the outside.
   */
  const cutsRestoredRemoval = (
    node: TrackedWrapper,
    index: number,
    side: SourceOwnerSide,
  ): boolean => {
    const step = side === "before" ? -1 : 1;
    let at = index + step;
    let cutWrapper = false;
    for (
      let between = pending[at];
      between !== undefined;
      between = pending[at]
    ) {
      if (
        !isTrackedWrapper(between) ||
        !isAddedRevision(between) ||
        (between.info.date ?? "") <= (node.info.date ?? "")
      )
        break;
      cutWrapper ||= (between.resolutionJoins?.remove ?? 0) > 0;
      at += step;
    }
    const other = pending[at];
    return (
      cutWrapper &&
      other !== undefined &&
      isRemovedRevisionNode(other) &&
      resolution.ids.has(other.info.id) &&
      sameStamp(node, other) &&
      other.resolutionJoins?.[side] === node.resolutionJoins?.[side]
    );
  };
  /**
   * How deep the content of a change this resolution keeps joins what stands
   * on `side` of it. An internal cut in a restored removal cannot inherit the
   * join recorded for the removal's outer edge. The join two pieces of one
   * insertion record toward each other counts the insertion's own wrapper
   * first: accepting both takes that level away.
   */
  const keptJoinDepth = (
    node: TrackedWrapper,
    index: number,
    side: SourceOwnerSide,
  ): number => {
    const depth = node.resolutionJoins?.[side] ?? 0;
    if (depth === 0) return depth;
    if (isRemovedRevisionNode(node))
      return cutsRestoredRemoval(node, index, side) ? 0 : depth;
    const step = side === "before" ? -1 : 1;
    let at = index + step;
    for (let kept = pending[at]; kept !== undefined; kept = pending[at]) {
      if (!standsInKeptCut(kept)) break;
      at += step;
    }
    let effective = depth;
    let cursor = at;
    while (effective > 0) {
      const removed = pending[cursor];
      if (
        removed === undefined ||
        !isTrackedWrapper(removed) ||
        !resolution.ids.has(removed.info.id) ||
        !removesContent(removed, resolution.decision) ||
        removed.resolutionJoins === undefined
      )
        break;
      const through = Math.max(
        removed.resolutionJoins[side],
        removed.resolutionJoins.remove,
      );
      effective = Math.min(effective, through);
      cursor += step;
    }
    const other = pending[at];
    const opposite = side === "before" ? "after" : "before";
    return effective > 0 &&
      other !== undefined &&
      isTrackedWrapper(other) &&
      resolution.ids.has(other.info.id) &&
      sameStamp(node, other) &&
      (other.resolutionJoins?.[opposite] ?? 0) > 0
      ? effective - 1
      : effective;
  };
  let changed = nodes !== listed;
  const enclosing: EnclosingHandoff[] = [];
  /** Kept markers already placed inside the content accepted before them. */
  const placedInside = new Set<number>();
  /**
   * The content of the accepted insertion at `index` with the kept boundaries
   * standing beside it that its join takes inside its own record, on a side
   * that join meets no record on: those naming its side, as deep as the join.
   */
  const withNamedKept = (
    content: readonly InlineNode[],
    source: TrackedWrapper,
    index: number,
  ): readonly InlineNode[] => {
    const {
      info: { id },
      resolutionJoins: joins,
    } = source;
    if (joins === undefined) return content;
    const takenInto = (
      record: InlineNode | undefined,
      markers: readonly InlineNode[],
      side: SourceOwnerSide,
    ): InlineNode | undefined => {
      const placed =
        record === undefined || isTrackedWrapper(record)
          ? undefined
          : withBoundariesAtEdge(
              record,
              markers.map((marker) =>
                withKeptCutPieceConsumed(marker, resolution.relocated.nodes),
              ),
              joins[side],
              side === "before" ? "start" : "end",
            );
      if (record !== undefined && placed !== undefined)
        carryResolutionState(resolution, record, placed);
      return placed;
    };
    const names = (
      node: InlineNode | undefined,
      piece: SourceOwnerSide,
    ): node is InlineNode =>
      node !== undefined &&
      standsInKeptCut(node) &&
      keptCutPiece(node) === piece &&
      keptCutHeldBy(node, { side: piece, id });
    let taking = [...content];
    if (joins.plainSides?.includes("before") === true) {
      let start = out.length;
      while (names(itemBefore(out, start)?.node, "after")) start -= 1;
      const first = taking.at(0);
      const placed = takenInto(
        first,
        out.slice(start).map(({ node }) => node),
        "before",
      );
      // A seam recorded among them stands where they do.
      const seamAmong = [...exactSeams.keys(), ...seams, ...folds].some(
        (at) => at > start,
      );
      if (placed !== undefined && !seamAmong) {
        out.splice(start);
        taking = [placed, ...taking.slice(1)];
      } else if (first !== undefined && isTrackedWrapper(first)) {
        handKeptBeside({ index, side: "before", from: id, to: first.info.id });
      }
    }
    if (joins.plainSides?.includes("after") === true) {
      let end = index + 1;
      while (names(pending[end], "before")) end += 1;
      const last = taking.at(-1);
      const placed = takenInto(last, pending.slice(index + 1, end), "after");
      if (placed !== undefined) {
        for (let at = index + 1; at < end; at += 1) placedInside.add(at);
        taking = [...taking.slice(0, -1), placed];
      } else if (last !== undefined && isTrackedWrapper(last)) {
        handKeptBeside({ index, side: "after", from: id, to: last.info.id });
      }
    }
    return taking;
  };
  /**
   * A change's join names the record that stood beside it when it was made.
   * Accepting another change can leave it facing a record of its own instead,
   * one of the two empty: the join would take that one for an emptied piece
   * of a record it is alike. It reaches only as deep as the accepted change
   * continues the record: a removal where it joins on beyond it, content put
   * in later on the side facing the join, or on either when it holds a single
   * record.
   */
  const closeJoinsAtEmptyRecord = (
    index: number,
    node: TrackedWrapper,
  ): void => {
    const joins = node.resolutionJoins;
    if (joins === undefined || joins.openSides !== undefined) return;
    const added = isAddedRevision(node);
    for (const step of [-1, 1] as const) {
      const at = index + step;
      const facing = step === 1 ? "before" : "after";
      const neighbour = pending[at];
      const met = added
        ? node.content.at(step === 1 ? -1 : 0)
        : pending[index - step];
      if (
        met === undefined ||
        neighbour === undefined ||
        !isTrackedWrapper(neighbour) ||
        neighbour.resolutionJoins === undefined ||
        (added && (node.info.date ?? "") <= (neighbour.info.date ?? ""))
      )
        continue;
      const inserted = isAddedRevision(neighbour);
      // Content that cut a record stands between the record's pieces.
      const cut = inserted && neighbour.resolutionJoins.remove > 0;
      const piece = recordAt(
        cut ? pending[at + step] : neighbour,
        step === 1 ? "start" : "end",
      );
      let limit = joins[added === (step === 1) ? "after" : "before"];
      // The one record it holds joins on from its other side too.
      if (added && node.content.length === 1)
        limit = Math.max(joins.before, joins.after);
      if (
        piece === undefined ||
        !(isEmptyContainer(met) || isEmptyContainer(piece)) ||
        !sameOwnFields(piece, met) ||
        (cut && !added) ||
        (inserted && limit > 0)
      )
        continue;
      const next = inserted
        ? withPlainSide(neighbour, facing)
        : withJoinRetired(neighbour, facing, limit);
      if (next === neighbour) continue;
      carryResolutionState(resolution, neighbour, next);
      pending[at] = next;
    }
  };
  if (resolution.decision === REVISION_DECISIONS.ACCEPT)
    for (const [index, node] of pending.entries())
      if (isTrackedWrapper(node) && resolution.ids.has(node.info.id))
        closeJoinsAtEmptyRecord(index, node);
  for (const [index, node] of pending.entries()) {
    if (placedInside.has(index)) continue;
    if (isTrackedWrapper(node) && resolution.ids.has(node.info.id)) {
      changed = true;
      if (removesContent(node, resolution.decision)) {
        const removedOwner =
          sourceOwners.at(index) ??
          panic("A removed source occurrence has an owner.");
        const joins = node.resolutionJoins;
        if (
          resolution.decision === REVISION_DECISIONS.REJECT &&
          isAddedRevision(node)
        )
          retireFacingJoins(index, node, "earlier");
        const firstRemoved = node.content.at(0);
        const lastRemoved = node.content.at(-1);
        if (
          !isAddedRevision(node) &&
          firstRemoved !== undefined &&
          lastRemoved !== undefined
        )
          closeCutsAtEmptiedPiece(
            { first: firstRemoved, last: lastRemoved },
            index,
            "deleted",
          );
        const removedDepth = joins?.remove ?? 0;
        // A one-sided prefix or suffix still belongs to the piece its join
        // names, even when removing it joins no records across its place.
        let beforeDepth = removedDepth;
        let afterDepth = removedDepth;
        if (joins !== undefined && removedDepth === 0) {
          const before = recordJoin(joins, "before");
          const after = recordJoin(joins, "after");
          beforeDepth = after === 0 ? before : 0;
          afterDepth = before === 0 ? after : 0;
        }
        if (
          resolution.decision === REVISION_DECISIONS.REJECT &&
          isAddedRevision(node) &&
          (beforeDepth > 0 || afterDepth > 0)
        ) {
          const before =
            index === 0
              ? undefined
              : (itemBefore(sourceOwners, index) ??
                panic("A preceding source occurrence has an owner."));
          const after = sourceOwners.at(index + 1);
          removedOwner.state = {
            type: "removed",
            adjacent: { before, after },
            routes: {
              before:
                before === undefined || beforeDepth === 0
                  ? undefined
                  : { owner: before, depth: beforeDepth },
              after:
                after === undefined || afterDepth === 0
                  ? undefined
                  : { owner: after, depth: afterDepth },
            },
          };
        } else if (
          resolution.decision === REVISION_DECISIONS.REJECT &&
          isAddedRevision(node) &&
          joins !== undefined &&
          joins.before === 0 &&
          joins.after === 0 &&
          joins.remove === 0
        ) {
          // New content joined to nothing either side is no piece of a
          // record: removing it, the records either side meet across its
          // place, so a seam beyond it reaches them as deep as it goes.
          const before = itemBefore(sourceOwners, index);
          const after = sourceOwners.at(index + 1);
          const through = (owner: SourceOwner | undefined) =>
            owner === undefined
              ? undefined
              : { owner, depth: Number.POSITIVE_INFINITY };
          removedOwner.state = {
            type: "removed",
            adjacent: { before, after },
            routes: { before: through(before), after: through(after) },
          };
        }
        const transfers = node.resolutionJoins?.retainedAfter ?? [];
        if (transfers.length > 0) {
          // Restore before resolving later wrappers, so their own source
          // references follow the fragment whose identity returned.
          const prefixLength = out.length;
          const restored = restoreRetainedIdentities({
            nodes: out
              .map(({ node: previous }) => previous)
              .concat(pending.slice(index + 1)),
            transfers,
            resolution,
          });
          resolution.outstanding.push(...restored.unmatched);
          // Restoring source IDs can make a previously unselected blocker
          // selected; recompute deferred facts against those actual identities.
          const prepared = prepareDeferredRemovals(restored.nodes, resolution);
          out.splice(
            0,
            out.length,
            ...prepared.slice(0, prefixLength).map((next, prefixIndex) => {
              const previous =
                out.at(prefixIndex) ??
                panic(
                  "Restoring source identities preserves every output occurrence.",
                );
              const restoredOccurrence: SourceOccurrence = {
                node: next,
                owner: previous.owner,
              };
              if (previous.source !== undefined)
                restoredOccurrence.source = previous.source;
              if (previous.payload === true) restoredOccurrence.payload = true;
              return restoredOccurrence;
            }),
          );
          pending.splice(
            index + 1,
            pending.length - index - 1,
            ...prepared.slice(prefixLength),
          );
        }
        // Removing a prefix that was all a cut record held hands the record's
        // identities to the piece cut off after it.
        for (const entry of node.resolutionJoins?.retainedEnclosing ?? [])
          enclosing.push({
            levels: entry.levels,
            transfer: { depth: 0, source: entry.source, target: entry.target },
          });
        const removalContent =
          resolution.decision === REVISION_DECISIONS.REJECT &&
          isAddedRevision(node)
            ? rejectCopyOriginAncestorsInNodes(node.content, 1)
            : node.content;
        const ownedCommentRanges =
          resolution.decision === REVISION_DECISIONS.REJECT &&
          resolution.pairedComments.size > 0
            ? pairedCommentRanges(removalContent)
            : NO_COMMENT_RANGES;
        const keptOf = (removed: readonly InlineNode[]) =>
          keptBoundaries(node, removed, index, ownedCommentRanges);
        // Each boundary kept from the removed content records that it stands
        // in the cut the removal made, as of the removed revision: a later
        // join takes it, where an authored or accepted one blocks the join.
        // Placing it inside a piece clears the record unless a pending change
        // meets it there, as does a resolution that leaves none beside it.
        const cut = { keptFrom: node.info.date ?? "" };
        const kept = keptOf(removalContent).map((boundary) =>
          isKeptBoundaryCarrier(boundary)
            ? withKeptCutsRecorded(boundary, cut, resolution.relocated.nodes)
            : boundary,
        );
        const handedKept =
          resolution.decision === REVISION_DECISIONS.REJECT &&
          isAddedRevision(node)
            ? retireFacingJoins(
                index,
                node,
                kept.length === 0 ? "later" : "laterInWrapper",
              )
            : { before: false, after: false };
        if (
          kept.length === 0 &&
          resolution.decision === REVISION_DECISIONS.REJECT &&
          isAddedRevision(node)
        )
          handRemovedJoinOn(index);
        const keptStart = out.length;
        appendUnowned(kept);
        // Kept boundaries float at the seam until the pieces either side are
        // resolved; the join then places them inside the piece it joins.
        // With the cut on one side only, the boundaries that go into that
        // piece are those before the removed content's first record past it,
        // that record's own included: one beyond that record stood outside
        // the record the piece continues.
        // A cut deferred by another edit can join the surrounding content.
        // It cannot give this removal's own boundaries solely to one side.
        let namedPiece: SourceOwnerSide | undefined;
        if (
          resolution.decision === REVISION_DECISIONS.REJECT &&
          joins !== undefined &&
          !resolution.deferredOnlyRemovals.has(joins)
        ) {
          namedPiece = oneSidedKeptPiece(joins);
          if (
            namedPiece === undefined &&
            (joins.remove > 0 || !joinHandedFromOlder(joins)) &&
            kept.length > 0
          ) {
            // When both joins are recorded, a unique matching container that
            // held a kept boundary identifies the surviving piece.
            const heldBy = (
              source: InlineNode | undefined,
              adjacent: InlineNode | undefined,
            ): boolean =>
              source !== undefined &&
              sameKeptContainer(source, adjacent) &&
              keptOf([source]).length > 0;
            const matchingBefore =
              recordJoin(joins, "before") > 0 &&
              heldBy(removalContent.at(0), out[keptStart - 1]?.node);
            const matchingAfter =
              recordJoin(joins, "after") > 0 &&
              heldBy(removalContent.at(-1), pending[index + 1]);
            if (matchingBefore !== matchingAfter)
              namedPiece = matchingBefore ? "before" : "after";
          }
        }
        // A removal cut with records on both sides routes its kept boundaries
        // through that cut. A one-sided join added by resolving intervening
        // content names the payload-facing side; the original cut's other
        // piece takes its boundary as resolving the removal first does.
        const oppositeNamedPiece = namedPiece === "before" ? "after" : "before";
        const farEdge = edgeRecord(
          removalContent,
          namedPiece === "before" ? "last" : "first",
        );
        const farOuter =
          namedPiece === "before"
            ? removalContent.at(-1)
            : removalContent.at(0);
        const farEdgeDepth =
          farOuter === undefined
            ? 0
            : edgeChain(farOuter, namedPiece === "before" ? "end" : "start")
                .length - 1;
        const splitPieceSelected = (): boolean =>
          nodes.some(
            (other) =>
              isTrackedWrapper(other) &&
              other !== node &&
              resolution.ids.has(other.info.id) &&
              sameStamp(node, other),
          );
        const namedJoin =
          namedPiece === undefined ? 0 : (joins?.[namedPiece] ?? 0);
        const piece =
          namedPiece !== undefined &&
          (joins?.remove ?? 0) > 0 &&
          (joins?.remove ?? 0) >= farEdgeDepth &&
          namedJoin > (joins?.remove ?? 0) &&
          (joins?.plainSides?.length ?? 0) === 0 &&
          index > 0 &&
          index + 1 < nodes.length &&
          farEdge !== undefined &&
          isKeptBoundaryCarrier(farEdge) &&
          // Reads the whole list, so it comes last.
          splitPieceSelected()
            ? oppositeNamedPiece
            : namedPiece;
        const records = removalContent.flatMap((child, at) =>
          childNodes(child) === undefined ? [] : [at],
        );
        const firstRecord = records.at(0);
        const lastRecord = records.at(-1);
        const keptEdgeRecord = (edge: "first" | "last"): number | undefined => {
          const first = edge === "first";
          const at = first ? firstRecord : lastRecord;
          const holder = at === undefined ? undefined : removalContent.at(at);
          if (
            !isAddedRevision(node) ||
            kept.length === 0 ||
            holder === undefined ||
            !isRemovedRevisionNode(holder) ||
            (holder.info.date ?? "") <= (node.info.date ?? "") ||
            keptOf([holder]).length > 0
          )
            return at;
          const holderJoins = holder.resolutionJoins;
          // A later deletion can hold the edge of the same source record,
          // with its surviving boundaries in the adjoining fragment.
          if (
            holderJoins === undefined ||
            recordJoin(holderJoins, first ? "after" : "before") === 0
          )
            return at;
          const adjoining = records.at(first ? 1 : -2);
          const source =
            adjoining === undefined ? undefined : removalContent.at(adjoining);
          return sameKeptContainer(
            source,
            recordAt(holder, first ? "end" : "start"),
          )
            ? adjoining
            : at;
        };
        const keptFirst = keptEdgeRecord("first");
        const keptLast = keptEdgeRecord("last");
        // A later removal may wrap a boundary beside the
        // source record. Its wrapper does not put the boundary in that record.
        const keptWithinEdgeRecord = (
          at: number,
          side: "start" | "end",
        ): InlineNode[] => {
          let record = removalContent.at(at);
          while (
            record !== undefined &&
            isRemovedRevisionNode(record) &&
            (record.info.date ?? "") > cut.keptFrom
          ) {
            const edge =
              side === "start" ? record.content.at(0) : record.content.at(-1);
            if (edge === undefined || childNodes(edge) === undefined) break;
            record = edge;
          }
          return record === undefined ? [] : keptOf([record]);
        };
        const keptInEdgeRecords = () => ({
          first:
            keptFirst === undefined ||
            keptOf(removalContent.slice(0, keptFirst)).length > 0
              ? 0
              : keptBoundaryCount(keptWithinEdgeRecord(keptFirst, "start")),
          last:
            keptLast === undefined ||
            keptOf(removalContent.slice(keptLast + 1)).length > 0
              ? 0
              : keptBoundaryCount(keptWithinEdgeRecord(keptLast, "end")),
        });
        const keptEdgeContainer = (
          recordIndex: number | undefined,
          edge: "start" | "end",
        ): InlineNode | undefined => {
          if (recordIndex === undefined) return undefined;
          const atStart = edge === "start";
          let record = removalContent.at(recordIndex);
          while (record !== undefined && isTrackedWrapper(record)) {
            // A marker beside the edge record cannot follow that record.
            const siblings = atStart
              ? record.content.slice(1)
              : record.content.slice(0, -1);
            if (keptOf(siblings).length > 0) return undefined;
            record = record.content.at(atStart ? 0 : -1);
          }
          return record;
        };
        // A cut closed on the other side was made across the whole content,
        // which stood inside the record it cut.
        let inside = kept.length;
        const joinedTo = (side: SourceOwnerSide): boolean =>
          piece === side && (joins?.[side] ?? 0) > 0;
        if (joinedTo("before") && keptFirst !== undefined)
          inside =
            keptOf(removalContent.slice(0, keptFirst)).length +
            keptWithinEdgeRecord(keptFirst, "start").length;
        else if (joinedTo("after") && keptLast !== undefined)
          inside =
            keptOf(removalContent.slice(keptLast + 1)).length +
            keptWithinEdgeRecord(keptLast, "end").length;
        // A rejected insertion naming its piece whose cut goes with the
        // pieces it split, removed by this resolution too, cuts nothing
        // across its place: as when those pieces go first, the piece its
        // join names takes what it kept.
        const cutRemains =
          (joins?.remove ?? 0) > 0 &&
          !(
            piece !== undefined &&
            resolution.decision === REVISION_DECISIONS.REJECT &&
            isAddedRevision(node) &&
            cutLevelsOnceResolved(node, index) === 0
          );
        if (
          inside > 0 &&
          resolution.decision === REVISION_DECISIONS.REJECT &&
          cutRemains
        ) {
          // Those it held stand first when the piece is before, last when after.
          const at =
            piece === "before"
              ? out.length - (kept.length - inside)
              : out.length;
          const enclosingCut = enclosingRecordCut(node, index);
          // A side meeting no piece of the cut has no record to take them.
          const closedOn = (side: SourceOwnerSide): boolean =>
            node.resolutionJoins?.plainSides?.includes(side) === true;
          // Its cut goes with new content it was made in, joined to nothing:
          // those it kept stand where it was, as they do once it is rejected
          // first. Otherwise the pieces around it route them to the record
          // the cut reaches, and the piece its own join names holds them as
          // deep as that join.
          const cutGoes =
            piece === undefined &&
            (enclosingCut?.depth === 0 ||
              (enclosingCut === undefined &&
                (madeInNewContent(node, index) ||
                  cutsEdgeOfRemovedInsertion(node, index)))) &&
            cutLevelsOnceResolved(node, index) === 0;
          const depth = Math.max(
            node.resolutionJoins?.remove ?? 0,
            enclosingCut?.depth ?? 0,
            piece === undefined || joins === undefined
              ? 0
              : recordJoin(joins, piece),
          );
          if (!cutGoes)
            floating.set(at, {
              count: inside,
              depth,
              before:
                index > 0 && !closedOn("before")
                  ? itemBefore(sourceOwners, index)
                  : undefined,
              after: closedOn("after") ? undefined : sourceOwners.at(index + 1),
              spanning: trackedWithin(node.content),
              ...(isAddedRevision(node) && {
                inEdgeRecords: keptInEdgeRecords(),
                edgeContainers: {
                  first: keptEdgeContainer(keptFirst, "start"),
                  last: keptEdgeContainer(keptLast, "end"),
                },
              }),
              // Accepting content beside this removed piece can leave its
              // recorded container join on one side only. The other side's
              // authored record is not part of that cut container.
              ...(piece === undefined ? {} : { piece }),
              ...(piece !== undefined &&
                joins !== undefined &&
                recordJoin(joins, piece) > 0 && {
                  pieceJoin: recordJoin(joins, piece),
                }),
              ...(piece === undefined && enclosingCut?.side !== undefined
                ? { piece: enclosingCut.side }
                : {}),
              ...(joins !== undefined &&
                resolution.deferredOnlyRemovals.has(joins) && {
                  cut: "deferred" as const,
                }),
            });
        }
        // A rejected insertion joined on one side only, made inside a piece of
        // the record there, cuts nothing across its place: the boundaries it
        // kept inside that record go into the piece beside it now, as deep as
        // its join, as they do when its content goes with a cut it holds.
        const placedOneSided =
          inside > 0 &&
          piece !== undefined &&
          !cutRemains &&
          resolution.decision === REVISION_DECISIONS.REJECT &&
          isAddedRevision(node) &&
          placeOneSidedKept({
            index,
            piece,
            depth:
              piece === "after" ? (joins?.after ?? 0) : (joins?.before ?? 0),
            kept: kept.length,
            inside,
            edge: removalContent[
              (piece === "after" ? keptLast : keptFirst) ?? -1
            ],
          });
        // Its one-sided piece can be a pending change, the join toward it a
        // seam handed over when content between them went. An insertion made
        // inside the record takes them as one facing content joined to
        // nothing does. A removal holds a piece of the record in its content:
        // they name its side, so accepting it hands them to the piece its
        // seam meets, unless a seam deferred on this content keeps them at
        // its own place, or a join is held across. It takes this content's
        // join toward them too: rejecting it keeps its piece, which takes
        // them as rejecting both at once does.
        const pendingPiece = placedOneSided
          ? undefined
          : pendingOneSidedPiece({ index, piece, joins, kept: kept.length });
        if (
          inside > 0 &&
          piece !== undefined &&
          pendingPiece === "removal" &&
          isAddedRevision(node) &&
          (joins?.deferredRemove ?? []).length === 0 &&
          !heldAcross(index, piece === "after" ? "before" : "after")
        ) {
          const first = out.length - kept.length;
          const depth = joins === undefined ? 0 : recordJoin(joins, piece);
          if (piece === "before") {
            const holderAt = first - 1;
            const holder = itemBefore(out, first);
            const before = changeAtEdge(holder?.node, "end");
            const named = nameKeptPiece(
              first,
              first + inside,
              keptCutHolders({ before }),
            );
            const joined =
              named && holder !== undefined
                ? withRemovalJoinToward(holder.node, "after", depth)
                : undefined;
            if (
              holder !== undefined &&
              joined !== undefined &&
              joined !== holder.node
            ) {
              carryResolutionState(resolution, holder.node, joined);
              out[holderAt] = occurrenceOf(joined, holder);
            }
          } else {
            const holder = pending[index + 1];
            const after = changeAtEdge(holder, "start");
            const named = nameKeptPiece(
              out.length - inside,
              out.length,
              keptCutHolders({ after }),
            );
            if (named && holder !== undefined)
              pending[index + 1] = withRemovalJoinToward(
                holder,
                "before",
                depth,
              );
          }
        }
        if (
          kept.length > 0 &&
          joins !== undefined &&
          !placedOneSided &&
          ((joins.before === 0 && joins.after === 0) ||
            ((joins.before === 0 || joins.after === 0) &&
              joins.remove === 0 &&
              !joinHandedFromOlder(joins)) ||
            pendingPiece === "insertion") &&
          resolution.decision === REVISION_DECISIONS.REJECT &&
          isAddedRevision(node)
        )
          handKeptToFacingJoins({
            index,
            kept: {
              from: node.info.date ?? "",
              count: keptBoundaryCount(kept),
            },
            standing: kept.length,
            inEdgeRecords: keptInEdgeRecords(),
            removedEdgeRecords: {
              first: removalContent[keptFirst ?? -1],
              last: removalContent[keptLast ?? -1],
            },
            boundariesOnly: records.length === 0,
            cuts: joins.remove > 0,
          });
        // A join toward text that refused it and waits on its own rejection
        // reaches no record there: the text holds that seam.
        const waitsBeside = (
          beside: InlineNode | undefined,
          facing: SourceOwnerSide,
        ): boolean =>
          beside !== undefined &&
          isTrackedWrapper(beside) &&
          !resolution.ids.has(beside.info.id) &&
          beside.resolutionJoins?.[facing] === 0 &&
          waitsOnOwnRejection(beside, facing === "after" ? "before" : "after");
        if (
          kept.length > 0 &&
          joins !== undefined &&
          (joins.before === 0 ||
            waitsBeside(out[out.length - kept.length - 1]?.node, "after")) &&
          (joins.after === 0 || waitsBeside(pending[index + 1], "before"))
        ) {
          nameKeptWaitedOn(joins.deferredRemove ?? [], kept.length, index);
          if (
            resolution.decision === REVISION_DECISIONS.REJECT &&
            isAddedRevision(node)
          )
            nameKeptAtWaitingSeam(kept.length, index);
        }
        // Those beyond the record that piece continues stand at the removed
        // content's other edge: they go into the piece there where it is a
        // piece of the record the removal's seam cut, whose other piece
        // stands on the near side.
        const beyond = kept.length - inside;
        const far = piece === "before" ? "after" : "before";
        const farPiece = nodes[far === "after" ? index + 1 : index - 1];
        const cutAcross =
          farPiece !== undefined &&
          !isTrackedWrapper(farPiece) &&
          !isStandingBoundary(farPiece) &&
          (far === "after"
            ? nodes
                .slice(0, index)
                .some((near) => alikeDepth(near, farPiece) > 0)
            : nodes
                .slice(index + 1)
                .some((near) => alikeDepth(farPiece, near) > 0));
        if (
          piece !== undefined &&
          beyond > 0 &&
          cutAcross &&
          (node.resolutionJoins?.remove ?? 0) > 0
        ) {
          floating.set(far === "after" ? out.length : out.length - inside, {
            count: beyond,
            depth: node.resolutionJoins?.remove ?? 0,
            before: itemBefore(sourceOwners, index),
            after: sourceOwners.at(index + 1),
            spanning: trackedWithin(node.content),
            piece: far,
          });
        }
        const facedAcross =
          kept.length === 0 && !isAddedRevision(node)
            ? namedKeptFacedAcross(index)
            : { before: false, after: false };
        if (node.resolutionJoins === undefined) seams.push(out.length);
        else if (
          (node.resolutionJoins.plainSides?.length ?? 0) > 0 &&
          !resolution.deferredOnlyRemovals.has(node.resolutionJoins)
        ) {
          plainSeams.add(out.length);
          // A cut closed on one side joins nothing across, but the
          // boundaries it kept still go into the piece on its other side.
          for (let at = out.length - kept.length; at <= out.length; at += 1)
            if (floating.has(at)) folds.push(at);
          const placedAcross =
            kept.length === 0 &&
            resolution.decision === REVISION_DECISIONS.REJECT &&
            isAddedRevision(node)
              ? placeNamedKeptAcross(index)
              : { before: false, after: false };
          takeKeptBeside({
            index,
            before: keptStart,
            takesSeam: false,
            handed: {
              before:
                handedKept.before || placedAcross.before || facedAcross.before,
              after:
                handedKept.after || placedAcross.after || facedAcross.after,
            },
          });
        } else {
          // Pieces of the cut this resolution also removes take that level
          // of it with them: the cut joins only what remains of what it split,
          // and, around boundaries it kept, what the pieces' own record cut.
          const around = floating.has(out.length)
            ? enclosingRecordCut(node, index)
            : undefined;
          // A rejected insertion can carry a kept join on both sides. Pass
          // it to the edge when the other piece stands outside this list.
          // If the enclosing cut already joined, its kept boundaries stand
          // here instead and take the join at the same recorded depth.
          const after = pending.at(index + 1);
          const before = itemBefore(out, keptStart)?.node;
          const crossesKeptCut =
            (before !== undefined && standsInKeptCut(before)) ||
            (after !== undefined && standsInKeptCut(after));
          const atNestedEdge =
            path.length > 0 && (before === undefined) !== (after === undefined);
          const carriedJoin =
            (atNestedEdge || crossesKeptCut) &&
            joins !== undefined &&
            kept.length === 0 &&
            resolution.decision === REVISION_DECISIONS.REJECT &&
            isAddedRevision(node)
              ? Math.max(
                  joins.remove === 0
                    ? Math.min(
                        effectiveJoin(
                          index,
                          "before",
                          recordJoin(joins, "before"),
                        ),
                        effectiveJoin(
                          index,
                          "after",
                          recordJoin(joins, "after"),
                        ),
                      )
                    : 0,
                  heldAcrossJoin(node, index, joins, before, after),
                )
              : 0;
          const removalCut = Math.max(
            cutLevelsOnceResolved(node, index),
            carriedJoin,
            around?.side === undefined ? (around?.depth ?? 0) : 0,
          );
          if (around?.side !== undefined) folds.push(out.length);
          recordSourceSeam(out.length, removalCut);
          const made = node.info.date ?? "";
          if (removalCut > 0) {
            removalSeams.add(out.length);
            const cutFrom = cutDates.get(out.length);
            if (cutFrom === undefined || made < cutFrom)
              cutDates.set(out.length, made);
          }
          if (removalCut > 0 && isAddedRevision(node)) {
            addedRemovalSeams.add(out.length);
            const known = removalDates.get(out.length);
            if (known === undefined || made < known)
              removalDates.set(out.length, made);
            const bucket = seamInnerRemovals.get(out.length) ?? [];
            collectInnerRemovals(node.content, bucket);
            if (bucket.length > 0) seamInnerRemovals.set(out.length, bucket);
            if (joins !== undefined)
              removalJoins.set(out.length, {
                before: effectiveJoin(
                  index,
                  "before",
                  recordJoin(joins, "before"),
                ),
                after: effectiveJoin(
                  index,
                  "after",
                  recordJoin(joins, "after"),
                ),
                type: carriedJoin > 0 ? "carriedJoin" : "cut",
              });
          }
          // The kept markers beside it naming its side (or both) as their
          // cut's piece stood at a seam it took: they are kept there, and
          // its removal consumes the name.
          const faced =
            removalCut === 0 ? facedAcross : { before: false, after: false };
          const beside = takeKeptBeside({
            index,
            before: keptStart,
            takesSeam: removalCut > 0,
            handed: {
              before: handedKept.before || faced.before,
              after: handedKept.after || faced.after,
            },
          });
          if (removalCut > 0 && beside !== undefined)
            exactKept.set(out.length, beside);
          if (
            removalCut === 0 &&
            kept.length === 0 &&
            isRemovedRevisionNode(node)
          )
            placeBetweenRemovedPieces(node, index);
        }
        continue;
      }
      // A rejected deletion holding only boundaries a seam waits on (see
      // holdSeamOnKeptRemovals) leaves them standing at that seam: they float
      // there and the seam joins the pieces around them, as it does when the
      // removal that kept them is resolved after the deletion.
      const held = node.resolutionJoins?.remove ?? 0;
      if (
        node.type === "deletion" &&
        held > 0 &&
        resolution.decision === REVISION_DECISIONS.REJECT &&
        isKeptBoundaryCarrier(node)
      ) {
        const content = resolveList({
          nodes: node.content,
          resolution,
          path: [...path, index],
        }).nodes;
        // They float as of the revision their cut names they were kept from,
        // still standing in it once the deletion holding them goes.
        const keptFrom = keptCutFrom(node);
        appendUnowned(
          keptFrom === undefined
            ? content
            : content.map((child) =>
                withKeptCutsRecorded(
                  child,
                  { keptFrom },
                  resolution.relocated.nodes,
                ),
              ),
        );
        recordSourceSeam(out.length, held);
        removalSeams.add(out.length);
        floating.set(out.length, {
          count: content.length,
          depth: held,
          before: itemBefore(sourceOwners, index),
          after: sourceOwners.at(index + 1),
          spanning: [],
        });
        continue;
      }
      const resolved = resolveList({
        nodes: node.content,
        resolution,
        path: [...path, index],
      });
      const content =
        isAddedRevision(node) &&
        resolution.decision === REVISION_DECISIONS.ACCEPT
          ? withNamedKept(
              withPayloadEdgesClosed(
                acceptCopyOriginAncestor(resolved.nodes),
                node.resolutionJoins,
                resolution,
              ),
              node,
              index,
            )
          : resolved.nodes;
      // Accepted, an insertion whose content meets kept markers with a
      // pending removal hands their name to that removal: it holds their
      // piece now, as it does where the markers were kept after this.
      if (
        isAddedRevision(node) &&
        resolution.decision === REVISION_DECISIONS.ACCEPT
      )
        for (const side of ["before", "after"] as const) {
          const edge = side === "before" ? content.at(0) : content.at(-1);
          if (
            edge !== undefined &&
            isRemovedRevisionNode(edge) &&
            !resolution.ids.has(edge.info.id)
          )
            handKeptBeside({
              index,
              side,
              from: node.info.id,
              to: edge.info.id,
            });
        }
      // A kept change whose content this resolution removes leaves nothing
      // for its joins to take: it goes as a tracked change the changes it
      // held emptied goes when they are resolved first (below), and cuts
      // nothing between its neighbours. Kept markers whose piece it held go
      // where they go when it is removed.
      if (content.length === 0 && node.content.length > 0) {
        if (isAddedRevision(node)) {
          placeNamedKeptAcross(index);
          namedKeptFacedAcross(index);
          // Lifting the wrapper must close cuts whose source piece went with
          // a removal resolved inside it.
          closeCutsAtEmptiedPiece(
            { first: node, last: node },
            index,
            "emptied",
          );
        }
        folds.push(out.length);
        if ((node.resolutionJoins?.plainSides?.length ?? 0) > 0)
          plainSeams.add(out.length);
        continue;
      }
      if (
        isAddedRevision(node) &&
        resolution.decision === REVISION_DECISIONS.ACCEPT
      )
        handHoldAcrossBeside(index, node, "before");
      if (
        node.resolutionJoins === undefined ||
        node.resolutionJoins.openSides?.includes("before") === true
      ) {
        seams.push(out.length);
        if ((node.resolutionJoins?.before ?? 0) > 0)
          recordSourceSeam(out.length, node.resolutionJoins?.before ?? 0);
      } else if (node.resolutionJoins.plainSides?.includes("before") === true)
        plainSeams.add(out.length);
      else {
        const joined = keptJoinDepth(node, index, "before");
        recordSourceSeam(out.length, joined);
        if (joined > 0) {
          recordKeptJoin(out.length, node, "before");
          if (isRemovedRevisionNode(node)) ownContentAfter.add(out.length);
        }
        // Kept markers standing before it whose cut names this side take
        // the seam its join records: this insertion's content is the piece.
        const keptBefore =
          joined > 0
            ? keptByPiece((at) => out[at]?.node, out.length - 1, -1, {
                side: "after",
                id: node.info.id,
              })
            : undefined;
        if (keptBefore !== undefined)
          exactKept.set(out.length, {
            ...keptBefore,
            before: keptBefore.count,
            after: 0,
            piece: "after",
          });
      }
      // An accepted insertion joined to nothing on a side ends there every
      // join made inside its content: no seam reaches past that edge, as
      // when the content is accepted after the insertion closes it.
      const closedToRecords = (side: SourceOwnerSide): boolean =>
        isAddedRevision(node) &&
        resolution.decision === REVISION_DECISIONS.ACCEPT &&
        node.resolutionJoins !== undefined &&
        node.resolutionJoins.openSides?.includes(side) !== true &&
        recordJoin(node.resolutionJoins, side) === 0;
      if (resolved.edges?.first !== undefined && !closedToRecords("before"))
        recordSourceSeam(out.length, resolved.edges.first);
      if (
        isAddedRevision(node) &&
        resolution.decision === REVISION_DECISIONS.ACCEPT &&
        node.resolutionJoins !== undefined
      ) {
        const first = content.at(0);
        const last = content.at(-1);
        const closedBefore =
          node.resolutionJoins.openSides?.includes("before") !== true &&
          recordJoin(node.resolutionJoins, "before") === 0;
        const closedAfter =
          node.resolutionJoins.openSides?.includes("after") !== true &&
          recordJoin(node.resolutionJoins, "after") === 0;
        if (
          node.resolutionJoins.openSides === undefined &&
          closedAfter &&
          first !== undefined
        )
          resolution.acceptedClosed.first.add(first);
        if (
          node.resolutionJoins.openSides === undefined &&
          closedBefore &&
          last !== undefined
        )
          resolution.acceptedClosed.last.add(last);
        // A container the content meets across an edge the insertion joins
        // to nothing (and no other join records a seam at) stays apart from
        // it, emptied or not.
        const previous = out.at(-1);
        if (
          closedBefore &&
          (exactSeams.get(out.length) ?? 0) === 0 &&
          previous !== undefined &&
          content.length > 0
        ) {
          const closed = withHolderClosed(previous.node, "after", resolution);
          if (closed !== previous.node)
            out[out.length - 1] = occurrenceOf(closed, previous);
        }
        const next = pending[index + 1];
        if (closedAfter && next !== undefined && content.length > 0)
          pending[index + 1] = withHolderClosed(next, "before", resolution);
      }
      if (
        resolution.decision === REVISION_DECISIONS.ACCEPT &&
        node.resolutionJoins?.acceptance ===
          INSERTION_SEAM_POLICIES.MERGE_PLAIN_RUNS
      ) {
        if (node.resolutionJoins.openSides?.includes("before") !== true)
          plainSeams.add(out.length);
        if (node.resolutionJoins.openSides?.includes("after") !== true)
          plainSeams.add(out.length + content.length);
        if (node.resolutionJoins.before > 0) payloadJoinSeams.add(out.length);
        if (node.resolutionJoins.after > 0)
          payloadJoinSeams.add(out.length + content.length);
      }
      const payload =
        isAddedRevision(node) &&
        resolution.decision === REVISION_DECISIONS.ACCEPT &&
        node.resolutionJoins?.openSides === undefined;
      for (const child of content) appendSource(child, index, payload);
      if (resolved.edges?.last !== undefined && !closedToRecords("after"))
        recordSourceSeam(out.length, resolved.edges.last);
      if (
        isAddedRevision(node) &&
        resolution.decision === REVISION_DECISIONS.ACCEPT
      )
        handHoldAcrossBeside(index, node, "after");
      if (
        node.resolutionJoins === undefined ||
        node.resolutionJoins.openSides?.includes("after") === true
      ) {
        seams.push(out.length);
        if ((node.resolutionJoins?.after ?? 0) > 0)
          recordSourceSeam(out.length, node.resolutionJoins?.after ?? 0);
      } else if (node.resolutionJoins.plainSides?.includes("after") === true)
        plainSeams.add(out.length);
      else {
        const joined = keptJoinDepth(node, index, "after");
        recordSourceSeam(out.length, joined);
        if (joined > 0) {
          recordKeptJoin(out.length, node, "after");
          if (isRemovedRevisionNode(node)) ownContentBefore.add(out.length);
        }
        const keptAfter =
          joined > 0
            ? keptByPiece((at) => pending[at], index + 1, 1, {
                side: "before",
                id: node.info.id,
              })
            : undefined;
        if (keptAfter !== undefined)
          exactKept.set(out.length, {
            ...keptAfter,
            before: 0,
            after: keptAfter.count,
            piece: "before",
          });
      }
      continue;
    }
    if (node.type === "run") {
      const run = resolveRun(node, resolution);
      if (run !== node) {
        changed = true;
        const selected = (node.propertyChanges ?? []).filter((change) =>
          resolution.ids.has(change.info.id),
        );
        if (
          selected.some(
            (change) =>
              change.boundaryJoins === undefined ||
              change.boundaryJoins.includes("before"),
          )
        )
          seams.push(out.length);
        if (
          selected.some(
            (change) =>
              change.boundaryJoins === undefined ||
              change.boundaryJoins.includes("after"),
          )
        )
          seams.push(out.length + 1);
      }
      appendSource(run, index);
      continue;
    }
    const children = childNodes(node);
    const inner =
      children === undefined
        ? undefined
        : resolveList({ nodes: children, resolution, path: [...path, index] });
    for (const handoff of inner?.enclosing ?? []) {
      if (handoff.levels > 1) {
        enclosing.push({
          levels: handoff.levels - 1,
          transfer: handoff.transfer,
        });
        continue;
      }
      if (
        inner !== undefined &&
        inner.nodes.length === 0 &&
        (children?.length ?? 0) > 0 &&
        hasSlots(node, handoff.transfer.source)
      )
        resolution.outstanding.push(handoff.transfer);
    }
    if (resolution.outstanding.length > 0) {
      // A prefix removed inside this record hands its identities on to the
      // pieces after it.
      const following = restoreOutstandingIdentities(
        pending.slice(index + 1),
        resolution,
      );
      pending.splice(
        index + 1,
        pending.length - index - 1,
        ...prepareDeferredRemovals(following, resolution),
      );
    }
    const cut = remainingCut(node, index);
    if (cut !== undefined) changed = true;
    // Left without the record it was made inside, which one side's record
    // holds a piece of: that side takes what removing it later keeps.
    // Acceptance that consumed the entire cut leaves bare markers without a
    // source record. A surrounding join cannot supply one after the fact.
    const around =
      cut === undefined ||
      !isTrackedWrapper(node) ||
      (cut === 0 &&
        resolution.decision === REVISION_DECISIONS.ACCEPT &&
        node.content.every(isKeptBoundaryCarrier))
        ? undefined
        : enclosingRecordCut(node, index);
    const kept =
      around === undefined && cut !== undefined && isTrackedWrapper(node)
        ? remainingOneSidedCut(node, index)
        : around;
    // A paragraph split can leave one end of the enclosing cut in the
    // other paragraph. Keep its depth while the inner edit blocks it.
    const edgeCut =
      cut === 0 &&
      resolution.decision === REVISION_DECISIONS.REJECT &&
      path.length === 0 &&
      (index === 1) !== (index === pending.length - 2)
        ? around?.depth
        : undefined;
    const recut = (record: InlineNode): InlineNode =>
      cut === undefined ||
      !isTrackedWrapper(record) ||
      record.resolutionJoins === undefined
        ? record
        : withJoins(
            record,
            kept?.side === undefined
              ? { remove: edgeCut ?? cut }
              : {
                  remove: kept.depth,
                  plainSides: [kept.side === "before" ? "after" : "before"],
                },
          );
    if (children === undefined || inner === undefined || !inner.changed) {
      const leaf =
        node.type === "simpleField" || node.type === "complexField"
          ? resolveFieldRuns(node, resolution)
          : node;
      if (leaf !== node) changed = true;
      appendSource(recut(leaf), index);
      continue;
    }
    changed = true;
    // A tracked change the resolution emptied goes. So does any record an
    // acceptance empties: it removes content as a direct deletion does, which
    // leaves no record with nothing. Kept, the record could not tell a later
    // resolution it was emptied rather than empty before, and would stay where
    // accepting the same changes at once folds it into an alike neighbour.
    // So does a record a rejection empties of insertions an acceptance left
    // as all it held: accepting that content last would have emptied it.
    // A content control a deletion of exactly its text emptied stays, as
    // deleting that text directly leaves it, showing its placeholder.
    const keepsEmptiedControl =
      node.type === "inlineSdt" &&
      children.some(
        (child) =>
          isTrackedWrapper(child) &&
          child.resolutionJoins?.holdsControlText === true,
      );
    if (
      (isTrackedWrapper(node) ||
        (resolution.decision === REVISION_DECISIONS.ACCEPT &&
          !keepsEmptiedControl) ||
        children.some(
          (child) =>
            isAddedRevision(child) &&
            child.resolutionJoins?.emptiedHolder === true,
        )) &&
      inner.nodes.length === 0 &&
      children.length > 0
    ) {
      // Removing an unselected parent establishes no cut between its neighbours.
      // Fold only fragments this resolution emptied, preserving authored siblings.
      // Kept markers whose piece an emptied insertion held go where they go
      // when it is removed.
      if (isAddedRevision(node)) {
        placeNamedKeptAcross(index);
        if (resolution.decision === REVISION_DECISIONS.ACCEPT)
          namedKeptFacedAcross(index);
        handEmptiedJoin(index);
      }
      folds.push(out.length);
      if (!isTrackedWrapper(node) || isAddedRevision(node))
        closeCutsAtEmptiedPiece({ first: node, last: node }, index, "emptied");
      // Accepted new content beside it, as an edit made directly would be,
      // merges with the plain runs it now meets.
      if (
        isTrackedWrapper(node) &&
        (node.resolutionJoins?.plainSides?.length ?? 0) > 0
      )
        plainSeams.add(out.length);
      continue;
    }
    let rebuilt = recut(
      rebuildNode(
        node,
        withEmptiedHolder(node, children, inner.nodes, resolution),
      ),
    );
    if (
      isTrackedWrapper(rebuilt) &&
      rebuilt.resolutionJoins?.retainedAfter !== undefined
    ) {
      const sourceKeys = new Set(identityKeysIn(inner.nodes));
      const retainedAfter = rebuilt.resolutionJoins.retainedAfter.flatMap(
        (entry) => {
          const source: RetainedIdentity["source"][number][] = [];
          const target: RetainedIdentity["target"][number][] = [];
          for (const [slotIndex, slot] of entry.source.entries()) {
            if (!sourceKeys.has(slotKey(slot))) continue;
            const bound = entry.target.at(slotIndex);
            if (bound === undefined)
              panic(
                "Validated cut provenance has paired source and target slots.",
              );
            source.push(slot);
            target.push(bound);
          }
          return source.length === 0
            ? []
            : [{ depth: entry.depth, source, target }];
        },
      );
      rebuilt = withJoins(rebuilt, {
        retainedAfter,
      });
    }
    // A container the resolution emptied, or one with such a container at an
    // edge, meets its neighbours there: otherwise an emptied piece of a cut
    // container, with no change resolved between it and the other piece,
    // would stay beside it rather than fold back in.
    const ends =
      inner.nodes.length === 0
        ? { first: true, last: true }
        : emptiedEndsOf(inner.nodes, emptiedIn(resolution));
    if (inner.nodes.length === 0) {
      resolution.emptied.add(rebuilt);
      for (const side of closedHolderSides(children))
        resolution.closedEmptied[side].add(rebuilt);
    }
    if (ends.first) folds.push(out.length);
    if (ends.last) folds.push(out.length + 1);
    if (inner.edges !== undefined) {
      const edges: CutEdges = {};
      if (inner.edges.first !== undefined) edges.first = inner.edges.first + 1;
      if (inner.edges.last !== undefined) edges.last = inner.edges.last + 1;
      resolution.cutEdges.set(rebuilt, edges);
      // A pending removal whose piece a resolved change inside it left cut at
      // its edge keeps that cut as its own join there: rejecting it later
      // joins the piece as resolving both at once does.
      if (
        (rebuilt.type === "deletion" || rebuilt.type === "moveFrom") &&
        rebuilt.resolutionJoins !== undefined
      ) {
        const joins = rebuilt.resolutionJoins;
        rebuilt = withJoins(rebuilt, {
          before: Math.max(joins.before, inner.edges.first ?? 0),
          after: Math.max(joins.after, inner.edges.last ?? 0),
        });
        resolution.cutEdges.set(rebuilt, edges);
      }
    }
    appendSource(rebuilt, index);
  }
  // An inner cut can meet the edge of a container while its other fragment
  // remains beyond a pending insertion. Preserve that exact seam on its
  // actual blocker; accepting the payload cancels it, rejecting restores it.
  for (const [index, occurrence] of out.entries()) {
    const { node, source } = occurrence;
    if (!isAddedRevision(node) || node.resolutionJoins === undefined) continue;
    if (
      node.resolutionJoins.remove === 0 &&
      !node.resolutionJoins.deferredRemove?.some(
        ({ blockers }) => blockers.length === 1 && blockers[0] === node.info.id,
      )
    )
      continue;
    // Markers waiting on this blocker still stand in the cut. The deeper
    // edge can reach the blocker through them when its own cut was deferred.
    const pastKept = (step: -1 | 1) => {
      const side = step === -1 ? "after" : "before";
      for (let at = index + step; at >= 0; at += step) {
        const neighbor = out[at];
        if (
          neighbor === undefined ||
          !keptCutHeldBy(neighbor.node, { side, id: node.info.id })
        )
          return neighbor;
      }
      return undefined;
    };
    const before = pastKept(-1);
    const after = pastKept(1);
    const left = before?.node;
    const right = after?.node;
    const depths = [
      index > 0 && left !== undefined
        ? resolution.cutEdges.get(left)?.last
        : undefined,
      right === undefined ? undefined : resolution.cutEdges.get(right)?.first,
    ];
    if (depths.every((depth) => depth === undefined)) continue;
    const ownCut = boundaryInsertionJoins(source);
    if (
      ownCut !== undefined &&
      before?.source !== undefined &&
      after?.source !== undefined
    ) {
      const far = edgeChain(after.source, "start");
      const cutsRestored = edgeChain(before.source, "end").some(
        (near, level) => {
          const opposite = far.at(level);
          return (
            level < ownCut.remove &&
            isRemovedRevisionNode(near) &&
            opposite !== undefined &&
            isRemovedRevisionNode(opposite) &&
            resolution.decision === REVISION_DECISIONS.REJECT &&
            resolution.ids.has(near.info.id) &&
            resolution.ids.has(opposite.info.id) &&
            sameStamp(near, opposite)
          );
        },
      );
      // A boundary between those fragments already carries its own cut.
      // Their outer joins must not extend it through the original records.
      if (cutsRestored) continue;
    }
    const groups = [...(node.resolutionJoins.deferredRemove ?? [])];
    for (const depth of depths) {
      if (depth !== undefined) groups.push({ depth, blockers: [node.info.id] });
    }
    if (groups.length === (node.resolutionJoins.deferredRemove?.length ?? 0))
      continue;
    const deferred = withJoins(node, {
      deferredRemove: canonicalDeferredGroups(groups),
    });
    out[index] = { node: deferred, owner: occurrence.owner };
    changed = true;
  }
  if (!changed) {
    return { nodes: out.map(({ node }) => node), changed };
  }
  // A container this resolution rebuilt can meet the seam with an inner cut
  // at its edge whose other piece lies beyond the seam: a removed insertion
  // at that edge cut deeper than the seam does. Once the seam joins the
  // container's level, that cut continues through it, as the seam deferred
  // on a pending insertion there joins when the insertion is rejected later.
  for (const seam of addedRemovalSeams) {
    const depth = exactSeams.get(seam);
    if (depth === undefined) continue;
    const standing = floating.get(seam)?.count ?? 0;
    // Boundaries this resolution kept beside the seam are no record of it:
    // the seam takes them inside the alike pieces it joins, so the
    // container beyond them meets it, inner cut and all, as it does when
    // their removal is resolved first.
    const keptStanding = (index: number): boolean =>
      keptFromAt(index) !== undefined;
    let leftAt = seam - standing - 1;
    while (leftAt >= 0 && keptStanding(leftAt)) leftAt -= 1;
    let rightAt = seam;
    while (rightAt < out.length && keptStanding(rightAt)) rightAt += 1;
    const pastKept =
      leftAt >= 0 &&
      rightAt < out.length &&
      sameOwnFields(
        out[leftAt]?.node ?? panic("A list position holds a record."),
        out[rightAt]?.node ?? panic("A list position holds a record."),
      );
    if (!pastKept) {
      leftAt = seam - standing - 1;
      rightAt = seam;
    }
    const left = out.at(leftAt)?.node;
    const right = out.at(rightAt)?.node;
    const reach = Math.max(
      depth,
      leftAt >= 0 && left !== undefined
        ? (resolution.cutEdges.get(left)?.last ?? 0)
        : 0,
      right === undefined ? 0 : (resolution.cutEdges.get(right)?.first ?? 0),
    );
    if (reach === depth) continue;
    exactSeams.set(seam, reach);
    sourceEdges.set(seam, Math.max(sourceEdges.get(seam) ?? 0, reach));
    const kept = floating.get(seam);
    if (kept !== undefined)
      floating.set(seam, { ...kept, depth: reach, through: true });
  }
  const edges: CutEdges = {};
  // Boundaries standing between the list's edge and a seam hold no piece of
  // the record it cut: the seam is still the edge's, and a join at that edge
  // takes them inside the piece it rejoins (see withSeamBoundariesInside).
  const edgeDepth = (
    at: number,
    step: 1 | -1,
    limit: number,
  ): number | undefined => {
    let depth = sourceEdges.get(at);
    for (
      let index = at;
      index !== limit &&
      isStandingBoundary(out[step === 1 ? index : index - 1]?.node);
      index += step
    ) {
      const next = sourceEdges.get(index + step);
      if (next !== undefined) depth = Math.max(depth ?? 0, next);
    }
    return depth;
  };
  const firstDepth = edgeDepth(0, 1, out.length);
  const lastDepth = edgeDepth(out.length, -1, 0);
  if (firstDepth !== undefined) edges.first = firstDepth;
  if (lastDepth !== undefined) edges.last = lastDepth;
  // Accepted new content stands beside a pending removal: the removal's
  // seam there no longer joins source pieces. Accepting the removal later
  // merges plain runs across it, as accepting both at once does, and joins
  // nothing else.
  const pendingRemoval = (node: InlineNode | undefined): boolean =>
    node !== undefined &&
    (((node.type === "deletion" || node.type === "moveFrom") &&
      !resolution.ids.has(node.info.id) &&
      node.resolutionJoins !== undefined) ||
      // A cut piece holding only content on its way out goes with it.
      (isTrackedWrapper(node) &&
        !resolution.ids.has(node.info.id) &&
        node.content.length > 0 &&
        node.content.every((child) => pendingRemoval(child))));
  const acceptAsPlain = (index: number, facing: "before" | "after"): void => {
    const occurrence = out[index];
    const node = occurrence?.node;
    if (
      occurrence === undefined ||
      node === undefined ||
      !isTrackedWrapper(node)
    )
      return;
    out[index] = occurrenceOf(withPlainSide(node, facing), occurrence);
    changed = true;
  };
  for (const seam of plainSeams) {
    const left = itemBefore(out, seam)?.node;
    const right = out.at(seam)?.node;
    if (
      seam > 0 &&
      left?.type === "run" &&
      right?.type === "run" &&
      runsMergeable(left, right)
    )
      seams.push(seam);
    // Text joined to a piece of a record is no plain new content there: a
    // pending removal holding that record's other piece holds the seam.
    else if (payloadJoinSeams.has(seam)) continue;
    else if (pendingRemoval(right)) acceptAsPlain(seam, "before");
    else if (seam > 0 && pendingRemoval(left)) acceptAsPlain(seam - 1, "after");
  }
  // Boundaries a removal kept can stand at its seam held in a pending
  // deletion that no piece there can take (a link holds no tracked change).
  // The pieces meet once that deletion goes, either way: the seam waits on
  // it, so rejecting it later joins the pieces around the boundaries and
  // accepting it joins them across its place, as resolving both at once
  // does. Whether the seam now waits on such a deletion.
  const holdSeamOnKeptRemovals = ({
    seam,
    count,
    depth,
  }: {
    seam: number;
    count: number;
    depth: number;
  }): boolean => {
    const before = out[seam - count - 1]?.node;
    const after = out[seam]?.node;
    if (
      depth <= 0 ||
      before === undefined ||
      after === undefined ||
      isTrackedWrapper(before) ||
      isTrackedWrapper(after) ||
      childNodes(before) === undefined ||
      !sameOwnFields(before, after)
    )
      return false;
    let held = false;
    for (let index = seam - count; index < seam; index += 1) {
      const occurrence = out[index];
      const node = occurrence?.node;
      if (
        occurrence === undefined ||
        node?.type !== "deletion" ||
        resolution.ids.has(node.info.id) ||
        !isKeptBoundaryCarrier(node)
      )
        continue;
      const joins = node.resolutionJoins ?? { before: 0, after: 0, remove: 0 };
      if (joins.remove >= depth) {
        held = true;
        continue;
      }
      const next = withJoins(node, { remove: depth });
      carryResolutionState(resolution, node, next);
      out[index] = occurrenceOf(next, occurrence);
      changed = true;
      held = true;
    }
    return held;
  };
  // Below the records a seam joins, pending insertions can stand between its
  // pieces, new content made inside one of them after the cut. Joined to
  // nothing on the side facing the seam, they are no piece of the record it
  // cut: the rest of the seam waits on them, as it does where such
  // insertions meet the seam itself, so rejecting them later joins the
  // pieces, as rejecting everything at once does, and accepting them keeps
  // the pieces apart. `undefined` where no such insertion stands there.
  const deferOnNestedInsertions = (
    left: InlineNode,
    right: InlineNode,
    leftChildren: readonly InlineNode[],
    rightChildren: readonly InlineNode[],
    depth: number,
  ): [InlineNode, InlineNode] | undefined => {
    const blocking = (
      node: InlineNode | undefined,
      facing: "before" | "after",
    ): boolean =>
      node !== undefined &&
      isTrackedWrapper(node) &&
      isAddedRevision(node) &&
      node.resolutionJoins !== undefined &&
      node.resolutionJoins[facing] === 0 &&
      !resolution.ids.has(node.info.id);
    // Kept markers standing among them wait on them too: they stand in the
    // cut, beside the insertions, until the pieces meet.
    const waits = (
      node: InlineNode | undefined,
      facing: "before" | "after",
    ): boolean =>
      blocking(node, facing) || (node !== undefined && standsInKeptCut(node));
    let leftEnd = leftChildren.length - 1;
    while (leftEnd >= 0 && waits(leftChildren[leftEnd], "after")) leftEnd -= 1;
    let rightStart = 0;
    while (
      rightStart < rightChildren.length &&
      waits(rightChildren[rightStart], "before")
    )
      rightStart += 1;
    const leftPiece = leftChildren.at(leftEnd);
    const rightPiece = rightChildren.at(rightStart);
    if (
      (leftEnd === leftChildren.length - 1 && rightStart === 0) ||
      leftEnd < 0 ||
      leftPiece === undefined ||
      rightPiece === undefined ||
      isTrackedWrapper(leftPiece) ||
      isTrackedWrapper(rightPiece) ||
      !sameOwnFields(leftPiece, rightPiece)
    )
      return undefined;
    const blockerNodes = [
      ...leftChildren.slice(leftEnd + 1),
      ...rightChildren.slice(0, rightStart),
    ];
    const blockers = blockerNodes.flatMap((node) =>
      isTrackedWrapper(node) && !standsInKeptCut(node) ? [node.info.id] : [],
    );
    if (blockers.length === 0) return undefined;
    const deferred = (
      node: InlineNode,
      facing: "before" | "after",
      joined: number,
    ): InlineNode => {
      if (standsInKeptCut(node)) return node;
      if (!isTrackedWrapper(node) || node.resolutionJoins === undefined)
        return panic(
          "A deferring seam blocker is a pending change with joins.",
        );
      const joins = node.resolutionJoins;
      const next = withJoins(node, {
        ...(joined > 0 ? sideJoin(facing, Math.min(joined, depth - 1)) : {}),
        deferredRemove: canonicalDeferredGroups([
          ...(joins.deferredRemove ?? []),
          { depth: depth - 1, blockers },
        ]),
      });
      carryResolutionState(resolution, node, next);
      return next;
    };
    const leftBlockers = leftChildren.slice(leftEnd + 1);
    const rightBlockers = rightChildren.slice(0, rightStart);
    // Made at the edge of the piece beyond them, they take the rest of the
    // seam's join as deep as they are joined to that piece: the one facing
    // the seam does.
    const leftRow = leftBlockers
      .filter((node) => !standsInKeptCut(node))
      .toReversed();
    const rightRow = rightBlockers.filter((node) => !standsInKeptCut(node));
    const leftJoined = rowJoinDepth(leftRow, "before");
    const rightJoined = rowJoinDepth(rightRow, "after");
    return [
      leftEnd === leftChildren.length - 1
        ? left
        : rebuildNode(left, [
            ...leftChildren.slice(0, leftEnd + 1),
            ...leftBlockers.map((node) =>
              deferred(node, "after", node === leftRow.at(0) ? leftJoined : 0),
            ),
          ]),
      rightStart === 0
        ? right
        : rebuildNode(right, [
            ...rightBlockers.map((node) =>
              deferred(
                node,
                "before",
                node === rightRow.at(0) ? rightJoined : 0,
              ),
            ),
            ...rightChildren.slice(rightStart),
          ]),
    ];
  };
  // Below the records a seam joins, its pieces can still be held in pending
  // deletions or move sources with boundaries kept standing between them:
  // the pieces stand only once those are rejected, so the rest of the seam
  // waits on them, as it does where such a change meets the seam itself.
  // Dropped, rejecting them later would leave the pieces apart where
  // rejecting everything at once joins them around the boundaries.
  const deferNestedRemovalSeam = (
    left: InlineNode,
    right: InlineNode,
    depth: number,
  ): [InlineNode, InlineNode] => {
    const leftChildren = childNodes(left);
    const rightChildren = childNodes(right);
    if (
      depth <= 1 ||
      leftChildren === undefined ||
      rightChildren === undefined ||
      !sameOwnFields(left, right)
    )
      return [left, right];
    let leftEnd = leftChildren.length - 1;
    while (leftEnd >= 0 && isStandingBoundary(leftChildren[leftEnd]))
      leftEnd -= 1;
    let rightStart = 0;
    while (
      rightStart < rightChildren.length &&
      isStandingBoundary(rightChildren[rightStart])
    )
      rightStart += 1;
    const leftHolder = leftChildren.at(leftEnd);
    const rightHolder = rightChildren.at(rightStart);
    if (leftHolder === undefined || rightHolder === undefined)
      return [left, right];
    const standingNodes = [
      ...leftChildren.slice(leftEnd + 1),
      ...rightChildren.slice(0, rightStart),
    ];
    const standing = standingNodes.length > 0;
    // Inside a rejoined container, the source cut can meet two pending
    // pieces of one insertion. Its depth includes their revision wrapper.
    // Preserve the join through that wrapper so accepting the pieces later
    // rejoins their payload around the markers at the same depth.
    if (
      standing &&
      isAddedRevision(leftHolder) &&
      isAddedRevision(rightHolder) &&
      !resolution.ids.has(leftHolder.info.id) &&
      !resolution.ids.has(rightHolder.info.id) &&
      sameStamp(leftHolder, rightHolder) &&
      (leftHolder.resolutionJoins?.after ?? 0) > 0 &&
      (rightHolder.resolutionJoins?.before ?? 0) > 0 &&
      standingNodes.every(
        (node) => (keptCutFrom(node) ?? "") > (leftHolder.info.date ?? ""),
      )
    ) {
      const depthInside = Math.min(
        depth - 1,
        1 + alikeDepth(leftHolder.content.at(-1), rightHolder.content.at(0)),
      );
      const before = handJoin({
        node: leftHolder,
        side: "after",
        depth: depthInside,
      }).node;
      const after = handJoin({
        node: rightHolder,
        side: "before",
        depth: depthInside,
      }).node;
      carryResolutionState(resolution, leftHolder, before);
      carryResolutionState(resolution, rightHolder, after);
      return [
        rebuildNode(left, [
          ...leftChildren.slice(0, leftEnd),
          before,
          ...leftChildren.slice(leftEnd + 1),
        ]),
        rebuildNode(right, [
          ...rightChildren.slice(0, rightStart),
          after,
          ...rightChildren.slice(rightStart + 1),
        ]),
      ];
    }
    // Kept markers standing in the cut wait with the insertions beside them.
    if (standingNodes.every(standsInKeptCut)) {
      const blocked = deferOnNestedInsertions(
        left,
        right,
        leftChildren,
        rightChildren,
        depth,
      );
      if (blocked !== undefined) return blocked;
    }
    if (!standing) {
      const inner = deferNestedRemovalSeam(leftHolder, rightHolder, depth - 1);
      return [
        inner[0] === leftHolder
          ? left
          : rebuildNode(left, [...leftChildren.slice(0, -1), inner[0]]),
        inner[1] === rightHolder
          ? right
          : rebuildNode(right, [inner[1], ...rightChildren.slice(1)]),
      ];
    }
    const pendingHolder = (
      node: InlineNode,
    ): node is Extract<InlineNode, { type: "deletion" | "moveFrom" }> =>
      (node.type === "deletion" || node.type === "moveFrom") &&
      !resolution.ids.has(node.info.id) &&
      node.resolutionJoins !== undefined;
    // One holder waits with its own piece; two wait when they are one change's.
    const holdsLeft = pendingHolder(leftHolder);
    const holdsRight = pendingHolder(rightHolder);
    if (
      (!holdsLeft && !holdsRight) ||
      (holdsLeft && holdsRight && !sameStamp(leftHolder, rightHolder))
    )
      return [left, right];
    const leftPiece = holdsLeft ? leftHolder.content.at(-1) : leftHolder;
    const rightPiece = holdsRight ? rightHolder.content.at(0) : rightHolder;
    if (
      leftPiece === undefined ||
      rightPiece === undefined ||
      isTrackedWrapper(leftPiece) ||
      isTrackedWrapper(rightPiece) ||
      !sameOwnFields(leftPiece, rightPiece)
    )
      return [left, right];
    const blockers = [
      ...(holdsLeft ? [leftHolder.info.id] : []),
      ...(holdsRight ? [rightHolder.info.id] : []),
    ];
    // A holder's join counts from inside it. Two pieces of one change are a
    // level of the cut themselves, which unwrapping them takes away, when
    // the cut was made inside that change: a change made later over the cut
    // only wraps the pieces it found, so it adds no level.
    const holdersMade =
      holdsLeft && holdsRight ? (leftHolder.info.date ?? "") : undefined;
    const cutInsideHolders =
      holdersMade !== undefined &&
      !standingNodes.some((node) => {
        const keptFrom = keptCutFrom(node);
        return keptFrom !== undefined && keptFrom < holdersMade;
      });
    const heldDepth = cutInsideHolders ? depth - 2 : depth - 1;
    if (heldDepth <= 0) return [left, right];
    const withGroup = (
      holder: Extract<InlineNode, { type: "deletion" | "moveFrom" }>,
      edge: "start" | "end",
    ): InlineNode => {
      const joins =
        holder.resolutionJoins ?? panic("A seam holder records its joins.");
      const next = withJoins(holder, {
        deferredRemove: canonicalDeferredGroups([
          ...(joins.deferredRemove ?? []),
          { depth: heldDepth, blockers, edge },
        ]),
      });
      carryResolutionState(resolution, holder, next);
      return next;
    };
    return [
      holdsLeft
        ? rebuildNode(left, [
            ...leftChildren.slice(0, leftEnd),
            withGroup(leftHolder, "end"),
            ...leftChildren.slice(leftEnd + 1),
          ])
        : left,
      holdsRight
        ? rebuildNode(right, [
            ...rightChildren.slice(0, rightStart),
            withGroup(rightHolder, "start"),
            ...rightChildren.slice(rightStart + 1),
          ])
        : right,
    ];
  };
  // A recorded seam a pending deletion or move source stands at, holding
  // the piece on its side, joins once that change's content is kept: the
  // change carries the seam on that side, as deep as it was recorded.
  // Dropped, rejecting the change later would leave the pieces apart where
  // rejecting both at once joins them.
  const carrySeam = (
    node: InlineNode,
    side: "before" | "after",
    depth: number | undefined,
  ): InlineNode => {
    if (
      depth === undefined ||
      depth === 0 ||
      !isTrackedWrapper(node) ||
      isAddedRevision(node) ||
      resolution.ids.has(node.info.id) ||
      node.resolutionJoins === undefined ||
      node.resolutionJoins.plainSides?.includes(side) === true ||
      node.resolutionJoins[side] >= depth
    )
      return node;
    const carried = withJoins(node, sideJoin(side, depth));
    carryResolutionState(resolution, node, carried);
    return carried;
  };
  /**
   * Whether a pending deletion or move source holding the only piece of a
   * removal's cut, the other one gone from the list, carries the seam on the
   * side the `count` markers kept there stand. It then holds their piece:
   * they name it, so keeping its content takes them in.
   */
  const carrySeamPastKept = (
    seam: number,
    count: number,
    depth: number,
  ): boolean => {
    const leftAt = seam - count - 1;
    const atStart = out[leftAt] === undefined;
    const at = atStart ? seam : leftAt;
    const held = out[at];
    if (held === undefined || (!atStart && out[seam] !== undefined))
      return false;
    const carried = carrySeam(held.node, atStart ? "before" : "after", depth);
    if (carried === held.node) return false;
    out[at] = occurrenceOf(carried, held);
    nameKeptPiece(
      seam - count,
      seam,
      keptCutHolders(
        atStart
          ? { after: changeAtEdge(carried, "start") }
          : { before: changeAtEdge(carried, "end") },
      ),
    );
    changed = true;
    return true;
  };
  // Boundaries kept from a later insertion this resolution removes, standing
  // just before the boundaries a cut's removal floats, stood inside that cut
  // when a piece of it stands beyond them: they float with them, as
  // rejecting the cut after the insertion places them. With no piece there
  // the cut has one side, and they stood beside it.
  const pieceAt = (
    index: number,
    edge: "start" | "end",
  ): InlineNode | undefined => {
    let node: InlineNode | undefined = out[index]?.node;
    while (node !== undefined && isTrackedWrapper(node)) {
      const children: readonly InlineNode[] = childNodes(node) ?? [];
      node = edge === "start" ? children.at(0) : children.at(-1);
    }
    return node;
  };
  /**
   * The `count` boundaries floating just before `at` grown by those kept
   * from a later revision standing either side of them, none of them
   * `taken`, where pieces alike stand beyond: their count and where they
   * end. Undefined where none stand there or no such pieces do.
   */
  const withLaterKeptAround = (
    at: number,
    count: number,
    taken: ReadonlySet<number>,
  ): { count: number; end: number } | undefined => {
    const keptFrom = keptFromIn(at - count, at);
    if (keptFrom === undefined) return undefined;
    const later = (index: number): boolean => {
      const date = keptFromAt(index);
      return date !== undefined && date > keptFrom && !taken.has(index);
    };
    let start = at - count;
    while (later(start - 1)) start -= 1;
    let end = at;
    while (later(end)) end += 1;
    return (start !== at - count || end !== at) &&
      alikeDepth(pieceAt(start - 1, "end"), pieceAt(end, "start")) > 0
      ? { count: end - start, end }
      : undefined;
  };
  const floated = new Set(
    [...floating].flatMap(([at, { count }]) =>
      Array.from({ length: count }, (_, offset) => at - count + offset),
    ),
  );
  for (const [at, entry] of [...floating]) {
    const grown = withLaterKeptAround(at, entry.count, floated);
    if (grown === undefined) continue;
    for (let index = grown.end - grown.count; index < grown.end; index += 1)
      floated.add(index);
    const { end } = grown;
    floating.delete(at);
    floating.set(end, { ...entry, count: grown.count });
    const depth = exactSeams.get(at);
    if (end !== at && depth !== undefined) {
      exactSeams.delete(at);
      recordExactSeam(end, depth);
      if (removalSeams.has(at)) removalSeams.add(end);
    }
  }
  /**
   * Hand the join at a seam to the pending insertion at `holderAt` holding the
   * other piece of the record the plain record at `piece` was cut from;
   * whether it did.
   */
  const passesJoinOn = (
    holderAt: number,
    piece: number,
    depth: number,
  ): boolean => {
    const occurrence = out[holderAt];
    const holder = occurrence?.node;
    const near = out[piece]?.node;
    if (
      occurrence === undefined ||
      holder === undefined ||
      near === undefined ||
      isTrackedWrapper(near) ||
      !isTrackedWrapper(holder) ||
      !isAddedRevision(holder) ||
      resolution.ids.has(holder.info.id)
    )
      return false;
    const side = holderAt > piece ? "before" : "after";
    const edge =
      side === "before" ? holder.content.at(0) : holder.content.at(-1);
    if (
      edge === undefined ||
      (side === "before" ? alikeDepth(near, edge) : alikeDepth(edge, near)) <
        Math.min(depth, 1)
    )
      return false;
    const { node: joined, takesKept } = handJoin({
      node:
        holder.resolutionJoins === undefined
          ? Object.assign({}, holder, {
              resolutionJoins: { before: 0, after: 0, remove: 0 },
            })
          : holder,
      side,
      depth,
    });
    // A holder taking no piece of the record refuses the join: the seam is
    // not handed over and stands as any other.
    if (!takesKept) return false;
    carryResolutionState(resolution, holder, joined);
    out[holderAt] = occurrenceOf(joined, occurrence);
    changed = true;
    return true;
  };
  // Boundaries an earlier rejection kept at a seam still stand between the
  // pieces it joins: they float there as the ones this resolution kept do,
  // so rejecting first and joining later places them as the other order.
  for (const [recorded, depth] of [...exactSeams]) {
    if (floating.has(recorded)) {
      // A deferred seam's kept boundaries stand just after the ones this
      // removal floats there: one group, kept as of the earlier revision.
      const entry = floating.get(recorded);
      const deferred = exactKept.get(recorded);
      if (
        entry === undefined ||
        deferred?.count === undefined ||
        deferred.from === keptFromIn(recorded - entry.count, recorded)
      )
        continue;
      const deferredAfterLimit = deferred.after ?? deferred.count;
      const after =
        deferredAfterLimit === 0
          ? NO_KEPT_RUN
          : keptRun({
              at: (index) => out[index]?.node,
              from: recorded,
              step: 1,
              limit: deferredAfterLimit,
            });
      // Boundaries the removal kept from content made after the deferred
      // ones' revision were put beside the cut, not made inside the record
      // it split: they stand, and only the deferred ones float.
      const ownFrom = keptFromIn(recorded - entry.count, recorded);
      if (
        ownFrom !== undefined &&
        ownFrom > deferred.from &&
        after.records > 0 &&
        alikeDepth(
          pieceAt(recorded - entry.count - 1, "end"),
          pieceAt(recorded + after.records, "start"),
        ) === 0
      ) {
        floating.delete(recorded);
      } else {
        // Or just before them, kept as of an earlier revision.
        const deferredBeforeLimit =
          deferred.before ?? deferred.count - after.boundaries;
        const before =
          deferredBeforeLimit <= 0
            ? 0
            : keptRun({
                at: (index) =>
                  floated.has(index) ? undefined : out[index]?.node,
                from: recorded - entry.count - 1,
                step: -1,
                limit: deferredBeforeLimit,
              }).records;
        if (after.records === 0 && before === 0) continue;
        const end = recorded + after.records;
        floating.delete(recorded);
        exactSeams.delete(recorded);
        recordExactSeam(end, depth);
        if (removalSeams.has(recorded)) removalSeams.add(end);
        floating.set(end, {
          ...entry,
          count: entry.count + after.records + before,
        });
        continue;
      }
    }
    const leftPiece = out[recorded - 1]?.node;
    const rightPiece = out[recorded]?.node;
    // A recorded source cut already meeting its matching pieces rejoins
    // them here. A marker-only piece is an authored record, not a boundary
    // kept outside those records by an earlier rejection. Explicit kept
    // provenance still owns its boundaries, even beside matching pieces.
    if (
      !exactKept.has(recorded) &&
      leftPiece !== undefined &&
      rightPiece !== undefined &&
      alikeDepth(leftPiece, rightPiece) >= depth
    )
      continue;
    // Boundaries another seam already floats belong to that seam's removal:
    // this seam's kept ones are the others beside it.
    const claimed = new Set(
      [...floating].flatMap(([at, { count }]) =>
        Array.from({ length: count }, (_, offset) => at - count + offset),
      ),
    );
    const kept = exactKept.get(recorded);
    /**
     * Unclaimed kept records from `from`, for at most `limit` boundaries.
     * Without provenance on the seam, only a marker that records the cut it
     * stands in was kept there: an unmarked one is authored or accepted
     * content and blocks the join.
     */
    const standingAt = (from: number, step: 1 | -1, limit: number): KeptRun =>
      keptRun({
        at: (index) => {
          const node = claimed.has(index) ? undefined : out[index]?.node;
          return node === undefined ||
            (kept === undefined && !standsInKeptCut(node))
            ? undefined
            : node;
        },
        from,
        step,
        limit,
      });
    // Only those the rejection kept, nearest the seam: boundaries another
    // removal kept beside them stand where they are, as resolving both at
    // once leaves them.
    const afterLimit = kept?.after ?? kept?.count ?? Number.POSITIVE_INFINITY;
    // A kept revision's own content beside the seam its join recorded is
    // authored content, not boundaries kept there: it stays where it is.
    const afterRun =
      ownContentAfter.has(recorded) || afterLimit === 0
        ? NO_KEPT_RUN
        : standingAt(recorded, 1, afterLimit);
    const after = afterRun.records;
    // A counted provenance can name boundaries on both sides: the seam's own
    // and those of a seam deferred into it, kept from the same revision.
    let beforeLimit = Number.POSITIVE_INFINITY;
    if (kept?.before !== undefined) beforeLimit = kept.before;
    else if (afterRun.boundaries > 0)
      beforeLimit =
        kept?.count === undefined ? 0 : kept.count - afterRun.boundaries;
    const before =
      ownContentBefore.has(recorded) || beforeLimit <= 0
        ? 0
        : standingAt(recorded - 1, -1, beforeLimit).records;
    // Those nearest the seam kept from content made after the revision its
    // provenance names were put beside the cut, not made in the record it
    // split: where the records around them are not its pieces, they stand.
    let beside = 0;
    if (kept !== undefined && before === 0) {
      while (
        beside < after &&
        (keptFromAt(recorded + beside) ?? kept.from) > kept.from
      )
        beside += 1;
      if (
        beside === after ||
        alikeDepth(
          pieceAt(recorded - 1, "end"),
          pieceAt(recorded + after, "start"),
        ) > 0
      )
        beside = 0;
    }
    // Those kept from a later revision standing beyond them stood inside
    // the cut too, as beside the boundaries a removal floats.
    const grown =
      beside === 0 && after + before > 0
        ? withLaterKeptAround(recorded + after, after + before, claimed)
        : undefined;
    const seam = grown?.end ?? recorded + after;
    const count = grown?.count ?? after + before - beside;
    const left = out[seam - count - 1];
    const right = out[seam];
    // A side with no record still takes them when the seam's provenance
    // names the other side's record as the piece of the cut they stood in.
    // So does the one record a removal's seam meets at the list's edge, where
    // the markers its removal consumed the name of stood: the other piece
    // lies beyond the edge, as when the removal that kept them stood there.
    // A removed piece of the cut, made before the change that kept them,
    // carries the seam only: the record it meets is no piece.
    const edgeRecord = left ?? right;
    const edgeChildren =
      edgeRecord === undefined ? undefined : childNodes(edgeRecord.node);
    const edgePiece =
      kept !== undefined &&
      kept.piece === undefined &&
      removalSeams.has(recorded) &&
      (removalDates.get(recorded) ?? kept.from) >= kept.from &&
      (left === undefined) !== (right === undefined) &&
      (edgeChildren === undefined || edgeChildren.length > 0);
    const pieceOnly =
      edgePiece ||
      (kept?.piece !== undefined &&
        (kept.piece === "after" ? right : left) !== undefined);
    // A standing marker supplies no second piece of the cut. When the only
    // other record is an empty container, it needs an explicitly named side
    // to take these markers, just as an empty record at the list edge does.
    const emptyBesideMarker = (
      piece: SourceOccurrence | undefined,
      other: SourceOccurrence | undefined,
    ) =>
      piece !== undefined &&
      childNodes(piece.node)?.length === 0 &&
      isStandingBoundary(other?.node);
    if (
      count === 0 ||
      ((left === undefined || right === undefined) && !pieceOnly) ||
      (kept?.piece === undefined &&
        (emptyBesideMarker(left, right) || emptyBesideMarker(right, left)))
    )
      continue;
    // With no kept provenance on the seam, only boundaries between two
    // pieces it joins can be ones a rejection kept there. Beside records it
    // does not join they are the document's own and stay where they are.
    // An accepted insertion whose content stands as boundaries only holds no
    // piece of the record its join cut: the join reaches the record beyond
    // them. A pending insertion holding that record's other piece takes the
    // join, so accepting it later joins the pieces around the boundaries, as
    // accepting both at once does.
    if (
      kept === undefined &&
      resolution.decision === REVISION_DECISIONS.ACCEPT &&
      keptJoinSeams.has(recorded) &&
      passesJoinOn(seam, seam - count - 1, depth)
    )
      continue;
    // A carried join or a rejected deletion's join can face its surviving
    // piece through a pending revision. Read the contents of that revision at
    // the facing edge.
    const carriedJoinMeetsPiece =
      (removalJoins.get(recorded)?.type === "carriedJoin" ||
        (resolution.decision === REVISION_DECISIONS.REJECT &&
          keptJoinSeams.has(recorded))) &&
      alikeDepth(recordAt(left?.node, "end"), recordAt(right?.node, "start")) >
        0;
    if (
      kept === undefined &&
      (left === undefined ||
        right === undefined ||
        (!sameOwnFields(left.node, right.node) && !carriedJoinMeetsPiece))
    )
      continue;
    exactSeams.delete(recorded);
    exactSeams.set(seam, Math.max(exactSeams.get(seam) ?? 0, depth));
    // Boundaries this resolution kept there already float with the removal
    // they came from, which knows the records it cut and the changes it held;
    // a seam recorded beside it, as one a rejected deletion leaves, joins
    // with them rather than replacing what they float with.
    if (floating.has(seam)) continue;
    floating.set(seam, {
      count,
      depth,
      before: left?.owner,
      after: right?.owner,
      spanning: [],
      ...(kept?.piece === undefined ? {} : { piece: kept.piece }),
    });
  }
  const merges = new Set(seams);
  /** Ids seam joins retired, each with the id of the piece it merged into. */
  const retired = new Map<number, number>();
  /** Seams another one took: see {@link takeSeamsAmong}. */
  const taken = new Set<number>();
  /**
   * The seams recorded among the `count` kept boundaries a piece took at the
   * seam `recorded` are that seam: with the boundaries gone inside the piece,
   * its records meet once, as deep as the deepest of them.
   */
  const takeSeamsAmong = (recorded: number, count: number): void => {
    for (let at = recorded - count; at < recorded; at += 1) {
      const depth = exactSeams.get(at);
      if (depth === undefined || floating.has(at)) continue;
      taken.add(at);
      exactSeams.set(recorded, Math.max(exactSeams.get(recorded) ?? 0, depth));
      if (removalSeams.has(at)) removalSeams.add(recorded);
    }
  };
  for (const recorded of [
    ...new Set([...seams, ...exactSeams.keys(), ...folds]),
  ].toSorted((left, right) => right - left)) {
    if (taken.has(recorded)) continue;
    // Boundaries kept just before this seam go inside the resolved piece it
    // joins (after it, else before it), so the pieces still meet.
    let seam = recorded;
    const kept = floating.get(recorded);
    /** Kept boundaries left standing before the seam, held by no piece. */
    let standingKept = kept?.count ?? 0;
    if (kept !== undefined) {
      const beforeOccurrence = out[seam - kept.count - 1];
      const afterOccurrence = out[seam];
      const before = beforeOccurrence?.node;
      const after = afterOccurrence?.node;
      // Placed inside a piece, they keep their cuts until the list settles:
      // a pending change, or a paragraph mark, can still meet them there.
      const standing = out
        .slice(seam - kept.count, seam)
        .map(({ node }) => node);
      const keptFrom = keptFromIn(seam - kept.count, seam);
      // The depth counts the containers the removed content cut, read on
      // the records either side as the list held them: a container this
      // resolution resolves away is a level no more, and a tracked change on
      // one side only was never one. A side with no source record is read
      // against itself, as is a piece by its own join: what stands across
      // from it is no piece of the record the removed content cut, and its
      // join already says how deep in that record it was made.
      const ownerDepth = ({
        occurrence,
        source,
        side,
      }: {
        occurrence: SourceOccurrence | undefined;
        source: SourceOwner | undefined;
        side: SourceOwnerSide;
      }): number | undefined => {
        const depth = sourceOwnerDepthAt({
          owner: occurrence?.owner,
          source,
          side,
          depth: kept.depth,
        });
        if (depth === undefined) return undefined;
        const step = side === "before" ? 1 : -1;
        let acrossAt = side === "before" ? seam : seam - kept.count - 1;
        let across = out[acrossAt];
        // Markers standing across are leaves, no piece of what the cut
        // split, whether this resolution released them or they stood there
        // already: the cut reads the record beyond them.
        while (isStandingBoundary(across?.node)) {
          acrossAt += step;
          across = out[acrossAt];
        }
        // A tracked change this resolution lifts recorded its join from its
        // content: the cut's levels start inside it.
        // A removal going with it at that edge, its content joined to the
        // record beside it inside the lifted change, leaves that record the
        // edge of the piece on `piece`'s side.
        const lifted = (
          chain: InlineNode[],
          piece: SourceOwnerSide,
        ): InlineNode[] => {
          let start = 0;
          while (start < chain.length - 1) {
            const node = chain[start];
            if (
              node === undefined ||
              !isTrackedWrapper(node) ||
              !resolution.ids.has(node.info.id) ||
              removesContent(node, resolution.decision)
            )
              break;
            start += 1;
          }
          if (start === 0) return chain;
          const edgeNode = chain[start];
          const past =
            edgeNode !== undefined &&
            isTrackedWrapper(edgeNode) &&
            isRemovedRevisionNode(edgeNode) &&
            resolution.ids.has(edgeNode.info.id) &&
            removesContent(edgeNode, resolution.decision) &&
            (edgeNode.resolutionJoins?.[piece] ?? 0) > 0
              ? edgeChainPastRemoved(
                  chain,
                  start,
                  piece === "before" ? "end" : "start",
                )
              : undefined;
          return (past ?? chain).slice(start);
        };
        const reach = (
          near: InlineNode,
          opposite: InlineNode | undefined,
        ): CutReach => {
          // A standing boundary is a source leaf, not a container the cut
          // split.
          const far =
            kept.piece === side || isStandingBoundary(opposite)
              ? undefined
              : opposite;
          // A cut through two pieces of the same tracked change counts that
          // wrapper. A held seam already counts from inside its holders.
          const cutsWrapper =
            kept.inEdgeRecords !== undefined &&
            far !== undefined &&
            isRemovedRevisionNode(near) &&
            isRemovedRevisionNode(far) &&
            sameStamp(near, far);
          const sourceChain = edgeChain(
            near,
            side === "before" ? "end" : "start",
          );
          const sourceEdge = cutsWrapper
            ? sourceChain
            : lifted(sourceChain, side);
          const { chain: nearChain, depth: reachDepth } =
            far === undefined &&
            resolution.decision === REVISION_DECISIONS.REJECT
              ? pastJoinedEdgeInsertion({
                  chain: sourceEdge,
                  edge: side === "before" ? "end" : "start",
                  depth,
                  ids: resolution.ids,
                })
              : { chain: sourceEdge, depth };
          const oppositeChain =
            far === undefined
              ? nearChain
              : edgeChain(far, side === "before" ? "start" : "end");
          const farChain =
            far === undefined || cutsWrapper
              ? oppositeChain
              : lifted(oppositeChain, side === "before" ? "after" : "before");
          return cutReach({
            before: side === "before" ? nearChain : farChain,
            after: side === "before" ? farChain : nearChain,
            depth: reachDepth,
            spanning: far === undefined ? [] : kept.spanning,
            resolution,
          });
        };
        if (occurrence?.source === undefined) return depth;
        const held = reach(occurrence.source, across?.source);
        // The piece the removed content's own join names holds them as deep
        // as that join: deeper records alike across it are other records.
        const cap =
          kept.piece === side && kept.pieceJoin !== undefined
            ? kept.pieceJoin
            : Number.POSITIVE_INFINITY;
        return Math.min(
          cap,
          kept.through === true && held.gone === true
            ? Math.max(held[side], reach(occurrence.node, across?.node)[side])
            : held[side],
        );
      };
      const beforeDepth = ownerDepth({
        occurrence: beforeOccurrence,
        source: kept.before,
        side: "before",
      });
      const afterDepth = ownerDepth({
        occurrence: afterOccurrence,
        source: kept.after,
        side: "after",
      });
      // The records either side that own the cut take the boundaries, as
      // their source owners say. Two never do: a pending insertion made
      // after the revision they were kept from, which is no piece of what
      // it cut, and any record while the other side is a pending deletion or
      // move source, whose piece stands only once that is rejected. Nor does
      // a record across from such a later insertion, unless its own join
      // makes it a piece of the record the removed content cut: whichever
      // way the insertion is resolved, that piece takes them. Otherwise the
      // boundaries stand at the seam until its pieces meet.
      const heldInRemoval = (node: InlineNode | undefined): boolean =>
        node !== undefined &&
        (node.type === "deletion" || node.type === "moveFrom") &&
        !resolution.ids.has(node.info.id);
      const laterInsertion = (node: InlineNode | undefined): boolean =>
        node !== undefined &&
        isTrackedWrapper(node) &&
        isAddedRevision(node) &&
        !resolution.ids.has(node.info.id) &&
        keptFrom !== undefined &&
        (node.info.date ?? "") > keptFrom;
      const unjoined =
        kept.cut === "deferred" &&
        (before === undefined ||
          after === undefined ||
          !sameOwnFields(before, after));
      const takes = (side: "before" | "after"): boolean =>
        !unjoined &&
        !heldInRemoval(side === "before" ? before : after) &&
        !laterInsertion(side === "before" ? before : after) &&
        (kept.piece === side ||
          (!heldInRemoval(side === "before" ? after : before) &&
            !laterInsertion(side === "before" ? after : before)));
      // When the right source occurrence was removed, its route to the
      // surviving piece can stop at an outer cut. The left piece still
      // locates the markers inside the containers the actual seam joins.
      // A standing right source occurrence supplies its own exact edge.
      const joinedDepth =
        kept.after?.state.type === "removed" && beforeDepth !== undefined
          ? Math.min(
              alikeDepth(before, after),
              exactSeams.get(recorded) ?? 0,
              beforeDepth,
            )
          : 0;
      const intoAfter =
        !takes("after") || after === undefined || afterDepth === undefined
          ? undefined
          : withBoundariesAtEdge(
              after,
              standing,
              Math.max(afterDepth, joinedDepth),
              "start",
              before === undefined
                ? holdAtJoinedEdge(resolution.relocated.nodes)
                : undefined,
            );
      const intoBefore =
        !takes("before") ||
        intoAfter !== undefined ||
        before === undefined ||
        beforeDepth === undefined
          ? undefined
          : withBoundariesAtEdge(
              before,
              standing,
              beforeDepth,
              "end",
              after === undefined
                ? holdAtJoinedEdge(resolution.relocated.nodes)
                : undefined,
            );
      if (intoAfter !== undefined && after !== undefined) {
        carryResolutionState(resolution, after, intoAfter);
        out.splice(
          seam - kept.count,
          kept.count + 1,
          occurrenceOf(intoAfter, afterOccurrence),
        );
        seam -= kept.count;
        standingKept = 0;
        takeSeamsAmong(recorded, kept.count);
      } else if (intoBefore !== undefined && before !== undefined) {
        carryResolutionState(resolution, before, intoBefore);
        out.splice(
          seam - kept.count - 1,
          kept.count + 1,
          occurrenceOf(intoBefore, beforeOccurrence),
        );
        seam -= kept.count;
        standingKept = 0;
        takeSeamsAmong(recorded, kept.count);
      } else {
        const depth = exactSeams.get(recorded) ?? kept.depth;
        // At a paragraph's edge, a split made after the cut took the piece
        // beyond it: the piece left in the paragraph is the one they name.
        const splitAway =
          path.length === 0 &&
          (kept.after === undefined) !== (kept.before === undefined);
        const edgePiece = (): SourceOwnerSide | undefined => {
          if (!splitAway) return undefined;
          if (kept.after === undefined && seam === out.length) return "before";
          if (kept.before === undefined && seam === kept.count) return "after";
          return undefined;
        };
        const piece = kept.piece ?? edgePiece();
        const holderAt = piece === "after" ? seam : seam - kept.count - 1;
        const heldOccurrence = out[holderAt];
        const holder = heldOccurrence?.node;
        const pieceDepth = piece === "after" ? afterDepth : beforeDepth;
        // A later insertion between the boundary and the surviving piece
        // carries the join on its far side. If it goes, the piece takes the
        // boundary across it.
        if (
          piece !== undefined &&
          joinsPastMarker(holder, piece, keptFrom) &&
          !resolution.ids.has(holder.info.id) &&
          nameKeptPiece(
            seam - kept.count,
            seam,
            keptCutHolders({ [piece]: holder.info.id }),
          )
        )
          continue;
        // With its opposite edge gone, a pending piece of the source cut
        // holds the marker until it is accepted. Its wrapper is not a
        // container the accepted marker can go into.
        if (
          piece !== undefined &&
          (piece === "after" ? kept.before : kept.after) === undefined &&
          heldOccurrence !== undefined &&
          holder !== undefined &&
          isTrackedWrapper(holder) &&
          isAddedRevision(holder) &&
          holder.resolutionJoins !== undefined &&
          !resolution.ids.has(holder.info.id) &&
          keptFrom !== undefined &&
          (holder.info.date ?? "") < keptFrom &&
          pieceDepth !== undefined &&
          pieceDepth > 1 &&
          nameKeptPiece(
            seam - kept.count,
            seam,
            keptCutHolders({ [piece]: holder.info.id }),
          )
        ) {
          const side = piece === "after" ? "before" : "after";
          const marked = withJoinClosed(
            holder,
            side,
            Math.max(holder.resolutionJoins[side], pieceDepth - 1),
          );
          out[holderAt] = occurrenceOf(marked, heldOccurrence);
          continue;
        }
        // A later insertion holding the piece by a join closed to records
        // there (see `cutInsideAcross` in {@link retireFacingJoins}) takes
        // them by that join once accepted.
        const facingSide = piece === "after" ? "before" : "after";
        const oppositeDepth = piece === "after" ? beforeDepth : afterDepth;
        // The opposite piece can go in the same rejection. Its route
        // stops at the outer cut, short of the joined piece.
        if (
          piece !== undefined &&
          (oppositeDepth === undefined ||
            (kept[facingSide]?.state.type === "removed" &&
              pieceDepth !== undefined &&
              pieceDepth > oppositeDepth)) &&
          holder !== undefined &&
          isTrackedWrapper(holder) &&
          isAddedRevision(holder) &&
          !resolution.ids.has(holder.info.id) &&
          keptFrom !== undefined &&
          (holder.info.date ?? "") > keptFrom &&
          (holder.resolutionJoins?.[facingSide] ?? 0) > 0 &&
          holder.resolutionJoins?.plainSides?.includes(facingSide) === true &&
          nameKeptPiece(
            seam - kept.count,
            seam,
            keptCutHolders({ [piece]: holder.info.id }),
          )
        )
          continue;
        // No piece takes them while a pending change stands at the seam:
        // each records the cut it stands in, to meet the pieces later.
        const pendingAt = (node: InlineNode | undefined): boolean =>
          node !== undefined &&
          isTrackedWrapper(node) &&
          !resolution.ids.has(node.info.id);
        const waiting = [
          out[seam - kept.count - 1]?.node,
          out[seam]?.node,
          ...out.slice(seam - kept.count, seam).map(({ node }) => node),
        ].some(pendingAt);
        if (waiting && keptFrom !== undefined && depth > 0)
          for (let index = seam - kept.count; index < seam; index += 1) {
            const standingOccurrence = out[index];
            if (standingOccurrence === undefined) continue;
            const marked = withKeptCutsRecorded(
              standingOccurrence.node,
              { keptFrom },
              resolution.relocated.nodes,
            );
            if (marked === standingOccurrence.node) continue;
            out[index] = occurrenceOf(marked, standingOccurrence);
            changed = true;
          }
        if (
          holdSeamOnKeptRemovals({ seam, count: kept.count, depth }) ||
          (removalSeams.has(recorded) &&
            carrySeamPastKept(seam, kept.count, depth))
        )
          continue;
      }
    }
    const leftOccurrence = out[seam - 1];
    const rightOccurrence = out[seam];
    const left = leftOccurrence?.node;
    const right = rightOccurrence?.node;
    if (left === undefined || right === undefined) continue;
    let exactDepth = exactSeams.get(recorded);
    if (exactDepth !== undefined) {
      // Extend only an already recorded outer cut with an unconsumed inner
      // source cut. Equal authored containers alone never establish a seam.
      exactDepth = Math.max(
        exactDepth,
        resolution.cutEdges.get(left)?.last ?? 0,
        resolution.cutEdges.get(right)?.first ?? 0,
      );
    }
    // A pending insertion can stand between the recorded seam's source
    // pieces, as a tracked replacement's payload stands before its deletion.
    // Keep the seam on that insertion, at any depth, as a split seam is kept
    // on the insertions between its paragraphs: rejecting it later joins
    // the pieces it separated, accepting it keeps them apart.
    // Boundaries floating at the seam that no piece took stand there, each
    // recording its cut and the revision it was kept from, so they land in
    // the pieces as they would had the insertion gone first.
    // Pending insertions either side, alike down to the seam's depth, are the
    // pieces the removed content cut, not insertions standing between them:
    // the seam joins them now. Kept as blockers, removing them later would
    // join the records beyond them, which the removed content never cut.
    const cutPieces =
      exactDepth !== undefined &&
      isTrackedWrapper(left) &&
      isTrackedWrapper(right) &&
      alikeDepth(left, right) >= exactDepth;
    if (
      exactDepth !== undefined &&
      exactDepth > 0 &&
      (kept === undefined || standingKept > 0) &&
      !cutPieces
    ) {
      const seamDepth = exactDepth;
      const blocking = (index: number): boolean => {
        const node = out[index]?.node;
        return (
          node !== undefined &&
          isAddedRevision(node) &&
          isTrackedWrapper(node) &&
          node.resolutionJoins !== undefined &&
          !resolution.ids.has(node.info.id)
        );
      };
      // Markers an earlier rejection kept standing just before the ones this
      // seam kept wait on it with them when a pending insertion stands beyond.
      if (kept !== undefined) {
        let reach = seam - 1 - standingKept;
        for (;;) {
          const node = out[reach]?.node;
          if (node === undefined || !standsInKeptCut(node)) break;
          reach -= 1;
        }
        if (reach < seam - 1 - standingKept && blocking(reach))
          standingKept = seam - 1 - reach;
      }
      // Boundaries this seam kept that no piece took stand just before it;
      // the pieces lie beyond them and beyond any insertion standing there.
      const keptEnd = seam - 1 - standingKept;
      let leftEnd = keptEnd;
      while (leftEnd >= 0 && blocking(leftEnd)) leftEnd -= 1;
      let rightStart = seam;
      while (rightStart < out.length && blocking(rightStart)) rightStart += 1;
      const removalMade = addedRemovalSeams.has(recorded)
        ? removalDates.get(recorded)
        : undefined;
      // A pending insertion made before a removed insertion, nearest the seam,
      // is a piece of the record it was made in, as content standing there
      // once that piece is resolved is. Later ones between the pieces,
      // joined neither to the seam nor, made at its edge, to the piece
      // beyond, are new content put beside the seam: they wait on it where
      // the pieces are alike down to its depth, and nothing joins where they
      // are not, as once the pending pieces are resolved.
      const madeBefore = (index: number): boolean => {
        const node = out[index]?.node;
        return (
          removalMade !== undefined &&
          node !== undefined &&
          isTrackedWrapper(node) &&
          (node.info.date ?? "") < removalMade
        );
      };
      /** Whether `row`, listed from the seam's `side`, stands between. */
      const standsBetween = (
        row: readonly SourceOccurrence[],
        side: "before" | "after",
      ): boolean => {
        const facing = row.at(0)?.node;
        return (
          facing === undefined ||
          (isTrackedWrapper(facing) &&
            (facing.resolutionJoins?.[side] ?? 0) === 0 &&
            rowJoinDepth(
              row.map(({ node }) => node),
              side === "before" ? "after" : "before",
            ) === 0)
        );
      };
      let pieceLeft = keptEnd;
      while (pieceLeft > leftEnd && !madeBefore(pieceLeft)) pieceLeft -= 1;
      let pieceRight = seam;
      while (pieceRight < rightStart && !madeBefore(pieceRight))
        pieceRight += 1;
      /** The record the piece at `index` holds at `edge`. */
      const recordOf = (index: number, edge: "start" | "end") => {
        const node = out[index]?.node;
        return node !== undefined && madeBefore(index) && isTrackedWrapper(node)
          ? node.content.at(edge === "end" ? -1 : 0)
          : node;
      };
      // A pending removal can still hold one edge of a split insertion.
      // Compare original pieces through that removal without counting it as
      // a level of their cut.
      const alikePastRemoval = (before: number, after: number): boolean => {
        const leftPiece = out[before]?.node;
        const rightPiece = out[after]?.node;
        if (
          leftPiece === undefined ||
          rightPiece === undefined ||
          !isTrackedWrapper(leftPiece) ||
          !isTrackedWrapper(rightPiece) ||
          !sameStamp(leftPiece, rightPiece) ||
          !madeBefore(before) ||
          !madeBefore(after)
        )
          return false;
        const heldRecord = (index: number, edge: "start" | "end") => {
          let record = recordOf(index, edge);
          let skippedRemoval = false;
          while (
            record !== undefined &&
            (record.type === "deletion" || record.type === "moveFrom") &&
            !resolution.ids.has(record.info.id)
          ) {
            skippedRemoval = true;
            record = record.content.at(edge === "end" ? -1 : 0);
          }
          return { record, skippedRemoval };
        };
        const leftEdge = heldRecord(before, "end");
        const rightEdge = heldRecord(after, "start");
        return (
          (leftEdge.skippedRemoval || rightEdge.skippedRemoval) &&
          alikeDepth(leftEdge.record, rightEdge.record) >= seamDepth - 1
        );
      };
      // Content between two pieces this resolution removes was made inside
      // the removed record, not put beside it: it takes the seam, and the
      // markers kept there, as a piece of that record.
      const removedWithin = (from: number, to: number): boolean =>
        [...addedRemovalSeams].some(
          (at) => at !== recorded && at >= from && at <= to,
        );
      const metLeft = blocking(keptEnd) ? out[keptEnd]?.node : undefined;
      const metRight = blocking(seam) ? out[seam]?.node : undefined;
      const samePendingCut =
        standingKept > 0 &&
        metLeft !== undefined &&
        metRight !== undefined &&
        isTrackedWrapper(metLeft) &&
        isTrackedWrapper(metRight) &&
        sameStamp(metLeft, metRight);
      const sharedDepth = samePendingCut
        ? 1 + alikeDepth(recordOf(keptEnd, "end"), recordOf(seam, "start"))
        : 0;
      const fullyFitsSource = (side: SourceOwnerSide): boolean => {
        const sourceEdge = side === "before" ? "last" : "first";
        const receiver = side === "before" ? metRight : metLeft;
        return (
          (kept?.inEdgeRecords?.[sourceEdge] ?? 0) >= standingKept &&
          sameKeptContainer(
            kept?.edgeContainers?.[sourceEdge],
            recordAt(receiver, side === "before" ? "start" : "end"),
          )
        );
      };
      // Formatting may change the runs on only one side of an original cut.
      // If the markers have no narrower edge container or came from this
      // container, hand over the join at the pieces' common depth, counting
      // their pending wrapper first.
      const sharedContainerCut =
        sharedDepth > 1 &&
        sharedDepth < exactDepth &&
        madeBefore(keptEnd) &&
        madeBefore(seam) &&
        ((kept?.edgeContainers?.first === undefined &&
          kept?.edgeContainers?.last === undefined) ||
          fullyFitsSource("before") ||
          fullyFitsSource("after"));
      const newBetween = pieceLeft < keptEnd || pieceRight > seam;
      const alikePieces =
        alikeDepth(recordOf(pieceLeft, "end"), recordOf(pieceRight, "start")) >=
          exactDepth - 1 ||
        sharedContainerCut ||
        alikePastRemoval(pieceLeft, pieceRight);
      const piecesPending =
        (pieceLeft > leftEnd || pieceRight < rightStart) &&
        pieceLeft >= 0 &&
        pieceRight < out.length &&
        (newBetween || !alikePieces) &&
        !removedWithin(pieceLeft + 1, keptEnd) &&
        !removedWithin(seam + 1, pieceRight) &&
        standsBetween(
          out.slice(pieceLeft + 1, keptEnd + 1).toReversed(),
          "after",
        ) &&
        standsBetween(out.slice(seam, pieceRight), "before");
      if (piecesPending) {
        leftEnd = pieceLeft;
        rightStart = pieceRight;
      }
      // A kept revision's join that meets a pending insertion made inside
      // the record it cut is that insertion's join on the facing side too:
      // accepting the insertion later joins its content with the piece, as
      // accepting both at once does, and rejecting it joins the pieces beyond
      // it, as the seam deferred below does. A removal's seam passes to a
      // pending insertion facing it only where that insertion is a piece of
      // the record the removed content cut (see {@link seamHandsOver}):
      // boundaries it kept standing at the seam go with the join, which
      // later places them inside the record, even to an insertion whose join
      // there is already as deep, made inside that record.
      const handedOver = new Set<number>();
      // Two pieces of one pending insertion with only the kept boundaries
      // between them, alike down to the seam, are those pieces whatever
      // stands beyond them: each takes the join toward the other, so
      // accepting them joins their content around the boundaries.
      const metAcrossKept =
        samePendingCut &&
        (alikeDepth(metLeft, metRight) >= exactDepth ||
          sharedContainerCut ||
          alikePastRemoval(keptEnd, seam));
      const facingJoinAt = (index: number, side: "before" | "after") => {
        const node = out[index]?.node;
        return node !== undefined && isTrackedWrapper(node)
          ? (node.resolutionJoins?.[side] ?? 0)
          : 0;
      };
      // Insertions made after a removed insertion, joined to nothing on the
      // seam's side, are new content put beside it, no piece of the record it
      // cut. With only them between the seam and the list's edge, the piece
      // on that side lies beyond the edge, as removing them with the seam
      // leaves the cut reaching it: the seam waits on them as on insertions
      // between two pieces in the list.
      const laterContentTo = (from: number, to: number, facing: number) =>
        removalMade !== undefined &&
        from < to &&
        facing === 0 &&
        out
          .slice(from, to)
          .every(
            ({ node }) =>
              isTrackedWrapper(node) && (node.info.date ?? "") > removalMade,
          );
      const edgeBefore =
        !metAcrossKept &&
        leftEnd < 0 &&
        rightStart < out.length &&
        laterContentTo(0, keptEnd + 1, facingJoinAt(keptEnd, "after"));
      const edgeAfter =
        !metAcrossKept &&
        leftEnd >= 0 &&
        rightStart >= out.length &&
        laterContentTo(seam, out.length, facingJoinAt(seam, "before"));
      const piecesBeyond =
        !metAcrossKept &&
        (leftEnd >= 0 || edgeBefore) &&
        (rightStart < out.length || edgeAfter);
      const first = seam - standingKept;
      const keptFrom = keptFromIn(first, seam);
      /**
       * How many of the kept boundaries standing at the seam, nearest the
       * insertion at `index` on `side` of it, stand in the record that
       * insertion was made in. A later insertion cut only the record at this
       * edge. Markers outside that record stay beside it when the insertion
       * is kept.
       */
      const keptRecordsFacing = (
        index: number,
        side: "before" | "after",
      ): number => {
        const node = out[index]?.node;
        if (
          kept?.inEdgeRecords === undefined ||
          keptFrom === undefined ||
          node === undefined ||
          !isTrackedWrapper(node) ||
          !isAddedRevision(node) ||
          (node.info.date ?? "") <= keptFrom
        )
          return standingKept;
        return keptRun({
          at: (at) => (at >= first && at < seam ? out[at]?.node : undefined),
          from: side === "before" ? first : seam - 1,
          step: side === "before" ? 1 : -1,
          limit: kept.inEdgeRecords[side === "before" ? "first" : "last"],
        }).records;
      };
      const keptJoinHandsOver =
        keptJoinSeams.has(recorded) && standingKept === 0;
      // A kept revision's join belongs to the record that revision cut,
      // counting that record's own tracked wrapper as its first level.
      // Insertions made before the revision there are no changes made inside
      // that record but pieces of it: resolving them takes that wrapper away,
      // so the join they take is one level less deep, and they take none when
      // that wrapper was all the revision cut. One holding only boundaries
      // has no record for a deeper join to run into: that join goes past it,
      // counting no level of it.
      const keptJoinFrom = removalSeams.has(recorded)
        ? undefined
        : keptJoinDates.get(recorded);
      const takesLevel = (
        index: number,
        depth: number,
        from = keptJoinFrom,
      ): boolean => {
        const node = out[index]?.node;
        return (
          from !== undefined &&
          node !== undefined &&
          isTrackedWrapper(node) &&
          (node.info.date ?? "") < from &&
          (depth === 1 || !node.content.every(isStandingBoundary))
        );
      };
      // An insertion made at the edge of the piece beyond it is part of it:
      // the seam waits on it, and its content takes the seam's join as deep
      // as it is joined to the piece, so accepting it joins the pieces as
      // rejecting the revision after accepting it does.
      const edgeOfPiece = (index: number, side: "before" | "after"): number => {
        if (!piecesBeyond || facingJoinAt(index, side) > 0) return 0;
        return side === "before"
          ? rowJoinDepth(
              out.slice(seam, rightStart).map(({ node }) => node),
              "after",
            )
          : rowJoinDepth(
              out
                .slice(leftEnd + 1, keptEnd + 1)
                .map(({ node }) => node)
                .toReversed(),
              "before",
            );
      };
      const handedSides = new Map<number, SourceOwnerSide>();
      if (keptJoinHandsOver || removalSeams.has(recorded)) {
        // An insertion joined to nothing on the seam's side takes the join
        // only as the edge of the pieces: where the insertion facing it
        // across the seam is joined there, made inside the record, that one
        // takes the kept markers, as it does once the first is resolved.
        const joinedFacing = {
          after: leftEnd !== keptEnd && facingJoinAt(keptEnd, "after") > 0,
          before: rightStart !== seam && facingJoinAt(seam, "before") > 0,
        };
        const facing = (index: number, side: "before" | "after"): void => {
          const occurrence = out[index];
          if (occurrence === undefined)
            panic("A blocking insertion stands in the list.");
          const found = isTrackedWrapper(occurrence.node)
            ? (seamFound.get(occurrence.node.info.id) ?? occurrence.node)
            : occurrence.node;
          // Text typed beside the record, joined to nothing and joining only
          // plain runs, takes no piece of a kept revision's join: the seam
          // waits on its rejection, closed toward the text, as a later
          // insertion interrupting a source cut does.
          const refused = occurrence.node;
          const joins = isBesideContent(refused)
            ? refused.resolutionJoins
            : undefined;
          if (
            keptJoinHandsOver &&
            isTrackedWrapper(refused) &&
            joins !== undefined &&
            !resolution.ids.has(refused.info.id) &&
            (joins.acceptance !== undefined ||
              joins.plainSides?.includes(side) === true)
          ) {
            const deferred = withJoins(withPlainSide(refused, side), {
              deferredRemove: canonicalDeferredGroups([
                ...(joins.deferredRemove ?? []),
                { depth: seamDepth, blockers: [refused.info.id] },
              ]),
            });
            carryResolutionState(resolution, refused, deferred);
            out[index] = occurrenceOf(deferred, occurrence);
            handedOver.add(index);
            const beyondAt = index + (side === "before" ? 1 : -1);
            if (blocking(beyondAt)) facing(beyondAt, side);
            return;
          }
          const facingJoin = facingJoinAt(index, side);
          const yieldsKept =
            facingJoin === 0 &&
            joinedFacing[side === "after" ? "before" : "after"];
          const handsOver = seamHandsOver({
            seam: keptJoinHandsOver ? "keptJoin" : "removal",
            piecesBeyond,
            facingJoin,
          });
          const joinedEdge = handsOver ? seamDepth : edgeOfPiece(index, side);
          if (joinedEdge === 0) return;
          // New content made beside the record the join belongs to, joined to
          // nothing, takes none of it: made after the revision that recorded
          // the join, or after the record an older change handed it was cut.
          if (
            keptJoinHandsOver &&
            keptJoinFrom !== undefined &&
            isTrackedWrapper(occurrence.node) &&
            ((occurrence.node.info.date ?? "") > keptJoinFrom ||
              keptJoinsHandedFromOlder.has(recorded)) &&
            besideAlikeRecord(
              found,
              side === "before" ? "start" : "end",
              out[side === "before" ? leftEnd : rightStart]?.node,
            )
          )
            return;
          // A removed insertion whose join on one side was cancelled hands no
          // seam across it: not to the piece it was made beside there, nor to
          // content made inside it later on the side it is joined on.
          const toward = side === "after" ? "before" : "after";
          const removedJoins = keptJoinHandsOver
            ? undefined
            : removalJoins.get(recorded);
          const removedFrom = removalDates.get(recorded);
          if (
            removedJoins !== undefined &&
            removedFrom !== undefined &&
            facingJoin === 0 &&
            ((removedJoins[toward] === 0 &&
              removedJoins[side] > 0 &&
              takesLevel(index, seamDepth, removedFrom)) ||
              (removedJoins[side] === 0 &&
                removedJoins[toward] > 0 &&
                isTrackedWrapper(occurrence.node) &&
                (occurrence.node.info.date ?? "") > removedFrom))
          )
            return;
          const ordinaryDepth = takesLevel(index, seamDepth)
            ? seamDepth - 1
            : seamDepth;
          const handoverDepth = sharedContainerCut
            ? sharedDepth
            : ordinaryDepth;
          const seamFrom = keptJoinFrom ?? removedFrom;
          const { node, takesKept } = handJoin({
            node: occurrence.node,
            side,
            depth: Math.min(handoverDepth, joinedEdge),
            ...(seamFrom !== undefined &&
              isTrackedWrapper(occurrence.node) && {
                origin:
                  seamFrom < (occurrence.node.info.date ?? "")
                    ? "older"
                    : "later",
              }),
          });
          if (
            node !== occurrence.node &&
            isTrackedWrapper(found) &&
            !seamFound.has(found.info.id)
          )
            seamFound.set(found.info.id, found);
          let tookKept = false;
          // Content made after the removed insertion at the edge of the piece
          // beyond takes the seam's join as that piece's edge, not the
          // boundaries the removal kept: accepting it before the removal
          // leaves them standing beside the piece, outside it.
          const madeAfterRemoved =
            !handsOver &&
            removedFrom !== undefined &&
            isTrackedWrapper(occurrence.node) &&
            (occurrence.node.info.date ?? "") > removedFrom;
          if (
            standingKept > 0 &&
            keptFrom !== undefined &&
            takesKept &&
            !yieldsKept &&
            !madeAfterRemoved
          ) {
            const receiverBefore = side === "after";
            const records = keptRecordsFacing(
              index,
              receiverBefore ? "before" : "after",
            );
            tookKept = nameKeptPiece(
              receiverBefore ? first : seam - records,
              receiverBefore ? first + records : seam,
              keptCutHolders(
                receiverBefore
                  ? { before: changeAtEdge(node, "end") }
                  : { after: changeAtEdge(node, "start") },
              ),
            );
          }
          if (node === occurrence.node && !tookKept) return;
          if (node !== occurrence.node && !handsOver)
            handedSides.set(index, side);
          out[index] = occurrenceOf(node, occurrence);
          handedOver.add(index);
        };
        const matchesSource = (side: SourceOwnerSide): boolean => {
          const onRight = side === "before";
          const at = onRight ? seam : keptEnd;
          const sourceEdge = onRight ? "last" : "first";
          return (
            at !== (onRight ? rightStart : leftEnd) &&
            facingJoinAt(at, side) > 0 &&
            (kept?.inEdgeRecords?.[sourceEdge] ?? 0) > 0 &&
            sameKeptContainer(
              kept?.edgeContainers?.[sourceEdge],
              recordAt(out[at]?.node, onRight ? "start" : "end"),
            )
          );
        };
        // If one proven cut piece is entirely held for removal, its opposite
        // can keep the boundaries through a later acceptance of that removal.
        const leftHeld = metAcrossKept && pendingRemoval(metLeft);
        const rightHeld = metAcrossKept && pendingRemoval(metRight);
        const fitsRight = sharedContainerCut && fullyFitsSource("before");
        const fitsLeft = sharedContainerCut && fullyFitsSource("after");
        let rightFirst = matchesSource("before") && !matchesSource("after");
        if (fitsRight !== fitsLeft) rightFirst = fitsRight;
        if (leftHeld !== rightHeld) rightFirst = leftHeld;
        if (rightFirst && rightStart !== seam) facing(seam, "before");
        if (leftEnd !== keptEnd) facing(keptEnd, "after");
        if (!rightFirst && rightStart !== seam) facing(seam, "before");
      }
      // A piece the seam joins can still be held in a pending deletion or
      // move source at its edge: it stands only once that is rejected, and
      // goes if it is accepted, so the seam waits on it too.
      const holdsPiece = (index: number, edge: "start" | "end"): boolean => {
        const node = out[index]?.node;
        const otherAt = edge === "end" ? rightStart : leftEnd;
        const other = out[otherAt]?.node;
        if (
          node === undefined ||
          other === undefined ||
          (node.type !== "deletion" && node.type !== "moveFrom") ||
          node.resolutionJoins === undefined ||
          resolution.ids.has(node.info.id)
        )
          return false;
        const piece = edge === "end" ? node.content.at(-1) : node.content.at(0);
        // Facing it, the other piece can be held in a pending removal too,
        // or be a pending insertion's piece, which presents its content.
        let facing: InlineNode | undefined = other;
        if (
          (other.type === "deletion" || other.type === "moveFrom") &&
          !resolution.ids.has(other.info.id)
        )
          facing = edge === "end" ? other.content.at(0) : other.content.at(-1);
        else if (madeBefore(otherAt))
          facing = recordOf(otherAt, edge === "end" ? "start" : "end");
        return (
          piece !== undefined &&
          facing !== undefined &&
          sameOwnFields(piece, facing)
        );
      };
      const leftHolder =
        leftEnd >= 0 && rightStart < out.length && holdsPiece(leftEnd, "end")
          ? leftEnd
          : undefined;
      const rightHolder =
        leftEnd >= 0 &&
        rightStart < out.length &&
        holdsPiece(rightStart, "start")
          ? rightStart
          : undefined;
      // Insertions whose own removal joins nothing become a join only by
      // waiting on the seam: they wait only with records beyond them that
      // are pieces of the record it cut, alike, as rejecting them joins
      // those. Boundaries standing there are none; with no alike pieces
      // beyond them the facing insertion holds the join. Insertions cutting
      // a record themselves wait to take the seam's depth into that cut.
      const pieceBeyond = (from: number, step: 1 | -1) => {
        let index = from;
        while (isStandingBoundary(out[index]?.node)) index += step;
        return out[index]?.node;
      };
      const beyondLeft = leftEnd < 0 ? undefined : pieceBeyond(leftEnd, -1);
      const beyondRight = pieceBeyond(rightStart, 1);
      const cutsOwn = [
        ...Array.from(
          { length: keptEnd - leftEnd },
          (_, offset) => leftEnd + 1 + offset,
        ),
        ...Array.from(
          { length: rightStart - seam },
          (_, offset) => seam + offset,
        ),
      ].every((index) => {
        const node = out[index]?.node;
        return (
          node !== undefined &&
          isTrackedWrapper(node) &&
          (node.resolutionJoins?.remove ?? 0) > 0
        );
      });
      // Pending insertions beyond them are such pieces when they are alike
      // down to the seam's depth: the removed content was made inside that
      // insertion, and rejecting the insertions between them joins it. A
      // pending deletion's pieces hold no content made inside them: they wait
      // only as holders of a piece alike across the seam (above).
      const pendingPieces =
        beyondLeft !== undefined &&
        beyondRight !== undefined &&
        isTrackedWrapper(beyondLeft) &&
        isTrackedWrapper(beyondRight) &&
        isAddedRevision(beyondLeft) &&
        isAddedRevision(beyondRight) &&
        !resolution.ids.has(beyondLeft.info.id) &&
        !resolution.ids.has(beyondRight.info.id) &&
        alikeDepth(beyondLeft, beyondRight) >= exactDepth;
      const mayWait =
        cutsOwn ||
        edgeBefore ||
        edgeAfter ||
        leftHolder !== undefined ||
        rightHolder !== undefined ||
        pendingPieces ||
        (piecesPending && alikePieces) ||
        (beyondLeft !== undefined &&
          beyondRight !== undefined &&
          !isTrackedWrapper(beyondLeft) &&
          !isTrackedWrapper(beyondRight) &&
          sameOwnFields(beyondLeft, beyondRight) &&
          // An unrelated empty container matches the outer fields only. It
          // supplies no piece of a deeper join on the far side of the blocker.
          (exactDepth === 1 ||
            (!isEmptyContainer(beyondLeft) && !isEmptyContainer(beyondRight))));
      // A piece of the record a kept revision or a removed insertion cut
      // passes the seam on beyond it as deep as it is itself joined there, its
      // own wrapper gone, as content made inside it keeps its join once the
      // piece is rejected first. What stands beyond one joined to nothing is
      // no piece of the record, and the seam waits on it for nothing.
      const passedOn = (
        depth: number,
        index: number,
        far: SourceOwnerSide,
      ): number => {
        const node = out[index]?.node;
        return node !== undefined &&
          isTrackedWrapper(node) &&
          takesLevel(index, depth, keptJoinFrom ?? removalDates.get(recorded))
          ? Math.min(depth - 1, node.resolutionJoins?.[far] ?? 0)
          : depth;
      };
      let deferredDepth = exactDepth;
      for (let index = keptEnd; index > leftEnd; index -= 1)
        deferredDepth = passedOn(deferredDepth, index, "before");
      for (let index = seam; index < rightStart; index += 1)
        deferredDepth = passedOn(deferredDepth, index, "after");
      const leftChange =
        leftHolder === undefined ? undefined : out[leftHolder]?.node;
      const rightChange =
        rightHolder === undefined ? undefined : out[rightHolder]?.node;
      const cutsRemovalWrapper =
        leftEnd === keptEnd &&
        rightStart === seam &&
        leftChange !== undefined &&
        rightChange !== undefined &&
        isRemovedRevisionNode(leftChange) &&
        isRemovedRevisionNode(rightChange) &&
        sameStamp(leftChange, rightChange) &&
        // A removal nested inside the removed insertion with the same stamp
        // means the outer deletion ran across this insertion.
        !(
          seamInnerRemovals
            .get(recorded)
            ?.some((inner) => sameStamp(leftChange, inner)) ?? false
        ) &&
        // A deletion that also wraps the kept markers was made across this
        // insertion. It holds the two cut pieces without supplying a level.
        !out
          .slice(keptEnd + 1, seam)
          .some(
            ({ node }) =>
              isRemovedRevisionNode(node) && sameStamp(leftChange, node),
          );
      // The held join starts inside the wrapper that the insertion cut.
      if (cutsRemovalWrapper) {
        deferredDepth -= 1;
        // A cut through only the revision wrapper stops between its runs.
        // Passing it to either piece would also join their inner containers.
        if (
          deferredDepth === 0 &&
          leftChange.resolutionJoins?.after === 0 &&
          rightChange.resolutionJoins?.before === 0
        )
          continue;
      }
      if (
        (leftEnd !== keptEnd ||
          rightStart !== seam ||
          leftHolder !== undefined ||
          rightHolder !== undefined) &&
        !metAcrossKept &&
        mayWait &&
        deferredDepth > 0 &&
        (leftEnd >= 0 || edgeBefore) &&
        (rightStart < out.length || edgeAfter)
      ) {
        const blockerIndices = [
          ...(leftHolder === undefined ? [] : [leftHolder]),
          ...Array.from(
            { length: keptEnd - leftEnd },
            (_, offset) => leftEnd + 1 + offset,
          ),
          ...Array.from(
            { length: rightStart - seam },
            (_, offset) => seam + offset,
          ),
          ...(rightHolder === undefined ? [] : [rightHolder]),
        ];
        // Accepted text joined to a piece of a record continues that record
        // across a pending removal holding its other piece, and nothing
        // else stands between them: rejecting the removal joins that piece
        // at its edge, and accepting it joins the text with what stands
        // beyond its place, as resolving both at once does.
        const holder = leftHolder ?? rightHolder;
        const held = holder === undefined ? undefined : out[holder];
        if (
          holder !== undefined &&
          held !== undefined &&
          payloadJoinSeams.has(recorded) &&
          blockerIndices.length === 1 &&
          standingKept === 0 &&
          isTrackedWrapper(held.node) &&
          held.node.resolutionJoins !== undefined
        ) {
          const edge = holder === leftHolder ? "after" : "before";
          // The text across the seam, and what stands beyond the removal.
          const text = out[edge === "after" ? rightStart : leftEnd]?.node;
          const beyond = out[edge === "after" ? holder - 1 : holder + 1]?.node;
          const piece =
            edge === "after"
              ? held.node.content.at(-1)
              : held.node.content.at(0);
          const joinWith = (record: InlineNode | undefined): number => {
            if (record === undefined || text === undefined) return 0;
            return edge === "after"
              ? payloadJoinDepth(record, text, deferredDepth)
              : payloadJoinDepth(text, record, deferredDepth);
          };
          // The removal now meets the text there, no source piece: kept or
          // removed, it joins the text as the text's own join does.
          out[holder] = occurrenceOf(
            withJoins(held.node, {
              ...sideJoin(edge, joinWith(piece)),
              remove: joinWith(beyond),
            }),
            held,
          );
          continue;
        }
        const blockers = blockerIndices.flatMap((index) => {
          const node = out[index]?.node;
          return node !== undefined && isTrackedWrapper(node)
            ? [node.info.id]
            : [];
        });
        for (const index of blockerIndices) {
          const occurrence = out[index];
          const node = occurrence?.node;
          if (
            occurrence === undefined ||
            node === undefined ||
            !isTrackedWrapper(node) ||
            node.resolutionJoins === undefined
          )
            panic("A deferring seam blocker is a pending change with joins.");
          const groups = [...(node.resolutionJoins.deferredRemove ?? [])];
          let edge: { edge?: "start" | "end" } = {};
          if (index === leftHolder) edge = { edge: "end" };
          if (index === rightHolder) edge = { edge: "start" };
          const handedSide = handedSides.get(index);
          groups.push({
            depth: deferredDepth,
            blockers,
            ...edge,
            ...(handedSide === undefined ? {} : { handedSide }),
          });
          // Pieces of the cut removal copy its outer joins. Their internal
          // edges meet at the held cut and take only that cut's depth.
          const joins = { ...node.resolutionJoins };
          if (cutsRemovalWrapper) {
            if (edge.edge === "start") joins.before = 0;
            if (edge.edge === "end") joins.after = 0;
          }
          out[index] = occurrenceOf(
            Object.assign({}, node, {
              resolutionJoins: Object.assign(joins, {
                deferredRemove: canonicalDeferredGroups(groups),
              }),
            }),
            occurrence,
          );
        }
        // The blockers take the kept boundaries standing at the seam: those
        // name the blockers' side, or both, as their cut's piece.
        const blockedBefore = leftEnd !== keptEnd || leftHolder !== undefined;
        const blockedAfter = rightStart !== seam || rightHolder !== undefined;
        let blockedSide: KeptCutPiece = blockedBefore ? "before" : "after";
        if (blockedBefore && blockedAfter) blockedSide = "both";
        // Those outside the record a later insertion joined to the seam was
        // made in name both: the seam they wait on takes them, the
        // insertion's own join does not.
        const beforeHoldsRemoval =
          blockedSide === "both" && pendingRemoval(out[keptEnd]?.node);
        const afterHoldsRemoval =
          blockedSide === "both" && pendingRemoval(out[seam]?.node);
        const facesBefore = blockedBefore && !beforeHoldsRemoval;
        const facingAt = facesBefore ? keptEnd : seam;
        const facingSide = facesBefore ? "before" : "after";
        const joined =
          (blockedSide !== "both" ||
            beforeHoldsRemoval !== afterHoldsRemoval) &&
          facingJoinAt(facingAt, facesBefore ? "after" : "before") > 0;
        const inside = joined
          ? keptRecordsFacing(facingAt, facingSide)
          : standingKept;
        const insideStart = facesBefore ? first : seam - inside;
        const insideEnd = facesBefore ? first + inside : seam;
        const holders = keptCutHolders({
          before: blockedBefore
            ? changeAtEdge(out[keptEnd]?.node, "end")
            : undefined,
          after: blockedAfter
            ? changeAtEdge(out[seam]?.node, "start")
            : undefined,
        });
        // A kept change's seam is not the cut these markers stood in: a
        // pending deletion waiting on it, its record ending with it, leaves
        // them no piece once accepted, as accepting it first does.
        const waitsOnDeletionsOnly =
          !removalSeams.has(recorded) &&
          leftEnd === keptEnd &&
          rightStart === seam;
        if (
          waitsOnDeletionsOnly &&
          !continuesRecord(leftChange, "before") &&
          !continuesRecord(rightChange, "after")
        )
          continue;
        nameKeptPiece(insideStart, insideEnd, holders);
        if (holders !== undefined && inside < standingKept)
          nameKeptPiece(first, seam, { ...holders, scope: "seam" });
        continue;
      }
      // With no piece beyond the pending insertions to defer on, nothing
      // joins now: the insertion facing the kept piece holds its join.
      if (handedOver.size > 0) continue;
    }
    // Later independent edits may make a recorded seam non-alike. Join
    // only the recorded depth and matching fields, preserving those edits.
    let met: InlineNode[];
    // A removal's seam joins the source pieces either side of it. Accepted
    // new content standing there is no such piece: it merges with a
    // neighbour only as far as they are alike, as a direct replacement does.
    const besidePayload =
      leftOccurrence?.payload === true || rightOccurrence?.payload === true;
    if (
      exactDepth !== undefined &&
      exactDepth > 1 &&
      besidePayload &&
      keptJoinSeams.has(recorded) &&
      !removalSeams.has(recorded) &&
      (emptyBesideAcceptedContent(
        leftOccurrence,
        rightOccurrence,
        "after",
        resolution,
      ) ||
        emptyBesideAcceptedContent(
          rightOccurrence,
          leftOccurrence,
          "before",
          resolution,
        ))
    )
      continue;
    if (
      exactDepth !== undefined &&
      payloadJoinSeams.has(recorded) &&
      besidePayload
    )
      exactDepth = payloadJoinDepth(left, right, exactDepth);
    if (
      merges.has(recorded) ||
      (exactDepth !== undefined && removalSeams.has(recorded) && besidePayload)
    ) {
      // Accepted new content merges with a plain neighbour it is alike, and
      // records no seam on a neighbour's pending review: it is no piece of it.
      // Inside alike containers it meets, its runs merge as plain runs.
      if (besidePayload && !alikeAtReviewSeam(left, right)) met = [left, right];
      else if (besidePayload && left.type !== "run" && right.type !== "run")
        met =
          mergeLists(
            [left],
            [right],
            payloadJoinDepth(left, right, Number.POSITIVE_INFINITY),
            { mode: "asFarAsAlike" },
          ) ?? panic("An as-far-as-alike merge always returns its records.");
      else if (exactDepth === undefined && meetSeparateChanges(left, right))
        met = [left, right];
      else met = mergeAtSeam(left, right, emptiedIn(resolution));
    } else if (exactDepth === undefined) {
      met = foldAtSeam(left, right, emptiedIn(resolution));
    } else {
      // A resolution, this one or an earlier, can empty an original cut
      // fragment. Its surviving identity folds back before measuring the
      // remaining depth. An authored empty container not emptied by this
      // resolution is unrelated to the surviving neighbour and stays separate.
      if (
        resolution.decision === REVISION_DECISIONS.ACCEPT &&
        removalSeams.has(recorded) &&
        !besidePayload &&
        ((isEmptyContainer(left) && !resolution.emptied.has(left)) ||
          (isEmptyContainer(right) && !resolution.emptied.has(right)))
      )
        continue;
      const cutFrom = cutDates.get(recorded);
      const folded = foldAtCut({
        left,
        right,
        depth: exactDepth,
        emptied: emptiedIn(resolution),
      });
      if (folded.length === 1) met = folded;
      else if (
        cutFrom !== undefined &&
        meetYoungerChanges(left, right, cutFrom)
      )
        met = [left, right];
      else {
        const held = deferNestedRemovalSeam(left, right, exactDepth);
        const deferred = deferRunReviewSeam({
          left: held[0],
          right: held[1],
          depth: exactDepth,
        });
        const deferredLeft =
          deferred.at(0) ?? panic("A recorded seam retains its left node.");
        const deferredRight =
          deferred.at(1) ?? panic("A recorded seam retains its right node.");
        met =
          mergeLists([deferredLeft], [deferredRight], exactDepth, {
            mode: "asFarAsAlike",
          }) ?? panic("An as-far-as-alike merge always returns its records.");
      }
    }
    if (met.length === 1) {
      const merged = met.at(0) ?? panic("A single merged record exists.");
      for (const [id, into] of rejoinedPieceIds({
        left,
        right,
        merged: [merged],
      })) {
        retired.set(id, into);
        resolution.rejoined.set(id, into);
      }
      const outerEdges: CutEdges = {};
      const first = resolution.cutEdges.get(left)?.first;
      const last = resolution.cutEdges.get(right)?.last;
      if (first !== undefined) outerEdges.first = first;
      if (last !== undefined) outerEdges.last = last;
      resolution.cutEdges.set(merged, outerEdges);
      // A neighbouring fold can still reach the rebuilt piece. Keep its
      // outside boundaries closed even after joining its source fragments.
      withClosedOuterEdges({
        left,
        right,
        merged,
        closed: resolution.closedEmptied,
      });
      const leftOwner = leftOccurrence?.owner;
      const rightOwner = rightOccurrence?.owner;
      if (leftOwner !== undefined && rightOwner !== undefined) {
        const leftRoot = sourceOwnerRoot(leftOwner);
        const rightRoot = sourceOwnerRoot(rightOwner);
        if (leftRoot !== rightRoot) {
          if (
            leftRoot.state.type !== "source" ||
            rightRoot.state.type !== "source"
          )
            panic("Only source owners can merge.");
          rightRoot.state = { type: "merged", into: leftRoot };
        }
      }
      out.splice(
        seam - 1,
        2,
        occurrenceOf(
          merged,
          leftOwner === undefined ? rightOccurrence : leftOccurrence,
        ),
      );
    } else {
      if (met.length !== 2)
        panic("A seam retains two roots or joins them into one.");
      const metLeft =
        met.at(0) ?? panic("An unjoined seam retains its left root.");
      const metRight =
        met.at(1) ?? panic("An unjoined seam retains its right root.");
      out.splice(
        seam - 1,
        2,
        occurrenceOf(carrySeam(metLeft, "after", exactDepth), leftOccurrence),
        occurrenceOf(
          carrySeam(metRight, "before", exactDepth),
          rightOccurrence,
        ),
      );
    }
  }
  if (retired.size > 0) {
    const rejoined = withRejoinedBlockers({
      nodes: out.map(({ node }) => node),
      retired,
      resolution,
    });
    for (const [index, node] of rejoined.entries())
      out[index] = occurrenceOf(node, out[index]);
  }
  // Kept markers the changes this resolution removed left with nothing on
  // one side name no piece there, wherever the removal's seam put them.
  for (const [index, occurrence] of out.entries()) {
    const gone =
      occurrence.source === undefined
        ? undefined
        : emptiedBeside.get(occurrence.source);
    if (gone === undefined) continue;
    const node = withKeptCutBesideRemoved(occurrence.node, {
      gone,
      known: resolution.relocated.nodes,
    });
    if (node === occurrence.node) continue;
    out[index] = occurrenceOf(node, occurrence);
    changed = true;
  }
  // Boundaries standing at the list's edge hold no piece of a nested cut: the
  // edge is the first piece's beyond them, as the source edges above are.
  let firstAt = 0;
  while (firstAt < out.length - 1 && isStandingBoundary(out[firstAt]?.node))
    firstAt += 1;
  let lastAt = out.length - 1;
  while (lastAt > 0 && isStandingBoundary(out[lastAt]?.node)) lastAt -= 1;
  const first = out.at(firstAt)?.node;
  const last = out.at(lastAt)?.node;
  const nestedFirst =
    first === undefined ? undefined : resolution.cutEdges.get(first)?.first;
  const nestedLast =
    last === undefined ? undefined : resolution.cutEdges.get(last)?.last;
  if (nestedFirst !== undefined)
    edges.first = Math.max(edges.first ?? 0, nestedFirst);
  if (nestedLast !== undefined)
    edges.last = Math.max(edges.last ?? 0, nestedLast);
  const resolvedNodes = out.map(({ node }) => node);
  return {
    // A paragraph's own list is settled once the joins stand: one can put a
    // pending change beside a marker its paragraph leaves waiting on nothing.
    // So are a nested list's edges: what meets them from outside, as the
    // paragraph mark beside the record's edge, is only known there, so the
    // markers at them keep their cut until then.
    nodes:
      path.length === 0
        ? resolvedNodes
        : [
            ...settleKeptCuts(resolvedNodes, {
              known: resolution.relocated.nodes,
              rebuilt: (from, to) => carryResolutionState(resolution, from, to),
              outside: {
                start: KEPT_CUT_EDGES.UNSETTLED,
                end: KEPT_CUT_EDGES.UNSETTLED,
              },
            }),
          ],
    changed,
    edges,
    ...(enclosing.length === 0 ? {} : { enclosing }),
  };
};

/**
 * What a deleted mark that joins past tables pending deletion
 * (`joinsPastTables`) meets once this resolution is applied: the paragraph
 * it joins (`clear`), a table that stays, so the join it waited on cannot
 * happen (`retired`), or a table whose deletion stays pending, under whose
 * author the break then waits (`pending`). `reached` says whether this
 * resolution resolves any of those tables' deletions.
 */
const tablesAwaitedByMark = (
  blocks: readonly BlockContent[],
  index: number,
  { ids, decision }: Resolution,
):
  | { kind: "clear"; reached: boolean }
  | { kind: "retired" }
  | { kind: "pending"; info: ParagraphMarkChange["info"] } => {
  let pending: ParagraphMarkChange["info"] | undefined;
  let reached = false;
  for (let at = index + 1; at < blocks.length; at += 1) {
    const block = blocks[at];
    if (block === undefined || block.type === "paragraph") break;
    if (isBlockBoundary(block)) continue;
    if (block.type !== "table" || block.rows.length === 0)
      return { kind: "retired" };
    for (const { structuralChange: change } of block.rows) {
      if (change?.type !== "tableRowDeletion") return { kind: "retired" };
      if (!ids.has(change.info.id)) pending ??= change.info;
      else if (decision === REVISION_DECISIONS.REJECT)
        return { kind: "retired" };
      else reached = true;
    }
  }
  return pending === undefined
    ? { kind: "clear", reached }
    : { kind: "pending", info: pending };
};

/**
 * What a mark ending a block content control, deleted or moved away, meets
 * after the control once this resolution is applied, where the bare
 * paragraph there holds only content pending removal: accepting that
 * removal leaves it empty for the join to take
 * (`emptyParagraphAfterControl`), so the join waits on it. `clear` once each
 * of those records is accepted (`reached`: by this resolution), `retired`
 * once one is rejected, the paragraph then keeping content and the break
 * staying, `pending` while one stays pending, under whose author the break
 * then waits. `undefined` where the mark ends no control or the paragraph
 * after it holds anything else, or nothing.
 */
const followerAwaitedByMark = (
  body: DocumentBody,
  location: Pick<ParagraphLocation, "list" | "index">,
  { ids, decision }: Resolution,
):
  | { kind: "clear"; reached: boolean }
  | { kind: "retired" }
  | { kind: "pending"; info: ParagraphMarkChange["info"] }
  | undefined => {
  const follower = paragraphAfterControl(body, location)?.follower;
  const records = follower?.content.flatMap((item) =>
    item.type === "deletion" || item.type === "moveFrom" ? [item] : [],
  );
  if (
    follower === undefined ||
    records === undefined ||
    records.length === 0 ||
    records.length !== follower.content.length
  )
    return undefined;
  let pending: ParagraphMarkChange["info"] | undefined;
  let reached = false;
  for (const record of records) {
    if (!ids.has(record.info.id)) pending ??= record.info;
    else if (decision === REVISION_DECISIONS.REJECT) return { kind: "retired" };
    else reached = true;
  }
  return pending === undefined
    ? { kind: "clear", reached }
    : { kind: "pending", info: pending };
};

/** A paragraph's review fields once its property changes and mark are resolved; `undefined` when unchanged. */
const resolveParagraphReview = (
  paragraph: Paragraph,
  { ids, decision }: Resolution,
  keepsBreak: boolean,
): ParagraphReviewFields | undefined => {
  const review = reviewFieldsOf(paragraph);
  let changed = false;
  let restoresParagraphProperties = false;
  const changes = paragraph.propertyChanges ?? [];
  const selected = (change: (typeof changes)[number]): boolean =>
    ids.has(change.info.id);
  if (changes.some(selected)) {
    changed = true;
    let remaining = changes.filter((change) => !selected(change));
    if (decision === REVISION_DECISIONS.REJECT) {
      const removed = removePropertyChanges(changes, selected);
      if (removed.kind !== "unchanged") {
        remaining = removed.remaining;
      }
      if (removed.kind === "restore") {
        restoresParagraphProperties = true;
        // A property change records paragraph properties: the mark's run properties stay.
        const restored = withMarkFormatting(
          removed.previous,
          paragraph.formatting,
        );
        if (restored === undefined) {
          delete review.formatting;
        } else {
          review.formatting = restored;
        }
        // The restored properties are the recorded ones the paragraph
        // states, never effective values a list level projected.
        registerStatedParagraphFormatting(review);
      }
    }
    if (remaining.length > 0) {
      review.propertyChanges = remaining;
    } else {
      delete review.propertyChanges;
    }
  }
  const markProperties = paragraph.markPropertyChange;
  if (markProperties !== undefined && ids.has(markProperties.info.id)) {
    changed = true;
    delete review.markPropertyChange;
    if (decision === REVISION_DECISIONS.REJECT) {
      const authored = restoresParagraphProperties
        ? review.formatting
        : getParagraphPropertySnapshot(paragraph);
      const restored = withMarkFormatting(
        review.formatting,
        markProperties.previousFormatting,
      );
      if (restored === undefined || Object.keys(restored).length === 0)
        delete review.formatting;
      else review.formatting = restored;
      const snapshot = withMarkFormatting(
        authored,
        markProperties.previousFormatting,
      );
      if (structurallyEqual(snapshot, review.formatting))
        registerStatedParagraphFormatting(review);
      else registerParagraphPropertySnapshot({ paragraph: review, snapshot });
    }
  }
  if (keepsBreak) {
    changed = true;
    delete review.pPrMark;
  }
  return changed ? review : undefined;
};

/** Revision ids resolution reaches: tracked changes and run property changes in content, and a paragraph's own. */
const reachableIds = (paragraph: Paragraph): Set<number> => {
  const out = new Set<number>();
  for (const change of paragraph.propertyChanges ?? []) out.add(change.info.id);
  if (paragraph.markPropertyChange !== undefined)
    out.add(paragraph.markPropertyChange.info.id);
  if (paragraph.pPrMark !== undefined) out.add(paragraph.pPrMark.info.id);
  if (paragraph.pPrMark?.deletion !== undefined)
    out.add(paragraph.pPrMark.deletion.info.id);
  const visit = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (isTrackedWrapper(node)) out.add(node.info.id);
      for (const change of ownRunPropertyChanges(node)) out.add(change.info.id);
      for (const id of fieldHeldChangeIds(node)) out.add(id);
      if (node.type === "complexField")
        for (const run of node.fieldCode)
          for (const change of run.propertyChanges ?? [])
            out.add(change.info.id);
      visit(nestedRecords(node) ?? []);
    }
  };
  visit(paragraph.content);
  return out;
};

/**
 * Whether the record a paragraph's content starts with, and the one it ends
 * with, are containers resolution emptied. The record is the innermost one at
 * that edge, down the chain of first (or last) children: a join merges alike
 * containers down that chain, so it is the one a join meets.
 */
type EmptiedEnds = { first: boolean; last: boolean };

const NO_EMPTIED_ENDS: EmptiedEnds = { first: false, last: false };

/** The innermost record at one edge of a list, down the chain of first or last children. */
const edgeRecord = (
  nodes: readonly InlineNode[],
  edge: "first" | "last",
): InlineNode | undefined => {
  const at = (list: readonly InlineNode[]): InlineNode | undefined =>
    edge === "first" ? list.at(0) : list.at(-1);
  let node = at(nodes);
  while (node !== undefined) {
    const children = childNodes(node);
    const inner = children === undefined ? undefined : at(children);
    if (inner === undefined) return node;
    node = inner;
  }
  return node;
};

/** Which edges of a list end in a record `emptied` holds. */
const emptiedEndsOf = (
  nodes: readonly InlineNode[],
  emptied: Emptied,
): EmptiedEnds => {
  const first = edgeRecord(nodes, "first");
  const last = edgeRecord(nodes, "last");
  return {
    first:
      first !== undefined &&
      emptied.has(first) &&
      emptied.closed?.before.has(first) !== true,
    last:
      last !== undefined &&
      emptied.has(last) &&
      emptied.closed?.after.has(last) !== true,
  };
};

/**
 * The emptied ends of each paragraph resolution changed, by paragraph id.
 * Staging the inline changes copies their records, so a join finds them by
 * position rather than by identity.
 */
type EmptiedEndsById = Map<string, EmptiedEnds>;

type DeferredSplitSeamOptions = {
  left: readonly InlineNode[];
  right: readonly InlineNode[];
  depth: number;
};
const standingInKeptCut = (node: InlineNode | undefined): boolean =>
  node !== undefined && standsInKeptCut(node);

/** Preserve the recorded source seam when later pending insertions stand at it. */
const deferSplitSeam = ({
  left,
  right,
  depth,
}: DeferredSplitSeamOptions): {
  left: readonly InlineNode[];
  right: readonly InlineNode[];
} => {
  if (depth === 0) return { left, right };
  const last = left.at(-1);
  const first = right.at(0);
  const lastChildren = last === undefined ? undefined : childNodes(last);
  const firstChildren = first === undefined ? undefined : childNodes(first);
  if (
    last !== undefined &&
    first !== undefined &&
    lastChildren !== undefined &&
    firstChildren !== undefined &&
    sameOwnFields(last, first)
  ) {
    const inner = deferSplitSeam({
      left: lastChildren,
      right: firstChildren,
      depth: depth - 1,
    });
    if (inner.left === lastChildren && inner.right === firstChildren)
      return { left, right };
    return {
      left: [...left.slice(0, -1), rebuildNode(last, inner.left)],
      right: [rebuildNode(first, inner.right), ...right.slice(1)],
    };
  }
  const blocking = (node: InlineNode | undefined): boolean =>
    node !== undefined &&
    isAddedRevision(node) &&
    isTrackedWrapper(node) &&
    node.resolutionJoins !== undefined;
  // A kept boundary can stand between the paragraph edge and the insertion
  // blocking its split seam. Read past those boundaries to defer the seam on
  // the insertion; when it goes, the boundaries still land inside the source
  // pieces as they do when both revisions are rejected together.
  let leftBlockerEnd = left.length;
  while (
    leftBlockerEnd > 0 &&
    standingInKeptCut(itemBefore(left, leftBlockerEnd))
  )
    leftBlockerEnd -= 1;
  let rightBlockerStart = 0;
  while (
    rightBlockerStart < right.length &&
    standingInKeptCut(right.at(rightBlockerStart))
  )
    rightBlockerStart += 1;
  let leftEnd = leftBlockerEnd - 1;
  let rightStart = rightBlockerStart;
  while (leftEnd >= 0 && blocking(left.at(leftEnd))) leftEnd -= 1;
  while (rightStart < right.length && blocking(right.at(rightStart)))
    rightStart += 1;
  // Pending revisions can themselves be the two source fragments. Keep
  // those outside the blocker group; only insertions between them defer it.
  let sourcePair = false;
  for (
    let leftIndex = leftBlockerEnd - 1;
    leftIndex > leftEnd && !sourcePair;
    leftIndex -= 1
  ) {
    const leftSource = left.at(leftIndex);
    if (leftSource === undefined) panic("A scanned source fragment exists.");
    for (
      let rightIndex = rightBlockerStart;
      rightIndex < rightStart;
      rightIndex += 1
    ) {
      const rightSource = right.at(rightIndex);
      if (rightSource === undefined) panic("A scanned source fragment exists.");
      if (!sameOwnFields(leftSource, rightSource)) continue;
      leftEnd = leftIndex;
      rightStart = rightIndex;
      sourcePair = true;
      break;
    }
  }
  if (leftEnd !== leftBlockerEnd - 1 || rightStart !== rightBlockerStart) {
    const blockers = [
      ...left.slice(leftEnd + 1, leftBlockerEnd),
      ...right.slice(rightBlockerStart, rightStart),
    ].flatMap((node) => (isTrackedWrapper(node) ? [node.info.id] : []));
    const piecesBeyond = leftEnd >= 0 && rightStart < right.length;
    const leftSource = itemBefore(left, leftBlockerEnd);
    const rightSource = right.at(rightBlockerStart);
    const blockersAreSourcePieces =
      leftSource !== undefined &&
      rightSource !== undefined &&
      isTrackedWrapper(leftSource) &&
      isTrackedWrapper(rightSource) &&
      sameStamp(leftSource, rightSource);
    const deferred = (
      node: InlineNode,
      facing: SourceOwnerSide,
      row: readonly InlineNode[],
    ): InlineNode => {
      if (!isTrackedWrapper(node) || node.resolutionJoins === undefined)
        panic(
          "Only a provenance-bearing pending insertion blocks this split seam.",
        );
      // Made at the edge of the piece beyond it, it is part of it: its content
      // takes the seam's join as deep as it is joined to the piece, so
      // accepting it joins the pieces as the split's rejection after accepting
      // it does.
      const joined =
        piecesBeyond && node === row.at(0) && node.resolutionJoins[facing] === 0
          ? Math.min(
              rowJoinDepth(row, facing === "before" ? "after" : "before"),
              depth,
            )
          : 0;
      const groups = [...(node.resolutionJoins.deferredRemove ?? [])];
      const handedSide =
        joined > 0 && !blockersAreSourcePieces ? { handedSide: facing } : {};
      if (
        !groups.some(
          (group) =>
            group.depth === depth &&
            group.handedSide === handedSide.handedSide &&
            group.blockers.length === blockers.length &&
            group.blockers.every((id, index) => id === blockers.at(index)),
        )
      )
        groups.push({ depth, blockers, ...handedSide });
      return withJoins(node, {
        ...(joined > 0 ? sideJoin(facing, joined) : {}),
        deferredRemove: groups,
      });
    };
    // Kept markers standing at the seam wait with the insertions beside them,
    // whose side is their cut's piece.
    // Markers beyond two pieces of one change stand outside that change's
    // split seam. Only markers between the pieces wait on their blockers.
    let keptFrom = leftEnd;
    while (
      !blockersAreSourcePieces &&
      keptFrom >= 0 &&
      standingInKeptCut(left.at(keptFrom))
    )
      keptFrom -= 1;
    let keptTo = rightStart;
    while (!blockersAreSourcePieces && standingInKeptCut(right.at(keptTo)))
      keptTo += 1;
    const known = new WeakMap<InlineNode, string>();
    const leftHolderNode =
      (leftEnd < leftBlockerEnd - 1 ? left[leftEnd + 1] : undefined) ??
      (rightStart > rightBlockerStart
        ? right.at(rightBlockerStart)
        : undefined);
    const leftHolder = keptCutHolders({
      after: changeAtEdge(leftHolderNode, "start"),
    });
    const rightHolderNode =
      (rightStart > rightBlockerStart ? right[rightStart - 1] : undefined) ??
      (leftEnd < leftBlockerEnd - 1
        ? itemBefore(left, leftBlockerEnd)
        : undefined);
    const rightHolder = keptCutHolders({
      before: changeAtEdge(rightHolderNode, "end"),
    });
    const unrelatedBlockers =
      leftSource !== undefined &&
      rightSource !== undefined &&
      !sameKeptContainer(
        recordAt(leftSource, "end"),
        recordAt(rightSource, "start"),
      );
    const heldAtSplit = ({
      node,
      holder,
      holders,
      facing,
    }: {
      node: InlineNode;
      holder: InlineNode | undefined;
      holders: KeptCutHolders;
      facing: SourceOwnerSide;
    }): InlineNode => {
      // Unalike blockers hold the split seam, but a later insertion's own
      // join cannot claim an earlier marker standing outside its record.
      const sourceKeptFrom = keptCutFrom(node);
      const waitsOutside =
        unrelatedBlockers &&
        holder !== undefined &&
        isTrackedWrapper(holder) &&
        isAddedRevision(holder) &&
        (holder.resolutionJoins?.[facing] ?? 0) > 0 &&
        sourceKeptFrom !== undefined &&
        (holder.info.date ?? "") > sourceKeptFrom;
      return withKeptCutHoldersRecorded(
        node,
        waitsOutside ? { ...holders, scope: "seam" } : holders,
        known,
      );
    };
    const leftRow = left.slice(leftEnd + 1, leftBlockerEnd).toReversed();
    const rightRow = right.slice(rightBlockerStart, rightStart);
    const atLeft = (node: InlineNode, index: number): InlineNode => {
      if (index > leftEnd && index < leftBlockerEnd)
        return deferred(node, "after", leftRow);
      return index > keptFrom && leftHolder !== undefined
        ? heldAtSplit({
            node,
            holder: leftHolderNode,
            holders: leftHolder,
            facing: "before",
          })
        : node;
    };
    const atRight = (node: InlineNode, index: number): InlineNode => {
      if (index >= rightBlockerStart && index < rightStart)
        return deferred(node, "before", rightRow);
      return index < keptTo && rightHolder !== undefined
        ? heldAtSplit({
            node,
            holder: rightHolderNode,
            holders: rightHolder,
            facing: "after",
          })
        : node;
    };
    return { left: left.map(atLeft), right: right.map(atRight) };
  }
  return { left, right };
};

/**
 * Whether the paragraph stands only for its pending insertions: rejecting
 * its added mark left it in place until its content is resolved.
 */
const standsForInsertions = (paragraph: Paragraph): boolean =>
  paragraph.content.some(
    (node) =>
      node.type === "insertion" &&
      node.resolutionJoins?.holdsParagraph !== undefined,
  );

/**
 * `content` with each insertion marked as what its paragraph stands for, if
 * it holds insertions and nothing else; `undefined` otherwise, as rejecting
 * them would not empty it.
 *
 * The marker is kept on the insertions, in their resolution joins, rather
 * than on the paragraph: accepting an insertion unwraps it and takes the
 * marker with it, where a paragraph field would outlive the words it stands
 * for, and the joins are saved with the record. An insertion with no joins
 * carries the marker in zero joins, recorded as such, and resolving it reads
 * it without them ({@link withoutResolvedHolderMarks}): zero joins merge no
 * alike neighbour where no joins do.
 */
const holdingParagraph = (
  content: readonly ParagraphContent[],
): ParagraphContent[] | undefined => {
  if (content.length === 0) return undefined;
  const held: ParagraphContent[] = [];
  for (const node of content) {
    if (node.type !== "insertion") return undefined;
    held.push(
      node.resolutionJoins?.holdsParagraph !== undefined
        ? node
        : {
            ...node,
            resolutionJoins:
              node.resolutionJoins === undefined
                ? {
                    before: 0,
                    after: 0,
                    remove: 0,
                    holdsParagraph: HELD_PARAGRAPH_JOINS.NONE,
                  }
                : {
                    ...node.resolutionJoins,
                    holdsParagraph: HELD_PARAGRAPH_JOINS.OWN,
                  },
          },
    );
  }
  return held;
};

/**
 * `content` with the insertions `ids` selects as resolving them reads them:
 * without the marker of what their paragraph stands for, and without the
 * zero joins that only carried it, so each resolves as it did unmarked.
 */
const withoutResolvedHolderMarks = (
  content: readonly ParagraphContent[],
  ids: ReadonlySet<number>,
): readonly ParagraphContent[] => {
  if (
    !content.some(
      (node) =>
        node.type === "insertion" &&
        node.resolutionJoins?.holdsParagraph !== undefined &&
        ids.has(node.info.id),
    )
  )
    return content;
  return content.map((node) => {
    if (
      node.type !== "insertion" ||
      node.resolutionJoins?.holdsParagraph === undefined ||
      !ids.has(node.info.id)
    )
      return node;
    const {
      holdsParagraph,
      handedFrom: _handedFrom,
      ...joins
    } = node.resolutionJoins;
    if (
      holdsParagraph === HELD_PARAGRAPH_JOINS.NONE &&
      structurallyEqual(joins, { before: 0, after: 0, remove: 0 })
    ) {
      const { resolutionJoins: _marker, ...unmarked } = node;
      return unmarked;
    }
    return { ...node, resolutionJoins: joins };
  });
};

/**
 * The bare empty paragraph right after the block content control that the
 * paragraph at `location` ends, with the list holding it: resolving away
 * that paragraph's mark joins it with this one, which has nothing to bring
 * into the control and goes. `undefined` where the paragraph ends no
 * control, or what follows the control holds anything.
 */
const emptyParagraphAfterControl = (
  body: DocumentBody,
  location: Pick<ParagraphLocation, "list" | "index">,
):
  | { blocks: readonly BlockContent[]; index: number; follower: Paragraph }
  | undefined => {
  const after = paragraphAfterControl(body, location);
  return after?.follower.content.length === 0 ? after : undefined;
};

/**
 * The bare paragraph, with no review of its own, right after the block
 * content control that the paragraph at `location` ends, with the list
 * holding it. `undefined` where the paragraph ends no control, or another
 * block follows the control.
 */
const paragraphAfterControl = (
  body: DocumentBody,
  { list, index }: Pick<ParagraphLocation, "list" | "index">,
):
  | { blocks: readonly BlockContent[]; index: number; follower: Paragraph }
  | undefined => {
  let steps = list;
  let position = index;
  for (;;) {
    if (position !== blockListAt(body.content, steps).length - 1)
      return undefined;
    const last = steps.at(-1);
    if (last?.kind !== "blockSdt") return undefined;
    steps = steps.slice(0, -1);
    position = last.block;
    const blocks = blockListAt(body.content, steps);
    const follower = blocks[position + 1];
    if (follower === undefined) continue;
    return follower.type === "paragraph" &&
      follower.pPrMark === undefined &&
      follower.sectionProperties === undefined &&
      follower.markPropertyChange === undefined &&
      (follower.propertyChanges?.length ?? 0) === 0
      ? { blocks, index: position + 1, follower }
      : undefined;
  }
};

/**
 * The paragraph a resolved mark's join left its content in: the paragraph
 * itself where it stands (a join keeping the first), else the one its
 * content ran into.
 */
const joinSurvivor = (
  edit: DocumentEdit,
  paraId: string,
  effects: readonly ResolutionReceiverEffect[],
): string | undefined => {
  const removed = new Set(edit.touched.removed.map(idKey));
  const candidates = [
    paraId,
    ...effects.flatMap(({ type, receiver }) =>
      type === "paragraph-join" ||
      type === "table-run-in" ||
      type === "block-run-in"
        ? [receiver.paraId ?? ""]
        : [],
    ),
  ];
  return candidates.find((id) => id !== "" && !removed.has(idKey(id)));
};

/** `edit` reporting every paragraph it removed as joined into `survivor`. */
const withAbsorptions = (
  edit: DocumentEdit,
  survivor: string | undefined,
): DocumentEdit =>
  survivor === undefined || edit.touched.removed.length === 0
    ? edit
    : {
        ...edit,
        touched: {
          ...edit.touched,
          absorbed: [
            ...(edit.touched.absorbed ?? []),
            ...edit.touched.removed
              .filter((id) => idKey(id) !== idKey(survivor))
              .map((absorbed) => ({ absorbed, survivor })),
          ],
        },
      };

/**
 * `blocks` without the paragraph at `index`, whose mark this resolution takes
 * and which has no content to keep it, as {@link planParagraphBoundaryRemoval}
 * removes it. Where the paragraph before it is one whose mark this resolution
 * also takes, that one takes all it holds, not only the markers a paragraph
 * that goes leaves: resolving the marks one at a time from the first joins
 * that paragraph into this one first, which keeps it all, empty inline
 * containers too. Where nothing around those joined paragraphs can take what
 * they leave, this one stays, as it would once they had joined it: its
 * identity and properties are the ones the joins keep. Holding nothing,
 * before a table or block they run into (`runsIn`), it goes: they then stand
 * before that block as they did with it never added, and run in. Holding
 * content of its own, it stays as above.
 */
const removalBesideJoin = ({
  blocks,
  index,
  joinsBefore,
  runsIn,
}: {
  blocks: readonly BlockContent[];
  index: number;
  joinsBefore: ReadonlySet<string>;
  runsIn: boolean;
}): ReturnType<typeof planParagraphBoundaryRemoval> => {
  const paragraph = blocks[index];
  const previous = blocks[index - 1];
  const joins = (block: BlockContent | undefined): block is Paragraph =>
    block?.type === "paragraph" && joinsBefore.has(idKey(block.paraId ?? ""));
  if (paragraph?.type !== "paragraph" || !joins(previous))
    return planParagraphBoundaryRemoval({ blocks, index });
  let start = index - 1;
  while (joins(blocks[start - 1])) start -= 1;
  const chained: Paragraph = {
    ...paragraph,
    content: blocks
      .slice(start, index + 1)
      .flatMap((block) => (block.type === "paragraph" ? block.content : [])),
  };
  if (
    !(runsIn && paragraph.content.length === 0) &&
    planParagraphBoundaryRemoval({
      blocks: [...blocks.slice(0, start), chained, ...blocks.slice(index + 1)],
      index: start,
    }).type === "blocked"
  )
    return { type: "blocked" };
  if (paragraph.content.length === 0)
    return planParagraphBoundaryRemoval({ blocks, index });
  const host: Paragraph = {
    ...previous,
    content: joinParagraphSeam(previous.content, paragraph.content),
  };
  return {
    type: "removed",
    blocks: [...blocks.slice(0, index - 1), host, ...blocks.slice(index + 1)],
    effects: [{ type: "retained-range-boundaries", receiver: previous }],
  };
};

const paragraphMarkPlan = (
  ops: DocumentOp[],
  receiverEffects: ResolutionReceiverEffect[] = [],
  endsControl?: string,
) =>
  Result.ok<ParagraphMarkPlan>({
    ops,
    receiverEffects,
    ...(endsControl === undefined ? {} : { endsControl }),
  });

/**
 * Whether the cut a rejected added mark records, `depth` containers deep, goes
 * on at the pending mark `onto`: one a later split left beside an empty
 * paragraph, which holds neither piece of the cut. So does one made with the
 * cut (blocks inserted inside a record add a mark each), where every change
 * `piece`, the record cut, holds at the cut is older than both.
 */
const cutGoesOn = ({
  piece,
  mark,
  depth,
  onto,
}: {
  piece: InlineNode | undefined;
  mark: ParagraphMarkChange | undefined;
  depth: number | undefined;
  onto: ParagraphMarkChange;
}): boolean => {
  const madeAt = mark === undefined ? undefined : splitDateOf(mark);
  const laterAt = splitDateOf(onto);
  return (
    madeAt !== undefined &&
    laterAt !== undefined &&
    (laterAt > madeAt ||
      (laterAt === madeAt &&
        piece !== undefined &&
        edgeChain(piece, "end").every(
          (record) =>
            !isTrackedWrapper(record) || (record.info.date ?? "") < madeAt,
        ))) &&
    depth !== undefined &&
    depth > (onto.resolutionJoin ?? 0)
  );
};

/**
 * Whether the paragraph at `index` opens a section: the block before it ends
 * one. Paragraphs right before it whose marks this resolution also takes
 * (`joinsBefore`) join it first, so the block before them is the one that
 * decides.
 */
const opensSection = (
  blocks: readonly BlockContent[],
  index: number,
  joinsBefore: ReadonlySet<string>,
): boolean => {
  const before = blocks.findLast(
    (block, at) =>
      at < index &&
      !isBlockBoundary(block) &&
      !(
        block.type === "paragraph" &&
        block.sectionProperties === undefined &&
        joinsBefore.has(idKey(block.paraId ?? ""))
      ),
  );
  return before?.type === "paragraph" && before.sectionProperties !== undefined;
};

/**
 * An added paragraph that opens a section before trailing range boundaries
 * can disappear on rejection. The original section break and the trailing
 * boundaries keep the same placement.
 */
const opensSectionBeforeTrailingBoundaries = (
  blocks: readonly BlockContent[],
  index: number,
  joinsBefore: ReadonlySet<string> = new Set(),
): boolean => {
  const follower = blockFollower(blocks, index);
  if (follower.block !== undefined || follower.standing.length === 0)
    return false;
  return opensSection(blocks, index, joinsBefore);
};

/**
 * How many kept markers the resolution leaves at the end of a paragraph from
 * its last record, `last`, which stood against the paragraph's added mark
 * that split a record ({@link splitsRecord}): their piece before them is
 * gone, and the record's piece across the mark is theirs. Either `last` is a
 * rejected insertion made inside that record, its join closed before it, or
 * a piece of the record itself that the resolution empties, leaving them.
 * Each kept marker counted was kept from the change `from` names, or from
 * any change (`undefined`).
 */
const keptAgainstMark = (
  last: InlineNode,
  resolution: Resolution,
): { count: number; from?: string } => {
  if (isTrackedWrapper(last)) {
    const joins = last.resolutionJoins;
    return isAddedRevision(last) &&
      resolution.decision === REVISION_DECISIONS.REJECT &&
      resolution.ids.has(last.info.id) &&
      joins !== undefined &&
      joins.remove > 0 &&
      joins.after === 0 &&
      joins.plainSides?.includes("before") === true &&
      !joins.plainSides.includes("after")
      ? { count: Number.POSITIVE_INFINITY, from: last.info.date ?? "" }
      : { count: 0 };
  }
  const children = childNodes(last) ?? [];
  const goes = (child: InlineNode): boolean =>
    isTrackedWrapper(child) &&
    resolution.ids.has(child.info.id) &&
    removesContent(child, resolution.decision);
  return children.some(goes) &&
    children.every((child) => standsInKeptCut(child) || goes(child))
    ? { count: Number.POSITIVE_INFINITY }
    : { count: 0 };
};

/**
 * `nodes`, a paragraph's resolved content, with the kept markers its
 * `source` content leaves at its end against the paragraph's added mark (see
 * {@link keptAgainstMark}) naming that mark as the holder of their cut's
 * piece after them. Markers standing after the source's last record stay
 * unnamed. The named ones go into that piece once the mark is rejected (see
 * {@link withMarkHeldKeptInside}), as rejecting the mark first leaves them
 * beside it.
 */
const withKeptNamedForMark = ({
  source,
  nodes,
  mark,
  resolution,
}: {
  source: readonly InlineNode[];
  nodes: readonly InlineNode[];
  mark: ParagraphMarkChange | undefined;
  resolution: Resolution;
}): readonly InlineNode[] => {
  if (!splitsRecord(mark)) return nodes;
  let lastAt = source.length - 1;
  while (lastAt >= 0 && isStandingBoundary(source[lastAt])) lastAt -= 1;
  const last = source[lastAt];
  if (last === undefined) return nodes;
  const { count, from } = keptAgainstMark(last, resolution);
  const end = nodes.length - (source.length - 1 - lastAt);
  let start = end;
  for (let node = nodes[start - 1]; ; node = nodes[start - 1]) {
    if (
      end - start >= count ||
      node === undefined ||
      !standsInKeptCut(node) ||
      keptCutPiece(node) !== undefined ||
      (from !== undefined && keptCutFrom(node) !== from)
    )
      break;
    start -= 1;
  }
  if (start === end) return nodes;
  return [
    ...nodes.slice(0, start),
    ...nodes
      .slice(start, end)
      .map((node) =>
        withKeptCutHoldersRecorded(
          node,
          { after: mark.info.id },
          resolution.relocated.nodes,
        ),
      ),
    ...nodes.slice(end),
  ];
};

/**
 * `left`, a paragraph's content, and `right`, the next paragraph's, with the
 * kept markers at the end of `left` naming the rejected added mark
 * (`markId`) as the holder of their piece moved into the start of `right`'s
 * first record, `depth` deep (see {@link withKeptNamedForMark}). Both lists
 * as they are when no such marker stands there or that record holds none.
 */
const withMarkHeldKeptInside = ({
  left,
  right,
  markId,
  depth,
}: {
  left: readonly InlineNode[];
  right: readonly InlineNode[];
  markId: number;
  depth: number;
}): { left: readonly InlineNode[]; right: readonly InlineNode[] } => {
  let start = left.length;
  for (let node = left[start - 1]; ; node = left[start - 1]) {
    if (
      node === undefined ||
      !standsInKeptCut(node) ||
      !keptCutHeldBy(node, { side: "after", id: markId })
    )
      break;
    start -= 1;
  }
  const receiver = right.at(0);
  if (start === left.length || receiver === undefined || depth <= 0)
    return { left, right };
  const known = new WeakMap<InlineNode, string>();
  const placed = withBoundariesAtEdge(
    receiver,
    left.slice(start).map((node) => withKeptCutPieceConsumed(node, known)),
    depth,
    "start",
  );
  if (placed === undefined) return { left, right };
  return { left: left.slice(0, start), right: [placed, ...right.slice(1)] };
};

/**
 * What stays of `piece`, the cut's piece a rejected split leaves once an
 * acceptance emptied the other piece away (`emptiedCutPiece`): empty, it
 * goes too; holding only pending insertions, they are marked as all an
 * acceptance left in it, so rejecting them removes it, as when the split
 * is rejected before that acceptance.
 */
const keptOfEmptiedPiece = (piece: InlineNode | undefined): InlineNode[] => {
  if (piece === undefined) return [];
  const children = childNodes(piece);
  if (isTrackedWrapper(piece) || children === undefined) return [piece];
  if (children.length === 0) return [];
  const pending = (child: InlineNode): child is TrackedWrapper =>
    isAddedRevision(child) && child.resolutionJoins !== undefined;
  if (!children.every(pending)) return [piece];
  return [
    rebuildNode(
      piece,
      children.map((child) =>
        pending(child) && child.resolutionJoins?.emptiedHolder !== true
          ? withJoins(child, {
              emptiedHolder: true as const,
            })
          : child,
      ),
    ),
  ];
};

/**
 * Whether resolving empties away the container at the `edge` of `nodes`:
 * every record it holds is a change the resolution removes, or a tracked
 * change or container it empties away in turn, and, as in
 * {@link resolveList}, an acceptance empties it, or a rejection of
 * insertions an acceptance left as all it held. A content control a
 * deletion of exactly its text emptied stays.
 */
const emptiesEdgeContainer = ({
  nodes,
  edge,
  resolution,
}: AcceptedClosedBoundaryOptions): boolean => {
  const goes = (node: InlineNode): boolean => {
    if (
      isTrackedWrapper(node) &&
      resolution.ids.has(node.info.id) &&
      removesContent(node, resolution.decision)
    )
      return true;
    const children = childNodes(node);
    if (
      children === undefined ||
      children.length === 0 ||
      !children.every(goes)
    )
      return false;
    const keepsEmptiedControl =
      node.type === "inlineSdt" &&
      children.some(
        (child) =>
          isTrackedWrapper(child) &&
          child.resolutionJoins?.holdsControlText === true,
      );
    return (
      isTrackedWrapper(node) ||
      (resolution.decision === REVISION_DECISIONS.ACCEPT &&
        !keepsEmptiedControl) ||
      children.some(
        (child) =>
          isAddedRevision(child) &&
          child.resolutionJoins?.emptiedHolder === true,
      )
    );
  };
  const node = edge === "first" ? nodes.at(0) : nodes.at(-1);
  return node !== undefined && !isTrackedWrapper(node) && goes(node);
};

const joinOps = (
  document: Document,
  {
    op,
    story,
    paraId,
    revisionId,
    added,
    depth: plannedDepth,
    holders,
    pendingReceiverTableIds,
    emptiedPiece,
  }: JoinPlan,
  ends: EmptiedEndsById,
  /** Table receivers a later paragraph of this resolution already ran into. */
  ranInto: ReadonlySet<string> = new Set(),
  /** Paragraphs whose marks this resolution resolves after this one's. */
  joinsBefore: ReadonlySet<string> = new Set(),
  /** Ids the joins retire, each with the id of the piece it merged into. */
  rejoined: Map<number, number> = new Map(),
  /**
   * Paragraphs a rejected added mark of this resolution left empty, standing
   * only for what joins them.
   */
  vacated: ReadonlySet<string> = new Set(),
): Result<ParagraphMarkPlan, DocumentOpRefusal> => {
  const body = storyBody(document, story);
  const location = findStoryParagraph(body, paraId);
  if (location === undefined) {
    return Result.err(
      refusal(
        op,
        DOCUMENT_OP_REFUSAL_REASONS.BLOCK_NOT_FOUND,
        `No paragraph is ${paraId}.`,
      ),
    );
  }
  const { paragraph } = location;
  // A mark planned with no cut holds one where an earlier join of this
  // resolution let its cut go on here.
  const depth = plannedDepth ?? paragraph.pPrMark?.resolutionJoin;
  const blocks = blockListAt(body.content, location.list);
  // The paragraphs right before this one whose marks this resolution also
  // takes join it first, resolving the marks one at a time from the first:
  // what stands before this one is what stands before them.
  let previousIndex = location.index - 1;
  for (
    let before = blocks[previousIndex];
    before?.type === "paragraph" && joinsBefore.has(idKey(before.paraId ?? ""));
    before = blocks[previousIndex]
  )
    previousIndex -= 1;
  const previous = blocks[previousIndex];
  // Range boundaries the block list holds between this paragraph and the
  // next block stand at its boundary. A following paragraph or opaque
  // block receives them where the earlier words meet the later content;
  // after a section-ending mark, that is where the resolved section ends.
  const {
    index: followerIndex,
    block: follower,
    standing,
  } = blockFollower(blocks, location.index);
  // A rejected added paragraph opening a section leaves its range markers
  // at the section edge. The standing markers after it keep their order and
  // the next paragraph keeps its own contents.
  if (
    added &&
    standing.length > 0 &&
    follower?.type === "paragraph" &&
    paragraph.content.every(isBoundary) &&
    paragraph.content.every(({ keptCut }) => keptCut?.holders === undefined) &&
    paragraph.pPrMark?.survivor !== "first" &&
    opensSection(blocks, location.index, joinsBefore)
  )
    return paragraphMarkPlan(
      [
        {
          type: DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS,
          story,
          blockId: follower.paraId ?? paraId,
          expected: blocks,
          blocks: blocks.toSpliced(
            location.index,
            1,
            ...paragraph.content.map(({ keptCut: _cut, ...marker }) => marker),
          ),
        },
      ],
      [{ type: "paragraph-join", receiver: follower }],
    );
  const standingBeforeBlock = isOpaqueFollower(follower) ? standing : [];
  const next =
    standing.length > 0 && follower?.type === "paragraph"
      ? { ...follower, content: [...standing, ...follower.content] }
      : follower;
  if (next?.type === "paragraph") {
    const outcome = paragraphMarkOutcome({
      follows: "paragraph",
      holdsContent: paragraphHoldsContent(paragraph),
      markWasAdded: added,
      containerStillEndsWithParagraph: true,
      followingTableCanReceiveRunIn: false,
    });
    if (outcome.kind !== "join")
      return panic("A following paragraph always receives a join.");
    // The mark that goes takes the paragraph's properties with it: the next
    // paragraph is left, whole, with the first's content before its own.
    const firstEnds = ends.get(idKey(paraId)) ?? NO_EMPTIED_ENDS;
    const nextId = idKey(next.paraId ?? "");
    const nextEnds = ends.get(nextId) ?? NO_EMPTIED_ENDS;
    // Joining a paragraph that stands only for its pending insertions, this
    // one's insertions stand for it too, as when its mark is rejected first:
    // rejecting them all then removes the paragraph.
    const held =
      (added && holders.has(nextId)
        ? holdingParagraph(paragraph.content)
        : undefined) ?? paragraph.content;
    // Markers naming this added mark as holding their piece go into the
    // record it split, across the mark, as it goes.
    const { left: incoming, right: receiving } =
      added && depth !== undefined
        ? withMarkHeldKeptInside({
            left: held,
            right: next.content,
            markId: revisionId,
            depth,
          })
        : { left: held, right: next.content };
    const emptied = new Set<InlineNode>();
    const marked: [readonly InlineNode[], "first" | "last", boolean][] = [
      [incoming, "first", firstEnds.first],
      [incoming, "last", firstEnds.last],
      [receiving, "first", nextEnds.first],
      [receiving, "last", nextEnds.last],
    ];
    for (const [content, edge, isEmptied] of marked) {
      const record = edgeRecord(content, edge);
      if (isEmptied && record !== undefined) emptied.add(record);
    }
    let merged: InlineNode[];
    if (depth === undefined) {
      merged = added
        ? joinedAcrossAddedBreak(incoming, receiving, emptied)
        : joinParagraphSeam(paragraph.content, next.content);
    } else {
      // A piece an acceptance emptied away while the break was pending joins
      // nothing: the cut's other piece is all it keeps. The record facing that
      // piece is one of its own, so what stands between them stays there.
      const gone = emptiedPiece;
      const seam = deferSplitSeam(
        depth > 0 && gone === undefined
          ? {
              ...withSeamBoundariesInside({
                left: incoming,
                right: receiving,
                depth,
              }),
              depth,
            }
          : { left: incoming, right: receiving, depth },
      );
      const left = seam.left.at(-1);
      const right = seam.right.at(0);
      if (depth > 0 && gone === "before") {
        merged = [
          ...seam.left,
          ...keptOfEmptiedPiece(right),
          ...seam.right.slice(1),
        ];
      } else if (depth > 0 && gone === "after") {
        merged = [
          ...seam.left.slice(0, -1),
          ...keptOfEmptiedPiece(left),
          ...seam.right,
        ];
      } else if (depth > 0 && left !== undefined && right !== undefined) {
        const folded = foldAtCut({ left, right, depth, emptied });
        const met =
          folded.length === 1
            ? folded
            : (mergeLists([left], [right], depth, { mode: "asFarAsAlike" }) ??
              panic("An as-far-as-alike merge always returns its records."));
        merged = [...seam.left.slice(0, -1), ...met, ...seam.right.slice(1)];
      } else {
        merged = [...seam.left, ...seam.right];
      }
    }
    const lastBefore = paragraph.content.at(-1);
    const firstAfter = next.content.at(0);
    if (lastBefore !== undefined && firstAfter !== undefined)
      for (const [id, into] of rejoinedPieceIds({
        left: lastBefore,
        right: firstAfter,
        merged,
      }))
        rejoined.set(id, into);
    const keepsFirst = paragraph.pPrMark?.survivor === "first";
    // Joining a paragraph a rejected added mark left empty, a paragraph with
    // content of its own keeps its properties, as when that one goes first:
    // it is what stands where the two did, under the identity a join keeps.
    // A split's own mark gives its piece back to the paragraph it was split
    // from instead, whose properties are the ones that stand.
    const intoVacated =
      added &&
      depth === undefined &&
      vacated.has(nextId) &&
      next.content.every(isKeptBoundaryCarrier) &&
      next.pPrMark === undefined &&
      next.sectionProperties === undefined &&
      paragraph.content.length > 0 &&
      holdingParagraph(paragraph.content) === undefined;
    // A record left as it was keeps its identity through the merge; an emptied
    // one folded into its neighbour is rebuilt, and is no longer empty. The
    // joined paragraph is found again under the id it keeps.
    ends.set(
      keepsFirst ? idKey(paraId) : nextId,
      emptiedEndsOf(merged, emptied),
    );
    // A deferred seam naming a piece the join merged away names the piece
    // it merged into, as after an inline seam join.
    const mergedContent = asParagraphContent(
      withRejoinedBlockers({ nodes: merged, retired: rejoined }),
    );
    // The joined paragraph ends with the staying mark and its section break;
    // the one the resolved mark ended goes with it.
    let survivor: Paragraph;
    if (keepsFirst)
      survivor = joinedKeepingFirst(paragraph, next, mergedContent);
    else if (intoVacated) {
      const {
        pPrMark: _resolved,
        paraId: _paraId,
        textId: _textId,
        ...first
      } = paragraph;
      survivor = {
        ...first,
        content: mergedContent,
        ...(next.paraId === undefined ? {} : { paraId: next.paraId }),
        ...(next.textId === undefined ? {} : { textId: next.textId }),
      };
    }
    // An unchanged follower keeps its identity.
    else if (structurallyEqual(mergedContent, next.content)) survivor = next;
    else survivor = { ...next, content: mergedContent };
    if (!added && paragraph.pPrMark?.handsOverProperties === true) {
      // This handover had to wait for acceptance because the destination
      // already had a property change owned by an older pending join. If
      // that join is still pending, its mark now carries the handover.
      const review = reviewFieldsOf(survivor);
      const formatting = withMarkFormatting(
        getParagraphPropertySnapshot(paragraph),
        survivor.formatting,
      );
      if (formatting === undefined) delete review.formatting;
      else review.formatting = formatting;
      if (review.pPrMark?.kind === "del")
        review.pPrMark = { ...review.pPrMark, handsOverProperties: true };
      survivor = withReviewFields(survivor, review);
      registerStatedParagraphFormatting(survivor);
    }
    // A paragraph split off in the cut later holding no pieces of its own
    // (empty or holding only retained range boundaries) lets the cut go on
    // past it, and rejecting its own mark joins them.
    if (
      added &&
      follower?.type === "paragraph" &&
      follower.content.every(isKeptBoundaryCarrier) &&
      survivor.pPrMark !== undefined &&
      cutGoesOn({
        piece: incoming.at(-1),
        mark: paragraph.pPrMark,
        depth,
        onto: survivor.pPrMark,
      })
    )
      survivor = {
        ...survivor,
        pPrMark: { ...survivor.pPrMark, resolutionJoin: depth },
      };
    const receiver =
      standing.length > 0 && follower?.type === "paragraph" ? follower : next;
    const receiverEffects: ResolutionReceiverEffect[] = [
      { type: "paragraph-join", receiver },
    ];
    if (standing.length > 0) {
      // A section-ending mark goes with the break it carries: its section
      // and the one after it become one under the later section's
      // properties. The break is removed first, explicitly, so the join and
      // both inverses keep every other section as it stands. Outside the
      // main body's own list the paragraph is replaced without it.
      const breakRemoval = sectionBreakTakenFirst(story, location);
      return paragraphMarkPlan(
        [
          ...breakRemoval.ops,
          {
            type: DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS,
            story,
            // The joined paragraph stays in the list to anchor the inverse.
            blockId: survivor.paraId ?? paraId,
            expected: blocks.map((block, index) =>
              index === location.index ? breakRemoval.paragraph : block,
            ),
            blocks: [
              ...blocks.slice(0, location.index),
              survivor,
              ...blocks.slice(followerIndex + 1),
            ],
          },
        ],
        receiverEffects,
      );
    }
    return paragraphMarkPlan(
      [
        {
          type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
          story,
          expected: [paragraph, next],
          blocks: [survivor],
          ...(paragraph.sectionProperties === undefined
            ? {}
            : { sectionBoundaries: SECTION_BOUNDARY_POLICIES.REPLACE }),
        },
      ],
      receiverEffects,
    );
  }
  // No paragraph to join: a table or another block follows, or the
  // paragraph ends its container.
  const followsBlock = isOpaqueFollower(next);
  const containerFinal = endsItsContainer(body, location);
  const endsBeforeBoundaries =
    added &&
    next === undefined &&
    standing.length > 0 &&
    opensSectionBeforeTrailingBoundaries(blocks, location.index, joinsBefore);
  const tableBoundary =
    next?.type === "table"
      ? paragraphTableRunInBoundary(paragraph, next)
      : undefined;
  // Table review runs first. A surviving table cannot gain a receiver just
  // because that phase resolves its authored first row or cell. A different
  // table reached past a wholly removed table offers its own receiver.
  const stillPendingReceiver =
    pendingReceiverTableIds !== undefined &&
    next?.type === "table" &&
    storyParagraphs({ content: [next] }).some(
      ({ paragraph: { paraId: receiverId } }) =>
        receiverId !== undefined &&
        pendingReceiverTableIds.has(idKey(receiverId)),
    );
  const tableTarget =
    tableBoundary?.type === "receiver" && !stillPendingReceiver
      ? tableBoundary.target
      : undefined;
  const blockTarget =
    next !== undefined && followsBlock
      ? paragraphBlockRunInTarget(paragraph, next)
      : undefined;
  const runInReceiver = tableTarget?.receiver ?? blockTarget?.receiver;
  const remains = paragraphRemains(paragraph.content);
  let follows: "table" | "block" | "nothing" = "nothing";
  if (next?.type === "table") follows = "table";
  else if (followsBlock) follows = "block";
  // Ending a block content control's content short of its container's end,
  // the paragraph has no mark to join: what stays decides, as before a block.
  const endsControl =
    follows === "nothing" &&
    !containerFinal &&
    location.list.at(-1)?.kind === "blockSdt";
  // Before a block or trailing boundaries, content arriving through other
  // rejected marks counts too. Joining from the first would already have
  // moved it into this paragraph before deciding whether it can disappear.
  const joining: Paragraph[] = [];
  let joinStart = location.index;
  for (
    let index = location.index - 1;
    follows === "block" || endsControl || endsBeforeBoundaries;
    index -= 1
  ) {
    const before = blocks[index];
    // Range boundaries between two paragraphs keep them adjacent.
    if (before !== undefined && isBlockBoundary(before)) continue;
    if (
      before?.type !== "paragraph" ||
      !joinsBefore.has(idKey(before.paraId ?? ""))
    )
      break;
    joining.unshift(before);
    joinStart = index;
  }
  const standsAfterBlock = blocks
    .slice(0, joinStart)
    .some((block) => !isBlockBoundary(block));
  const chained: Paragraph =
    joining.length === 0
      ? paragraph
      : {
          ...paragraph,
          content: [...joining, paragraph].flatMap(({ content }) => content),
        };
  // A rejected added mark before a block takes its emptied paragraph where a
  // paragraph stays to anchor the removal: one this resolution joins into it
  // goes with it. The block after it stays, so the container ends as it did
  // before the insertion, whether in a paragraph or in a block such as an
  // altChunk ending the story.
  const goesBeforeBlock =
    follows === "block" &&
    added &&
    blocks.some(
      (block) =>
        block.type === "paragraph" &&
        block !== paragraph &&
        !joining.includes(block),
    );
  const outcome = paragraphMarkOutcome({
    follows,
    holdsContent: paragraphHoldsContent(chained),
    markWasAdded: added,
    containerStillEndsWithParagraph:
      follows !== "nothing"
        ? // Before a table, a control ending the container ends it with
          // its own final paragraph: this resolution leaves that end as it was.
          (follows === "table" && blockListEndsInParagraph(blocks)) ||
          goesBeforeBlock ||
          lastBlockPastBoundaries(blocks)?.type === "paragraph"
        : // Removing the final paragraph leaves the block before it last: in
          // a cell, that paragraph's mark becomes the cell's terminator.
          (containerFinal &&
            itemBefore(blocks, location.index)?.type === "paragraph") ||
          endsBeforeBoundaries ||
          // Ending a control, with the paragraphs joining it: removing them
          // leaves the control ending in whatever stands before them and the
          // container's end where it was, so a rejected added mark takes its
          // emptied paragraph whatever stands before it.
          (endsControl && standsAfterBlock),
    followingTableCanReceiveRunIn: tableTarget !== undefined,
    followingTableReceiverPending: stillPendingReceiver,
    holdsContentOnceAccepted: paragraphHoldsContentOnceAccepted(chained),
    followingBlockCanReceiveRunIn: blockTarget !== undefined,
    needsFollowingCommentHost:
      next?.type === "table" &&
      previous?.type !== "paragraph" &&
      remains.length > 0,
    tableRemovalIsTrackable:
      next?.type !== "table" ||
      (tableBoundary !== undefined &&
        (markBeforeTableResolves({ blocks, boundary: tableBoundary }) ||
          // A story another producer ended with a table or another block
          // already: resolving this mark leaves its end as it was, only the
          // run-in crosses. A block stays before it, past the paragraphs this
          // resolution joins into it first.
          (!location.list.some((step) => step.kind === "tableCell") &&
            previous !== undefined &&
            lastBlockPastBoundaries(blocks)?.type !== "paragraph" &&
            tableBoundary.type === "receiver"))),
    emptyInsertedTableBoundary:
      tableBoundary?.type === "blocked" && tableBoundary.reason === "review"
        ? "pendingReview"
        : "unavailable",
    precededByBlock: previous !== undefined,
  });
  if (outcome.kind === "refuse") {
    return Result.err(
      new DocumentOpRefusal({
        opType: op.type,
        reason: outcome.reason,
        message: `Resolving the mark of ${paraId} would leave its container without a final paragraph.`,
        blockedParagraphMarkRevisionId: revisionId,
      }),
    );
  }
  // The paragraph after this one ran into the table or block in this
  // resolution, so this one follows it in: resolving the marks one at a time
  // from the first joins this paragraph to that one before it runs in.
  // Removing it as a paragraph with no content of its own would drop what it
  // holds.
  const continuesRunIn =
    outcome.kind === "remove" &&
    runInReceiver !== undefined &&
    paragraph.content.length > 0 &&
    ranInto.has(idKey(runInReceiver.paraId ?? ""));
  const tableOutcome = continuesRunIn ? "run-in" : outcome.kind;
  if (
    (tableOutcome === "remove" || tableOutcome === "run-in") &&
    blocks.length > 1 &&
    (next?.type === "table" || followsBlock)
  ) {
    const directAnchor = blocks.find(
      (block, index): block is Paragraph =>
        index !== location.index &&
        block.type === "paragraph" &&
        block.paraId !== undefined,
    );
    let anchor =
      directAnchor === undefined
        ? undefined
        : ownBlockListAnchor({ ...location, paragraph: directAnchor });
    if (anchor === undefined && next?.type === "table")
      anchor = survivingBlockListAnchor(
        {
          ...body,
          content: updateBlockList(body.content, location.list, (items) =>
            items.filter((_, index) => index !== location.index),
          ),
        },
        location.list,
      );
    if (anchor === undefined) {
      return Result.err(
        new DocumentOpRefusal({
          opType: op.type,
          reason: DOCUMENT_OP_REFUSAL_REASONS.UNTRACKABLE,
          message: `Resolving the mark of ${paraId} leaves no structural inverse anchor.`,
          blockedParagraphMarkRevisionId: revisionId,
        }),
      );
    }
    const expandSnapshot = (items: readonly BlockContent[]) =>
      sameBlockList(anchor.list, location.list)
        ? items
        : blockListAt(
            updateBlockList(body.content, location.list, () => [...items]),
            anchor.list,
          );
    const replaceStructuralBlocks = ({
      expected,
      blocks: replacement,
    }: Pick<
      SetContainerBlocksOp,
      "expected" | "blocks"
    >): SetContainerBlocksOp => ({
      type: DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS,
      story,
      blockId: anchor.blockId,
      ...(anchor.ancestorDepth === undefined
        ? {}
        : { ancestorDepth: anchor.ancestorDepth }),
      expected: expandSnapshot(expected),
      blocks: expandSnapshot(replacement),
    });
    const tableGapBoundaries =
      outcome.kind === "run-in" &&
      added &&
      next?.type === "table" &&
      standing.length > 0 &&
      paragraph.pPrMark?.survivor !== "first" &&
      paragraph.content.every(isBoundary) &&
      paragraph.content.every(
        (node) =>
          node.type !== "commentRangeStart" &&
          node.type !== "commentRangeEnd" &&
          node.keptCut?.holders === undefined,
      )
        ? paragraph.content.map(({ keptCut: _cut, ...marker }) => marker)
        : [];
    if (tableOutcome === "remove" || tableGapBoundaries.length > 0) {
      // Standalone bookmarks and move boundaries can keep their position
      // in the existing gap, just as when the empty paragraph is rejected.
      const removal =
        tableGapBoundaries.length > 0
          ? {
              type: "removed" as const,
              blocks: blocks.toSpliced(
                location.index,
                1,
                ...tableGapBoundaries,
              ),
              effects: [],
            }
          : removalBesideJoin({
              blocks,
              index: location.index,
              joinsBefore,
              runsIn: runInReceiver !== undefined,
            });
      if (removal.type === "removed") {
        // The mark goes with the break it carries: its section and the one
        // after it become one under the later section's properties. The
        // break is removed first, explicitly, so the structural removal and
        // both inverses keep every other section as it stands.
        const breakRemoval = sectionEndpointRemoval({ story, location });
        return paragraphMarkPlan(
          [
            ...breakRemoval.ops,
            replaceStructuralBlocks({
              expected: blocks.map((block, index) =>
                index === location.index ? breakRemoval.paragraph : block,
              ),
              blocks: removal.blocks,
            }),
          ],
          [...removal.effects],
        );
      }
    } else if (blockTarget !== undefined) {
      // The paragraph goes from around the block, and the receiver, where it
      // stands inside the block, takes what it held.
      const { receiver } = blockTarget;
      // Boundaries standing before the block go in with the content, after
      // it: what stood after them stays after.
      const kept =
        standingBeforeBlock.length > 0 ? followerIndex : location.index + 1;
      return paragraphMarkPlan(
        [
          replaceStructuralBlocks({
            expected: blocks,
            blocks: blocks.filter(
              (_, index) => index < location.index || index >= kept,
            ),
          }),
          {
            type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
            story,
            expected: [receiver],
            blocks: [
              {
                ...receiver,
                content: joinParagraphSeam(paragraph.content, [
                  ...standingBeforeBlock,
                  ...receiver.content,
                ]),
              },
            ],
          },
        ],
        [{ type: "block-run-in", receiver }],
      );
    } else {
      if (tableTarget === undefined)
        panic("An eligible table run-in has a validated receiver.");
      // A table or row can hold a boundary before its first child. Moving
      // standing boundaries into that child would reverse the source order.
      if (
        standing.length > 0 &&
        tableTarget.tables.some((table) => {
          const row = table.rows.at(0);
          return (
            startsWithPositionedMarkup(table) ||
            (row !== undefined && startsWithPositionedMarkup(row))
          );
        })
      ) {
        return Result.err(
          new DocumentOpRefusal({
            opType: op.type,
            reason: DOCUMENT_OP_REFUSAL_REASONS.UNTRACKABLE,
            message: `Resolving the mark of ${paraId} would reorder range boundaries before the first table paragraph.`,
            blockedParagraphMarkRevisionId: revisionId,
          }),
        );
      }
      // Boundaries standing before the table go in with the content, at the
      // seam: what stood after them stays after, inside the first cell.
      const { receiver } = tableTarget;
      const replacement = runParagraphIntoTable(paragraph, {
        ...tableTarget,
        receiver: { ...receiver, content: [...standing, ...receiver.content] },
      });
      return paragraphMarkPlan(
        [
          replaceStructuralBlocks({
            expected: blocks,
            blocks: blocks.flatMap((block, index) => {
              if (index >= location.index && index < followerIndex) return [];
              return index === followerIndex ? [replacement] : [block];
            }),
          }),
        ],
        [{ type: "table-run-in", receiver }],
      );
    }
  }
  if (outcome.kind === "remove" && blocks.length > 1) {
    const anchor = blocks.find(
      (block, index): block is Paragraph =>
        index !== location.index && block.type === "paragraph",
    );
    const removal = removalBesideJoin({
      blocks,
      index: location.index,
      joinsBefore,
      runsIn: runInReceiver !== undefined,
    });
    // No other paragraph names the list, as in a content control holding a
    // table and this paragraph: an empty replacement removes it, and its
    // inverse inserts it back beside the block before it.
    if (
      anchor === undefined &&
      removal.type === "removed" &&
      removal.effects.length === 0
    )
      return paragraphMarkPlan([
        {
          type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
          story,
          expected: [paragraph],
          blocks: [],
        },
      ]);
    if (anchor !== undefined && removal.type === "removed") {
      return paragraphMarkPlan(
        [
          {
            type: DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS,
            story,
            blockId: anchor.paraId ?? "",
            expected: blocks,
            blocks: removal.blocks,
          },
        ],
        [...removal.effects],
      );
    }
  }
  const review = reviewFieldsOf(paragraph);
  delete review.pPrMark;
  const markOps: DocumentOp[] = [
    {
      type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
      story,
      blockId: paraId,
      expected: reviewFieldsOf(paragraph),
      review,
    },
  ];
  // A rejected added mark that can remove its emptied paragraph keeps it
  // only for pending insertions. Rejecting those later removes it, just as
  // rejecting them with the mark does.
  const leavesHolder =
    added &&
    op.decision === REVISION_DECISIONS.REJECT &&
    ((endsControl && standsAfterBlock) ||
      goesBeforeBlock ||
      endsBeforeBoundaries);
  const held = leavesHolder ? holdingParagraph(paragraph.content) : undefined;
  if (held !== undefined)
    markOps.push({
      type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
      story,
      blockId: paraId,
      expected: paragraph.content,
      content: held,
    });
  // Emptied here, it holds only what the paragraphs joining it bring.
  const holds =
    held !== undefined ||
    (leavesHolder && paragraph.content.every(isKeptBoundaryCarrier));
  // Ending a block content control, the paragraph joins the one after the
  // control: an empty one has nothing to bring in, and goes, once the other
  // joins have settled what follows the control.
  return Result.ok({
    ops: markOps,
    receiverEffects: [],
    ...(next === undefined &&
    emptyParagraphAfterControl(body, location) !== undefined
      ? { endsControl: paraId }
      : {}),
    ...(holds ? { holdsInsertions: paraId } : {}),
  });
};

type DropAddedSectionOptions = {
  document: Document;
  join: JoinPlan;
  applyOps: ApplyOps;
};

/**
 * Take off the section break that the added mark `join` rejects ended: the
 * original never had it, so it goes with the mark rather than moving to a
 * paragraph that stays. The mark then resolves as any other does.
 * `undefined` where the mark was not added or ends no section.
 */
const dropAddedSection = ({
  document,
  join: { story, paraId, added },
  applyOps,
}: DropAddedSectionOptions): Result<
  DocumentEdit | undefined,
  DocumentOpRefusal
> => {
  if (!added) return Result.ok(undefined);
  const paragraph = findStoryParagraph(
    storyBody(document, story),
    paraId,
  )?.paragraph;
  if (paragraph?.sectionProperties === undefined) return Result.ok(undefined);
  const { sectionProperties: _section, ...unsectioned } = paragraph;
  const dropped = applyOps(document, [
    {
      type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
      story,
      expected: [paragraph],
      blocks: [unsectioned],
      sectionBoundaries: SECTION_BOUNDARY_POLICIES.REPLACE,
    },
  ]);
  return dropped.isErr() ? Result.err(dropped.error) : Result.ok(dropped.value);
};

type AbsorbControlFollowerOptions = {
  document: Document;
  story: OpStory;
  paraId: string;
  applyOps: ApplyOps;
};

type ControlFollowerAbsorption = { edit: DocumentEdit; receiver: Paragraph };

/**
 * Remove the empty paragraph after the control the paragraph `paraId` ends,
 * where one still follows once every join of the resolution is done.
 */
const absorbControlFollower = ({
  document,
  story,
  paraId,
  applyOps,
}: AbsorbControlFollowerOptions): Result<
  ControlFollowerAbsorption | undefined,
  DocumentOpRefusal
> => {
  const body = storyBody(document, story);
  const location = findStoryParagraph(body, paraId);
  if (location === undefined) return Result.ok(undefined);
  const absorbed = emptyParagraphAfterControl(body, location);
  const anchor = absorbed?.blocks.find(
    (block, index): block is Paragraph =>
      index !== absorbed.index && block.type === "paragraph",
  );
  if (absorbed === undefined || anchor === undefined)
    return Result.ok(undefined);
  const removed = applyOps(document, [
    {
      type: DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS,
      story,
      blockId: anchor.paraId ?? "",
      expected: absorbed.blocks,
      blocks: absorbed.blocks.filter((_, index) => index !== absorbed.index),
    },
  ]);
  return removed.isErr()
    ? Result.err(removed.error)
    : Result.ok({ edit: removed.value, receiver: absorbed.follower });
};

type RemoveEmptiedHolderOptions = {
  document: Document;
  story: OpStory;
  paraId: string;
  applyOps: ApplyOps;
};

/**
 * Remove the paragraph `paraId` stood for its pending insertions
 * ({@link standsForInsertions}) where this resolution rejected the last of
 * them, as rejecting its mark with them at once does: only while it still
 * ends its block content control short of the container's end, with a block
 * before it, so the control keeps ending with that block, or still stands
 * before a block in a list that ends with a paragraph, or opens a section
 * before trailing range boundaries.
 */
const removeEmptiedHolder = ({
  document,
  story,
  paraId,
  applyOps,
}: RemoveEmptiedHolderOptions): Result<
  DocumentEdit | undefined,
  DocumentOpRefusal
> => {
  const body = storyBody(document, story);
  const location = findStoryParagraph(body, paraId);
  if (location === undefined) return Result.ok(undefined);
  const { paragraph, list, index } = location;
  const blocks = blockListAt(body.content, list);
  if (
    paragraph.content.length > 0 ||
    paragraph.pPrMark !== undefined ||
    paragraph.sectionProperties !== undefined
  )
    return Result.ok(undefined);
  const anchor = blocks.find(
    (block, position): block is Paragraph =>
      position !== index && block.type === "paragraph",
  );
  const endsControl =
    index > 0 &&
    index === blocks.length - 1 &&
    list.at(-1)?.kind === "blockSdt" &&
    !endsItsContainer(body, location);
  // As a rejected added mark before a block goes (see `goesBeforeBlock`).
  const standsBeforeBlock =
    anchor !== undefined &&
    isOpaqueFollower(blockFollower(blocks, index).block);
  if (
    !endsControl &&
    !standsBeforeBlock &&
    !opensSectionBeforeTrailingBoundaries(blocks, index)
  )
    return Result.ok(undefined);
  const removed = applyOps(document, [
    anchor === undefined
      ? {
          type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
          story,
          expected: [paragraph],
          blocks: [],
        }
      : {
          type: DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS,
          story,
          blockId: anchor.paraId ?? "",
          expected: blocks,
          blocks: blocks.filter((_, position) => position !== index),
        },
  ]);
  return removed.isErr() ? Result.err(removed.error) : Result.ok(removed.value);
};

/** The main story's own content: the body's blocks, without its comments or section view. */
const storyIdentityKeys = (document: Document, story: OpStory): Set<string> =>
  new Set(identityKeysIn(storyBody(document, story).content));

type ParagraphRecordFacts = ParagraphNames & {
  /** The slot keys a story's census counts in the paragraph. */
  own: ReadonlySet<string>;
  holdsRangeBoundary: boolean;
};

/**
 * What a paragraph's records name, read once per paragraph object. Operations
 * never change a record they are given, so a paragraph an edit left as it was
 * reads as it did.
 */
const PARAGRAPH_RECORD_FACTS = new WeakMap<Paragraph, ParagraphRecordFacts>();
const paragraphRecordFacts = (paragraph: Paragraph): ParagraphRecordFacts => {
  const known = PARAGRAPH_RECORD_FACTS.get(paragraph);
  if (known !== undefined) return known;
  const own = new Set(identityKeysIn(paragraph));
  const facts: ParagraphRecordFacts = {
    own,
    named: new Set([
      ...own,
      ...reservedIdentityKeysIn(paragraph),
      ...[...reachableIds(paragraph)].map(revisionKey),
    ]),
    handsOver: trackedWithin(paragraph.content).some(
      ({ resolutionJoins: joins }) =>
        joins?.retainedAfter !== undefined ||
        joins?.retainedEnclosing !== undefined,
    ),
    holdsRangeBoundary: heldRangeBoundaries(paragraph.content).length > 0,
  };
  PARAGRAPH_RECORD_FACTS.set(paragraph, facts);
  return facts;
};

/** Records whose resolution reads and changes nothing outside their paragraph. */
const LOCAL_RECORDS: ReadonlySet<InlineNode["type"]> = new Set([
  "run",
  "text",
  "tab",
  "break",
  "hyperlink",
  "insertion",
  "deletion",
  "moveFrom",
  "moveTo",
]);
const LOCAL_JOIN_FIELDS: ReadonlySet<string> = new Set([
  "before",
  "after",
  "remove",
  "openSides",
  "plainSides",
]);
const LOCAL_MARK_FIELDS: ReadonlySet<string> = new Set(["kind", "info"]);

const holdsOnlyLocalRecords = (nodes: readonly InlineNode[]): boolean =>
  nodes.every(
    (node) =>
      LOCAL_RECORDS.has(node.type) &&
      (!isTrackedWrapper(node) ||
        (Object.keys(node.resolutionJoins ?? {}).every((field) =>
          LOCAL_JOIN_FIELDS.has(field),
        ) &&
          validRetainedIdentities(node))) &&
      holdsOnlyLocalRecords(childNodes(node) ?? []),
  );

const readsAsSettled = (
  paragraph: Paragraph,
  decision: RevisionDecision,
): boolean => {
  const { content, pPrMark } = paragraph;
  if (
    !Object.keys(pPrMark ?? {}).every((field) =>
      LOCAL_MARK_FIELDS.has(field),
    ) ||
    !holdsOnlyLocalRecords(content)
  )
    return false;
  const resolution = createResolution(new Set(), decision);
  const { nodes, changed, edges } = resolveList({
    nodes: content,
    resolution,
    path: [],
  });
  return (
    !changed &&
    edges === undefined &&
    resolution.rejoined.size === 0 &&
    nodes.length === content.length &&
    nodes.every((node, index) => node === content[index])
  );
};

const SETTLED_PARAGRAPHS: Record<
  RevisionDecision,
  WeakMap<Paragraph, boolean>
> = {
  [REVISION_DECISIONS.ACCEPT]: new WeakMap(),
  [REVISION_DECISIONS.REJECT]: new WeakMap(),
};

/**
 * Whether resolving none of a paragraph's changes leaves it as it is, and it
 * holds nothing another paragraph's resolution reads: read once per paragraph
 * object, as {@link paragraphRecordFacts} is. A resolution that selects no id
 * the paragraph names asks every question about it as this one does, so it
 * has the same answer and need not read the paragraph again.
 */
const isSettledParagraph = (
  paragraph: Paragraph,
  decision: RevisionDecision,
): boolean => {
  const known = SETTLED_PARAGRAPHS[decision].get(paragraph);
  if (known !== undefined) return known;
  const settled = readsAsSettled(paragraph, decision);
  SETTLED_PARAGRAPHS[decision].set(paragraph, settled);
  return settled;
};

type AcceptedClosedBoundaryOptions = {
  nodes: readonly InlineNode[];
  edge: "first" | "last";
  resolution: Resolution;
};
/** A closed accepted payload ends the original cut at its containing depth. */
const acceptedClosedBoundary = ({
  nodes,
  edge,
  resolution,
}: AcceptedClosedBoundaryOptions): number | undefined => {
  if (resolution.decision !== REVISION_DECISIONS.ACCEPT) return undefined;
  let current = nodes;
  let depth = 0;
  while (current.length > 0) {
    const node = edge === "first" ? current.at(0) : current.at(-1);
    if (node === undefined) return undefined;
    if (resolution.acceptedClosed[edge].has(node)) return depth;
    if (
      isTrackedWrapper(node) &&
      isAddedRevision(node) &&
      resolution.ids.has(node.info.id) &&
      node.resolutionJoins !== undefined &&
      node.resolutionJoins.openSides === undefined
    ) {
      const fitting =
        edge === "first"
          ? node.resolutionJoins.after
          : node.resolutionJoins.before;
      if (fitting === 0) return depth;
    }
    const children = childNodes(node);
    if (children === undefined) return undefined;
    current = children;
    depth += 1;
  }
  return undefined;
};

/**
 * How many levels of a split's cut disappear when both pieces of one
 * tracked change resolve. Unwrapping the change retires its own level;
 * removing it retires every level of the cut inside it too.
 */
const retiredCutLevels = ({
  left,
  right,
  depth,
  resolution,
  splitDate,
}: {
  left: readonly InlineNode[];
  right: readonly InlineNode[];
  depth: number;
  resolution: Resolution;
  /** The date of the split whose cut this reads, when it has one. */
  splitDate: string | undefined;
}): number => {
  const selected = (node: InlineNode): node is TrackedWrapper =>
    isTrackedWrapper(node) && resolution.ids.has(node.info.id);
  // Content this resolution removes that was inserted after the split, or
  // into the seam itself, is no piece the split left (see
  // {@link removedClosedBoundary}).
  const insideSeam = (node: InlineNode): boolean =>
    isTrackedWrapper(node) &&
    isAddedRevision(node) &&
    resolution.ids.has(node.info.id) &&
    removesContent(node, resolution.decision) &&
    ((node.resolutionJoins?.remove ?? 0) > 0 ||
      (splitDate !== undefined && (node.info.date ?? "") > splitDate));
  const edgeOf = (
    nodes: readonly InlineNode[] | undefined,
    edge: "first" | "last",
  ): InlineNode | undefined =>
    (edge === "first" ? nodes : nodes?.toReversed())?.find(
      (node) => !insideSeam(node),
    );
  let levels = 0;
  let before = edgeOf(left, "last");
  let after = edgeOf(right, "first");
  for (let level = 0; level < depth; level += 1) {
    if (before === undefined || after === undefined) break;
    if (selected(before) && selected(after) && sameStamp(before, after)) {
      if (removesContent(before, resolution.decision))
        return levels + depth - level;
      levels += 1;
    }
    before = edgeOf(childNodes(before), "last");
    after = edgeOf(childNodes(after), "first");
  }
  return levels;
};

/**
 * `nodes` with the cut sides of the tracked changes an inserted break split
 * closed, where this resolution unwraps them. A split inside a change leaves
 * a piece of it either side of the new mark, each carrying the change's
 * joins, so the two still merge back as one record when the break goes. The
 * join a piece holds on the side facing the mark is a copy of the one at the
 * change's far edge: the change's content met nothing there. Unwrapped, the
 * piece records no seam on that side, as unwrapping the change after its
 * pieces met records none inside it. `edge` is the side of `nodes` facing
 * the mark, `facing` the content across it, `depth` the levels the split cut.
 */
const closedSplitCutSides = ({
  nodes,
  facing,
  edge,
  depth,
  resolution,
  splitDate,
}: {
  nodes: readonly InlineNode[];
  facing: readonly InlineNode[];
  edge: "first" | "last";
  depth: number;
  resolution: Resolution;
  splitDate: string;
}): readonly InlineNode[] => {
  // Content this resolution removes that was inserted after the split, or
  // into the seam itself, is no piece the split left (as in
  // {@link retiredCutLevels}).
  const insideSeam = (node: InlineNode): boolean =>
    isTrackedWrapper(node) &&
    isAddedRevision(node) &&
    resolution.ids.has(node.info.id) &&
    removesContent(node, resolution.decision) &&
    ((node.resolutionJoins?.remove ?? 0) > 0 ||
      (node.info.date ?? "") > splitDate);
  const edgeAt = (
    list: readonly InlineNode[],
    side: "first" | "last",
  ): number =>
    side === "first"
      ? list.findIndex((node) => !insideSeam(node))
      : list.findLastIndex((node) => !insideSeam(node));
  const side = edge === "last" ? "after" : "before";
  const close = (
    list: readonly InlineNode[],
    across: readonly InlineNode[],
    level: number,
  ): readonly InlineNode[] => {
    if (level >= depth) return list;
    const at = edgeAt(list, edge);
    const node = list.at(at);
    const other = across.at(edgeAt(across, edge === "last" ? "first" : "last"));
    if (at < 0 || node === undefined || other === undefined) return list;
    const tracked = isTrackedWrapper(node) && isTrackedWrapper(other);
    const pieces = tracked
      ? sameStamp(node, other) && (node.info.date ?? "") < splitDate
      : !isTrackedWrapper(node) &&
        !isTrackedWrapper(other) &&
        sameOwnFields(node, other);
    if (!pieces) return list;
    const children = childNodes(node);
    const inner =
      children === undefined
        ? undefined
        : close(children, childNodes(other) ?? [], level + 1);
    let next =
      inner === undefined || inner === children
        ? node
        : rebuildNode(node, inner);
    const joins = isTrackedWrapper(next) ? next.resolutionJoins : undefined;
    if (
      isTrackedWrapper(next) &&
      joins !== undefined &&
      joins[side] > 0 &&
      joins.plainSides?.includes(side) !== true &&
      resolution.ids.has(next.info.id) &&
      !removesContent(next, resolution.decision)
    )
      next = {
        ...next,
        resolutionJoins:
          side === "after" ? { ...joins, after: 0 } : { ...joins, before: 0 },
      };
    return next === node ? list : list.with(at, next);
  };
  return close(nodes, facing, 0);
};

/**
 * The depth at which a rejection removes the record standing at a
 * paragraph's edge, where a split's cut left a piece. An insertion standing
 * inside the seam itself (one that cut records of its own) is passed over:
 * removing it exposes the seam rather than the piece. `undefined` when the
 * edge keeps a record down to its leaves.
 */
const removedClosedBoundary = ({
  nodes,
  edge,
  resolution,
  splitDate,
}: AcceptedClosedBoundaryOptions & {
  /** The date of the split whose cut this reads, when it has one. */
  splitDate: string | undefined;
}): number | undefined => {
  if (resolution.decision !== REVISION_DECISIONS.REJECT) return undefined;
  const removed = (node: InlineNode): boolean =>
    isTrackedWrapper(node) &&
    isAddedRevision(node) &&
    resolution.ids.has(node.info.id);
  // Content inserted after the split, or into the seam itself, is no piece
  // the split left: removing it exposes the seam rather than the piece.
  // Content made before the split that itself cut a record is a piece the
  // split left: removing it exposes its own cut, as deep as its removal joins.
  const madeBeforeSplit = (node: InlineNode): boolean =>
    splitDate !== undefined &&
    isTrackedWrapper(node) &&
    (node.info.date ?? "") < splitDate;
  const insideSeam = (node: InlineNode): boolean =>
    removed(node) &&
    isTrackedWrapper(node) &&
    (((node.resolutionJoins?.remove ?? 0) > 0 && !madeBeforeSplit(node)) ||
      (splitDate !== undefined && (node.info.date ?? "") > splitDate));
  let current = nodes;
  let depth = 0;
  while (current.length > 0) {
    const ordered = edge === "first" ? current : current.toReversed();
    const node = ordered.find((candidate) => !insideSeam(candidate));
    if (node === undefined) return undefined;
    if (removed(node))
      return isTrackedWrapper(node)
        ? depth + (node.resolutionJoins?.remove ?? 0)
        : depth;
    const children = childNodes(node);
    if (children === undefined) return undefined;
    current = children;
    depth += 1;
  }
  return undefined;
};

/**
 * The depth at which accepted removals take the piece a split's cut left at
 * a paragraph's edge whole, joined to nothing beside it: the record beyond
 * them, now at the edge, is no piece of the cut. `undefined` where the edge
 * keeps a piece, or nothing stands beyond them.
 */
const removedPieceBoundary = ({
  nodes,
  edge,
  resolution,
}: AcceptedClosedBoundaryOptions): number | undefined => {
  if (resolution.decision !== REVISION_DECISIONS.ACCEPT) return undefined;
  const inner = edge === "first" ? "after" : "before";
  let current = nodes;
  for (let depth = 0; current.length > 0; depth += 1) {
    const ordered = edge === "first" ? current : current.toReversed();
    const keptAt = ordered.findIndex(
      (node) =>
        !isTrackedWrapper(node) ||
        !resolution.ids.has(node.info.id) ||
        !removesContent(node, resolution.decision),
    );
    if (keptAt === -1) return undefined;
    if (keptAt > 0) {
      const taken = ordered.slice(0, keptAt);
      const joins = taken.map((node) =>
        isTrackedWrapper(node) ? node.resolutionJoins : undefined,
      );
      // The far join of a removal of several records is the last one's: the
      // piece, the one at the cut, goes whole.
      const holdsSeveral = (node: InlineNode): boolean => {
        const records = (childNodes(node) ?? []).filter(
          (child) => !isBoundary(child),
        );
        return records.length > 1 && !records.some(isTrackedWrapper);
      };
      return joins.every((join) => join?.remove === 0) &&
        (joins.at(-1)?.[inner] === 0 || taken.some(holdsSeveral))
        ? depth
        : undefined;
    }
    current = childNodes(ordered[0] ?? panic("A list has an edge.")) ?? [];
  }
  return undefined;
};

type RevisionResolutionPlan = {
  edit: DocumentEdit;
  receiverEffects: readonly ResolutionReceiverEffect[];
};

type RevisionResolutionPlanOptions = {
  document: Document;
  op: ResolveRevisionOp;
  applyOps: ApplyOps;
  purpose?: OperationExecutionPurpose;
};

/**
 * A mark holding an insertion and a later deletion of it (or move away, which
 * resolves as one), settled to the one record resolution then decides, with
 * the revision ids left to resolve:
 * - accepting the deletion takes the break, whatever becomes of the
 *   insertion: the mark is the deletion alone, which the resolution accepts,
 *   and the break goes as rejecting its insertion takes it, rejoining the
 *   records its split cut;
 * - accepting the insertion alone leaves the deletion pending, holding the
 *   split's cut and when the split was made, so accepting it later rejoins
 *   the same records as accepting both at once;
 * - rejecting the insertion takes the break with its deletion: the mark is
 *   the insertion alone, which the resolution rejects;
 * - rejecting the deletion alone leaves the insertion pending.
 */
const settleTwoRecordMarks = (
  paragraphs: readonly ParagraphLocation[],
  op: ResolveRevisionOp,
): { ops: DocumentOp[]; ids: number[] } => {
  const ids = new Set(op.revisionIds);
  const ops: SetParagraphReviewOp[] = [];
  const replacementMarks = new Map<number, number>();
  for (const { paragraph } of paragraphs) {
    const mark = paragraph.pPrMark;
    if (mark?.deletion === undefined) continue;
    const insertion = mark.info.id;
    const deletion = mark.deletion.info.id;
    if (!ids.has(insertion) && !ids.has(deletion)) continue;
    const review = reviewFieldsOf(paragraph);
    if (op.decision === REVISION_DECISIONS.ACCEPT) {
      // The cut was made when the break was inserted, or when the split a
      // copied removal records was; a split as old as the deletion is the
      // date a deleted mark joins at without one.
      const splitDate = mark.splitDate ?? mark.info.date;
      review.pPrMark = {
        kind: mark.deletion.kind ?? "del",
        info: mark.deletion.info,
        ...(mark.deletion.alsoRecorded === undefined
          ? {}
          : { alsoRecorded: mark.deletion.alsoRecorded }),
        ...(mark.resolutionJoin === undefined
          ? {}
          : {
              resolutionJoin: mark.resolutionJoin,
              ...(splitDate === undefined ||
              splitDate === mark.deletion.info.date
                ? {}
                : { splitDate }),
            }),
      };
      replacementMarks.set(insertion, deletion);
      ids.delete(insertion);
    } else {
      const { deletion: _deleted, ...added } = mark;
      review.pPrMark = added;
      ids.delete(deletion);
    }
    ops.push({
      type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
      story: op.story,
      blockId: paragraph.paraId ?? "",
      expected: reviewFieldsOf(paragraph),
      review,
    });
  }
  if (replacementMarks.size > 0) {
    const planned = new Map(ops.map((edit) => [edit.blockId, edit]));
    for (const { paragraph } of paragraphs) {
      const blockId = paragraph.paraId ?? "";
      const existing = planned.get(blockId);
      const mark =
        existing === undefined ? paragraph.pPrMark : existing.review.pPrMark;
      const target = mark?.takenOverMark;
      const replacement =
        target === undefined ? undefined : replacementMarks.get(target);
      if (mark === undefined || replacement === undefined) continue;
      const expected = reviewFieldsOf(paragraph);
      const review = {
        ...(existing?.review ?? expected),
        pPrMark: { ...mark, takenOverMark: replacement },
      };
      if (existing === undefined) {
        ops.push({
          type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
          story: op.story,
          blockId,
          expected,
          review,
        });
      } else {
        existing.review = review;
      }
    }
  }
  return { ops, ids: op.revisionIds.filter((id) => ids.has(id)) };
};

/**
 * Select decisions before expanding the records that depend on them: property
 * changes, and deletions holding only a retired comment's markers. A deferred
 * join still owns its id for save and undo, but only the outstanding table or
 * follower deletion can now determine whether the break goes.
 */
const selectParagraphRevisions = (
  document: Document,
  op: ResolveRevisionOp,
): ResolveRevisionOp => {
  const body = storyBody(document, op.story);
  const paragraphs = storyParagraphs(body);
  const ids = new Set(op.revisionIds);
  let changed = false;
  for (const {
    paragraph: { pPrMark },
  } of paragraphs) {
    if (
      pPrMark &&
      isDeferredParagraphJoin(pPrMark) &&
      ids.delete(pPrMark.info.id)
    )
      changed = true;
  }
  for (const { paragraph } of paragraphs)
    for (const { resolvesWith, info } of paragraph.propertyChanges ?? [])
      if (
        resolvesWith !== undefined &&
        ids.has(resolvesWith) &&
        !ids.has(info.id)
      ) {
        ids.add(info.id);
        changed = true;
      }
  for (const id of markerDeletionsDecidedWith({
    document,
    story: op.story,
    body,
    paragraphs,
    ids,
  })) {
    ids.add(id);
    changed = true;
  }
  return changed ? { ...op, revisionIds: [...ids] } : op;
};

/**
 * Resolve tracked changes by revision id, applied as the primitive
 * operations it expands to. An id no record in the story carries is
 * skipped; every record that carries one is reached.
 *
 * An accepted join or deletion that takes a section break leaves the section
 * after it with the headers and footers it showed, as the same edit made
 * directly does. A rejection puts the document back as it was before the
 * tracked edit, so it carries nothing.
 */
export const planRevisionResolution = (
  options: RevisionResolutionPlanOptions,
): Result<RevisionResolutionPlan, DocumentOpRefusal> => {
  const planned = planThroughEarlierMarkRecords(options);
  const { document, op, applyOps } = options;
  if (
    planned.isErr() ||
    op.story !== OP_STORIES.MAIN ||
    op.decision !== REVISION_DECISIONS.ACCEPT
  )
    return planned;
  const { edit, receiverEffects } = planned.value;
  const carry = sectionReferenceCarry({
    before: document.package.document,
    after: edit.document.package.document,
  });
  if (carry.length === 0) return planned;
  const carried = applyOps(edit.document, carry);
  if (carried.isErr()) return Result.err(carried.error);
  return Result.ok({
    edit: combineEdits(document, [edit, carried.value]),
    receiverEffects,
  });
};

/**
 * Paragraph marks whose formatting change records earlier tracked changes are
 * decided in turn, as their changes one at a time are: the copies of what is
 * decided go from the snapshots left pending, then every other change is
 * resolved, then the rejected formatting changes bring their earlier records
 * back, and those selected too are resolved last.
 */
const planThroughEarlierMarkRecords = (
  options: RevisionResolutionPlanOptions,
): Result<RevisionResolutionPlan, DocumentOpRefusal> => {
  const { document, op, applyOps } = options;
  const paragraphs = storyParagraphs(storyBody(document, op.story)).map(
    ({ paragraph }) => paragraph,
  );
  if (!paragraphs.some(statesMarkRecordsAgain))
    return planRevisionResolutionSteps(options);
  const selection = selectMarkRecords(paragraphs, op);
  if (selection.isErr()) return Result.err(selection.error);
  const { first, restoring, last, settled } = selection.value;
  const edits: DocumentEdit[] = [];
  const receiverEffects: ResolutionReceiverEffect[] = [];
  let current = document;
  const apply = (
    reviews: readonly { paragraph: Paragraph; next: ParagraphReviewFields }[],
  ): DocumentOpRefusal | undefined => {
    if (reviews.length === 0) return undefined;
    const edit = applyOps(
      current,
      reviews.map(({ paragraph, next }) => ({
        type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
        story: op.story,
        blockId: paragraph.paraId ?? "",
        expected: reviewFieldsOf(paragraph),
        review: next,
      })),
    );
    if (edit.isErr()) return edit.error;
    edits.push(edit.value);
    current = edit.value.document;
    return undefined;
  };
  const resolve = (
    revisionIds: readonly number[],
  ): DocumentOpRefusal | undefined => {
    if (revisionIds.length === 0) return undefined;
    const plan = planRevisionResolutionSteps({
      ...options,
      document: current,
      op: { ...op, revisionIds },
    });
    if (plan.isErr()) return plan.error;
    edits.push(plan.value.edit);
    receiverEffects.push(...plan.value.receiverEffects);
    current = plan.value.edit.document;
    return undefined;
  };
  const unsettled =
    apply(
      settled.map(({ paragraph, next }) => ({
        paragraph,
        next: reviewFieldsOf(next),
      })),
    ) ?? resolve(first);
  if (unsettled !== undefined) return Result.err(unsettled);
  const restored: { paragraph: Paragraph; next: ParagraphReviewFields }[] = [];
  const resolution = createResolution(new Set(restoring), op.decision);
  for (const { paragraph } of storyParagraphs(storyBody(current, op.story))) {
    const next = resolveParagraphReview(paragraph, resolution, false);
    if (next === undefined) continue;
    const mark = markWithEarlierRecords({ paragraph, op });
    if (mark.isErr()) return Result.err(mark.error);
    if (mark.value !== undefined) next.pPrMark = mark.value;
    restored.push({ paragraph, next });
  }
  const unrestored = apply(restored);
  if (unrestored !== undefined) return Result.err(unrestored);
  const undecided =
    last.size === 0
      ? undefined
      : resolve(
          leadingMarkIds(
            storyParagraphs(storyBody(current, op.story)).map(
              ({ paragraph }) => paragraph,
            ),
            last,
          ),
        );
  if (undecided !== undefined) return Result.err(undecided);
  return Result.ok({ edit: combineEdits(document, edits), receiverEffects });
};

const planRevisionResolutionSteps = (
  options: RevisionResolutionPlanOptions,
): Result<RevisionResolutionPlan, DocumentOpRefusal> => {
  const { document, applyOps } = options;
  const grouped = withBelongingTableGeometry(
    document,
    selectParagraphRevisions(document, options.op),
  );
  if (grouped.isErr()) return Result.err(grouped.error);
  const { op, nativeMoves, sharedRangeEdits } = grouped.value;
  // A custom XML element's own tags settle first: what they wrap stays in
  // either case, so the records it holds resolve the same after them.
  const markup = Object.values(REVISION_DECISIONS).includes(op.decision)
    ? settleCustomXmlMarkup({
        document,
        story: op.story,
        revisionIds: op.revisionIds,
        decision: op.decision,
      })
    : { ops: [], ids: [...op.revisionIds] };
  if (markup.ops.length > 0) {
    const unwrapped = applyOps(document, markup.ops);
    if (unwrapped.isErr()) return Result.err(unwrapped.error);
    const rest = planRevisionResolutionSteps({
      ...options,
      document: unwrapped.value.document,
      op: { ...op, revisionIds: markup.ids },
    });
    if (rest.isErr()) return Result.err(rest.error);
    return Result.ok({
      edit: combineEdits(document, [unwrapped.value, rest.value.edit]),
      receiverEffects: rest.value.receiverEffects,
    });
  }
  const rangeEdits = Object.values(REVISION_DECISIONS).includes(op.decision)
    ? settledNativeMoveRangeEdits({
        document,
        story: op.story,
        moves: nativeMoves,
        preceding: sharedRangeEdits,
      })
    : sharedRangeEdits;
  if (rangeEdits.length > 0) {
    const settled = applyOps(document, rangeEdits);
    if (settled.isErr()) return Result.err(settled.error);
    const rest = planRevisionThroughCustomXml({
      ...options,
      document: settled.value.document,
      op,
    });
    if (rest.isErr()) return Result.err(rest.error);
    return Result.ok({
      edit: combineEdits(document, [settled.value, rest.value.edit]),
      receiverEffects: rest.value.receiverEffects,
    });
  }
  return planRevisionThroughCustomXml({ ...options, op });
};

const planRevisionThroughCustomXml = (
  options: RevisionResolutionPlanOptions,
): Result<RevisionResolutionPlan, DocumentOpRefusal> => {
  const { document, applyOps, op } = options;
  // A resolution reaching into a custom XML element reads through its tags.
  const through = Object.values(REVISION_DECISIONS).includes(op.decision)
    ? customXmlReadThrough({
        document,
        story: op.story,
        revisionIds: op.revisionIds,
        decision: op.decision,
      })
    : undefined;
  if (through !== undefined) {
    const unwrapped = applyOps(document, [through.unwrap]);
    const read = unwrapped.andThen((untagged) =>
      planSectionAndMarkResolution({
        ...options,
        document: untagged.document,
        op,
      }).map((plan) => ({ untagged, plan })),
    );
    if (read.isOk()) {
      const { untagged, plan } = read.value;
      const rewrap = through.rewrap(plan.edit.document);
      const tagged =
        rewrap === undefined
          ? undefined
          : applyOps(plan.edit.document, [rewrap]);
      if (tagged?.isOk() === true)
        return Result.ok({
          edit: combineEdits(document, [untagged, plan.edit, tagged.value]),
          receiverEffects: plan.receiverEffects,
        });
    }
  }
  return planSectionAndMarkResolution({ ...options, op });
};

/** Section records, then paragraph marks, inline records and table rows. */
const planSectionAndMarkResolution = (
  options: RevisionResolutionPlanOptions,
): Result<RevisionResolutionPlan, DocumentOpRefusal> => {
  const { document, applyOps, op } = options;
  const sections = settleSectionRecords(document, op);
  if (sections.ops.length === 0) return planMarkResolution({ ...options, op });
  const settled = applyOps(document, sections.ops);
  if (settled.isErr()) return Result.err(settled.error);
  const rest = planMarkResolution({
    ...options,
    document: settled.value.document,
    op: { ...op, revisionIds: sections.ids },
  });
  if (rest.isErr()) return Result.err(rest.error);
  return Result.ok({
    edit: combineEdits(document, [settled.value, rest.value.edit]),
    receiverEffects: rest.value.receiverEffects,
  });
};

type SectionRecordsOptions = {
  properties: SectionProperties;
  /** The ids left to resolve; those resolved here are removed. */
  ids: Set<number>;
  decision: ResolveRevisionOp["decision"];
};

/** `properties` with the records `ids` selects resolved, in record order. */
const resolveSectionRecords = ({
  properties,
  ids,
  decision,
}: SectionRecordsOptions): SectionProperties => {
  let resolved = properties;
  for (const { info } of properties.propertyChanges ?? []) {
    if (!ids.has(info.id)) continue;
    const next = resolveSectionChange({
      current: resolved,
      decision,
      id: info.id,
    });
    if (next === null) continue;
    resolved = next;
    ids.delete(info.id);
  }
  return resolved;
};

/**
 * A paragraph's section record that states nothing. A `w:sectPrChange` whose
 * previous record is empty is how an added section is stored, so rejecting it
 * leaves no section rather than one with default page settings.
 */
const isEmptySectionRecord = (properties: SectionProperties): boolean =>
  Object.keys(properties).length === 0;

/** `paragraph` without the section it ends. */
const withoutSection = (story: OpStory, paragraph: Paragraph): DocumentOp => {
  const { sectionProperties: _section, ...unsectioned } = paragraph;
  return {
    type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
    story,
    expected: [paragraph],
    blocks: [unsectioned],
    sectionBoundaries: SECTION_BOUNDARY_POLICIES.REPLACE,
  };
};

/**
 * The records of the sections the ids select, resolved through the section
 * calculation every reviewer applies, with the revision ids left to resolve.
 * A section's records travel on the paragraph that ends it or on the main
 * story's final section record. A header, footer or note has no sections, nor
 * has a table cell of the main story, but a paragraph there may still carry
 * section properties with records: they resolve by the same calculation, on
 * that paragraph.
 */
const settleSectionRecords = (
  document: Document,
  op: ResolveRevisionOp,
): { ops: DocumentOp[]; ids: number[] } => {
  if (!Object.values(REVISION_DECISIONS).includes(op.decision))
    return { ops: [], ids: [...op.revisionIds] };
  const ids = new Set(op.revisionIds);
  const ops: DocumentOp[] = [];
  if (op.story === OP_STORIES.MAIN) {
    const body = document.package.document;
    const final = body.finalSectionProperties;
    if (final !== undefined) {
      const resolved = resolveSectionRecords({
        properties: final,
        ids,
        decision: op.decision,
      });
      if (resolved !== final)
        ops.push({
          type: DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT,
          endpoint: { type: "final" },
          expected: { type: "present", value: final },
          properties: { type: "present", value: resolved },
        });
    }
    for (const [sectionIndex, { paragraph, properties }] of sectionBreaks(
      body.content,
    ).entries()) {
      const resolved = resolveSectionRecords({
        properties,
        ids,
        decision: op.decision,
      });
      if (resolved === properties) continue;
      if (isEmptySectionRecord(resolved)) {
        ops.push(withoutSection(op.story, paragraph));
        continue;
      }
      ops.push({
        type: DOCUMENT_OP_TYPES.SET_SECTION_PROPS,
        sectionIndex,
        patch: sectionResolutionPatch({
          current: properties,
          next: resolved,
        }),
      });
    }
    // A removed section renumbers the sections after it: settle those first.
    ops.reverse();
  }
  for (const location of storyParagraphs(storyBody(document, op.story))) {
    const { paragraph } = location;
    const properties = paragraph.sectionProperties;
    if (
      (op.story === OP_STORIES.MAIN && !isInTableCell(location)) ||
      properties === undefined
    )
      continue;
    const resolved = resolveSectionRecords({
      properties,
      ids,
      decision: op.decision,
    });
    if (resolved === properties) continue;
    ops.push(
      isEmptySectionRecord(resolved)
        ? withoutSection(op.story, paragraph)
        : {
            type: DOCUMENT_OP_TYPES.REPLACE_BLOCKS,
            story: op.story,
            expected: [paragraph],
            blocks: [{ ...paragraph, sectionProperties: resolved }],
            sectionBoundaries: SECTION_BOUNDARY_POLICIES.REPLACE,
          },
    );
  }
  return { ops, ids: op.revisionIds.filter((id) => ids.has(id)) };
};

/** Paragraph marks, inline records, property records and table rows. */
const planMarkResolution = (
  options: RevisionResolutionPlanOptions,
): Result<RevisionResolutionPlan, DocumentOpRefusal> => {
  const { document, op, applyOps } = options;
  const paragraphs = storyParagraphs(storyBody(document, op.story));
  const settled = settleTwoRecordMarks(paragraphs, op);
  if (settled.ops.length === 0)
    return planSingleRecordResolution(options, paragraphs);
  const marks = applyOps(document, settled.ops);
  if (marks.isErr()) return Result.err(marks.error);
  const rest = planSingleRecordResolution(
    {
      ...options,
      document: marks.value.document,
      op: { ...op, revisionIds: settled.ids },
    },
    storyParagraphs(storyBody(marks.value.document, op.story)),
  );
  if (rest.isErr()) return Result.err(rest.error);
  return Result.ok({
    edit: combineEdits(document, [marks.value, rest.value.edit]),
    receiverEffects: rest.value.receiverEffects,
  });
};

const planSingleRecordResolution = (
  { document, op, applyOps, purpose }: RevisionResolutionPlanOptions,
  paragraphs: readonly ParagraphLocation[],
): Result<RevisionResolutionPlan, DocumentOpRefusal> => {
  if (!Object.values(REVISION_DECISIONS).includes(op.decision)) {
    return Result.err(
      refusal(
        op,
        DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
        "A decision accepts or rejects.",
      ),
    );
  }
  if (!op.revisionIds.every((id) => Number.isInteger(id))) {
    return Result.err(
      refusal(
        op,
        DOCUMENT_OP_REFUSAL_REASONS.INVALID_NEW_ID,
        "A revision id is an integer.",
      ),
    );
  }
  const requested = new Set(op.revisionIds.map(revisionKey));
  const found = new Set<string>();
  for (const { paragraph } of paragraphs)
    for (const key of keysInBoth(
      paragraphRecordFacts(paragraph).own,
      requested,
    ))
      found.add(key);
  // Tables carry records of their own, which no paragraph names.
  const present =
    found.size === requested.size
      ? found
      : storyIdentityKeys(document, op.story);
  const ids = new Set(
    op.revisionIds.filter((id) => present.has(revisionKey(id))),
  );
  if (ids.size === 0) {
    return Result.ok({
      edit: {
        document,
        inverse: [],
        touched: { modified: [], inserted: [], removed: [] },
      },
      receiverEffects: [],
    });
  }
  let resolution = createResolution(ids, op.decision);
  const isSettled = (paragraph: Paragraph): boolean =>
    isSettledParagraph(paragraph, op.decision);
  let resolving = paragraphsToResolve({
    paragraphs,
    ids,
    namesOf: paragraphRecordFacts,
    isSettled,
  });
  const rejectedNoteReferences: NoteReferenceDecisions =
    op.decision === REVISION_DECISIONS.REJECT
      ? noteReferenceDecisions({
          paragraphs: resolving,
          decision: op.decision,
          ids,
        })
      : { removed: [], restored: new Map() };
  const reachable = new Set([
    ...resolving.flatMap(({ paragraph }) => [...reachableIds(paragraph)]),
    ...reachableRowIds(document, op.story),
  ]);
  // Every record a story's census counts a revision id for is reached: a
  // tracked change, run or paragraph property change or paragraph mark
  // through the paragraphs, a table, row or cell record or grid change
  // through the tables, and a section's records, settled before this on the
  // paragraph or final record that carries them. A text box's records are
  // resolved in its own story.
  const unreachable = [...ids].find((id) => !reachable.has(id));
  if (unreachable !== undefined)
    return panic(
      `Revision ${unreachable} is counted in the story but held by no record resolution reaches.`,
    );

  let blockerIds: ReadonlySet<number> | undefined;
  const isSeamHolder = (id: number): boolean => {
    blockerIds ??= seamHolderIds(
      paragraphs.flatMap(({ paragraph }) => paragraph.content),
    );
    return blockerIds.has(id);
  };
  const validProvenance = (nodes: readonly InlineNode[]): boolean =>
    nodes.every(
      (node) =>
        holdsUsableJoins(node, isSeamHolder) &&
        validProvenance(childNodes(node) ?? []),
    );
  if (
    resolving.some(({ paragraph }) => {
      const depth = paragraph.pPrMark?.resolutionJoin;
      return (
        !validProvenance(paragraph.content) ||
        (depth !== undefined &&
          (!Number.isInteger(depth) || depth < 0 || depth > MAX_REVISION_ID))
      );
    })
  ) {
    return Result.err(
      refusal(
        op,
        DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
        "Resolution provenance must name valid source identity slots and cut depths.",
      ),
    );
  }

  const inline: ResolutionInlineOp[] = [];
  const joins: JoinPlan[] = [];
  const holders = new Set(
    resolving.flatMap(({ paragraph }) =>
      standsForInsertions(paragraph) ? [idKey(paragraph.paraId ?? "")] : [],
    ),
  );
  const receiverEffects: ResolutionReceiverEffect[] = [];
  const emptiedEnds: EmptiedEndsById = new Map();
  const resolvedContents = new Map<string, readonly InlineNode[]>();
  const resolvedCutEdges = new Map<string, CutEdges>();
  const prepareContents = () => {
    const prepared = resolving.map(({ paragraph }) => ({
      paragraph,
      content: prepareDeferredRemovals(
        withoutResolvedHolderMarks(paragraph.content, resolution.ids),
        resolution,
      ),
    }));
    // The pieces an inserted break split a change into face it with copies
    // of the change's far joins: closed where this resolution unwraps them.
    const at = new Map(
      prepared.map((entry, index) => [entry.paragraph, index] as const),
    );
    const blocks = storyBody(document, op.story);
    for (const location of resolving) {
      const mark = location.paragraph.pPrMark;
      if (
        mark === undefined ||
        !markWasAdded(mark.kind) ||
        (mark.resolutionJoin ?? 0) === 0
      )
        continue;
      const next = blockListAt(blocks.content, location.list).at(
        location.index + 1,
      );
      if (next?.type !== "paragraph") continue;
      const left = prepared[at.get(location.paragraph) ?? -1];
      const right = prepared[at.get(next) ?? -1];
      if (left === undefined || right === undefined) continue;
      const shared = {
        depth: mark.resolutionJoin ?? 0,
        resolution,
        splitDate: splitDateOf(mark) ?? "",
      };
      const trailing = closedSplitCutSides({
        ...shared,
        nodes: left.content,
        facing: right.content,
        edge: "last",
      });
      const leading = closedSplitCutSides({
        ...shared,
        nodes: right.content,
        facing: left.content,
        edge: "first",
      });
      left.content = trailing;
      right.content = leading;
    }
    return prepared;
  };
  let preparedContents = prepareContents();
  const resolvedChanged = new Set<string>();
  type SelectionClosure =
    | { type: "initial" }
    | { type: "replaying"; domain: ReadonlySet<string>; remaining: number };
  let closure: SelectionClosure = { type: "initial" };
  for (;;) {
    const selectedBefore = ids.size;
    const keptDeletionPaths =
      op.decision === REVISION_DECISIONS.ACCEPT &&
      resolving.some(
        ({ paragraph }) => paragraphRecordFacts(paragraph).holdsRangeBoundary,
      )
        ? keptDeletionBoundaryPaths({
            body: storyBody(document, op.story),
            selected: ids,
            removes: ({ ancestors }) =>
              ancestors.some(
                (ancestor) =>
                  isTrackedWrapper(ancestor) &&
                  ids.has(ancestor.info.id) &&
                  removesContent(ancestor, op.decision),
              ),
          })
        : new Map<Paragraph, Set<string>>();
    resolution.pairedComments = pairedCommentRanges(
      preparedContents.flatMap(({ content }) => content),
    );
    // Acceptance removes selected occurrences through the boundary plan. An ID
    // can also name a standing pair, which an unrelated removed pair cannot erase.
    const removedCommentIds =
      op.decision === REVISION_DECISIONS.REJECT
        ? removedCommentRangeIds(
            preparedContents.flatMap(({ content }) => content),
            resolution,
          )
        : NO_COMMENT_RANGES;
    for (const { paragraph, content: source } of preparedContents) {
      const paraId = paragraph.paraId ?? "";
      // A replacement's paragraph break can stand between a removed prefix and
      // the piece that takes its identities: they arrive here.
      const handed = restoreOutstandingIdentities(source, resolution);
      const prepared =
        handed === source
          ? source
          : prepareDeferredRemovals(handed, resolution);
      resolution.keptDeletionPaths =
        keptDeletionPaths.get(paragraph) ?? NO_BOUNDARY_PATHS;
      const resolved = resolveList({ nodes: prepared, resolution, path: [] });
      const named = withKeptNamedForMark({
        source: paragraph.content,
        nodes: resolved.nodes,
        mark: paragraph.pPrMark,
        resolution,
      });
      resolvedContents.set(
        idKey(paraId),
        withoutCommentAnchors(named, removedCommentIds),
      );
      if (resolved.edges !== undefined)
        resolvedCutEdges.set(idKey(paraId), resolved.edges);
      if (resolved.changed || prepared !== paragraph.content)
        resolvedChanged.add(idKey(paraId));
    }
    if (op.decision === REVISION_DECISIONS.REJECT) break;
    if (ids.size < selectedBefore)
      panic("Revision selection is monotone across identity handoffs.");
    if (ids.size === selectedBefore) break;
    // The same handoff owner discovered more selected source identities.
    // Discard this whole pass, including boundary decisions made before that
    // handoff, and publish only a pass whose selection is already closed.
    switch (closure.type) {
      case "initial": {
        const domain = new Set([
          ...storyIdentityKeys(document, op.story),
          ...reservedIdentityKeysIn(storyBody(document, op.story)),
        ]);
        closure = {
          type: "replaying",
          domain,
          remaining: domain.size - selectedBefore,
        };
        break;
      }
      case "replaying":
        closure = {
          type: "replaying",
          domain: closure.domain,
          remaining: closure.remaining - 1,
        };
        break;
      default: {
        const exhaustive: never = closure;
        return exhaustive;
      }
    }
    // Every expanding pass selects at least one member of this finite source
    // domain. No identity is minted here, so at most domain.size - initialSize
    // expansions precede the final stable pass.
    const { domain, remaining } = closure;
    if (
      remaining <= 0 ||
      [...ids].some(
        (id) => !domain.has(slotKey({ space: IDENTITY_SPACES.REVISION, id })),
      )
    )
      panic("Revision selection exceeded its finite source identity domain.");
    resolution = createResolution(ids, op.decision);
    resolvedContents.clear();
    resolvedCutEdges.clear();
    resolvedChanged.clear();
    resolving = paragraphsToResolve({
      paragraphs,
      ids,
      namesOf: paragraphRecordFacts,
      isSettled,
    });
    preparedContents = prepareContents();
  }
  const noteReferences =
    op.decision === REVISION_DECISIONS.ACCEPT
      ? noteReferenceDecisions({
          paragraphs: resolving,
          decision: op.decision,
          ids,
        }).removed
      : rejectedNoteReferences.removed;
  // Boundaries kept from removed content can leave a range ending before it starts.
  const normalizedRangeContents = wellFormedRanges({
    contents: resolvedContents,
    order: preparedContents.map(({ paragraph }) =>
      idKey(paragraph.paraId ?? ""),
    ),
    relocated: resolution.relocated,
  });
  for (const { paragraph } of preparedContents) {
    const key = idKey(paragraph.paraId ?? "");
    const content = normalizedRangeContents.get(key);
    if (content === undefined) continue;
    resolvedContents.set(key, content);
    resolvedChanged.add(key);
    receiverEffects.push({
      type: "retained-range-boundaries",
      receiver: paragraph,
    });
  }
  // A blocker the resolution emptied away, unnamed, leaves the story too.
  const resolvedBefore = new Map(resolvedContents);
  let standing: ReadonlySet<number> | undefined;
  const stands = (id: number): boolean => {
    standing ??= seamHolderIds(
      paragraphs.flatMap(
        ({ paragraph }) =>
          resolvedBefore.get(idKey(paragraph.paraId ?? "")) ??
          paragraph.content,
      ),
    );
    return standing.has(id);
  };
  for (const [key, content] of resolvedContents) {
    const settled = settleDeferredRemovals(content, {
      fateOf: (id) => (stands(id) ? "pending" : "removed"),
    });
    if (settled === content) continue;
    resolvedContents.set(key, settled);
    resolvedChanged.add(key);
  }
  for (const { paragraph } of preparedContents) {
    const paraId = paragraph.paraId ?? "";
    const resolvedNodes =
      resolvedContents.get(idKey(paraId)) ??
      panic("Every source paragraph has a resolved content result.");
    if (resolvedChanged.has(idKey(paraId))) {
      emptiedEnds.set(
        idKey(paraId),
        emptiedEndsOf(resolvedNodes, emptiedIn(resolution)),
      );
      inline.push({
        type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
        story: op.story,
        blockId: paraId,
        expected: paragraph.content,
        content: asParagraphContent(resolvedNodes),
      });
    }
  }
  const retiredCutDepths = new Map<string, number>();
  /** Marks whose cut lost a piece to this acceptance: the side it stood on. */
  const emptiedCutPieces = new Map<string, "before" | "after">();
  const body = storyBody(document, op.story);
  type FollowingCuts = {
    leadingCut: number;
    chainCut: number;
    source: readonly InlineNode[];
  };
  const followingCutsByList = new WeakMap<
    readonly BlockContent[],
    Map<number, FollowingCuts>
  >();
  const cutsFollowing = (
    list: readonly BlockContent[],
    start: number,
  ): FollowingCuts => {
    let known = followingCutsByList.get(list);
    if (known === undefined) {
      known = new Map();
      followingCutsByList.set(list, known);
    }
    const visited: {
      index: number;
      leadingCut: number;
      chainCut: number;
      source: readonly InlineNode[] | undefined;
    }[] = [];
    let suffix: FollowingCuts = { leadingCut: 0, chainCut: 0, source: [] };
    for (let index = start; index < list.length; index += 1) {
      const cached = known.get(index);
      if (cached !== undefined) {
        suffix = cached;
        break;
      }
      const candidate = list.at(index);
      if (candidate?.type !== "paragraph") break;
      const key = idKey(candidate.paraId ?? "");
      const firstCut = resolvedCutEdges.get(key)?.first ?? 0;
      const mark = candidate.pPrMark;
      if (
        !(resolvedContents.get(key) ?? candidate.content).every(
          isKeptBoundaryCarrier,
        ) ||
        mark === undefined ||
        !markWasAdded(mark.kind)
      ) {
        suffix = {
          leadingCut: firstCut,
          chainCut: 0,
          source: candidate.content,
        };
        known.set(index, suffix);
        break;
      }
      // An inserted paragraph left empty, or with only the boundaries a
      // rejection keeps (they hold no piece of the cut), can carry part of a
      // cut to a later join.
      const removed =
        op.decision === REVISION_DECISIONS.REJECT && ids.has(mark.info.id);
      const chainCut = removed ? (mark.resolutionJoin ?? 0) : 0;
      visited.push({
        index,
        leadingCut: Math.max(firstCut, chainCut),
        chainCut,
        // Rejecting an empty split exposes the next source piece. A paragraph
        // emptied by this resolution still contributes its original cut.
        source:
          removed && candidate.content.length === 0
            ? undefined
            : candidate.content,
      });
    }
    for (const cuts of visited.reverse()) {
      suffix = {
        leadingCut: Math.max(cuts.leadingCut, suffix.leadingCut),
        chainCut: Math.max(cuts.chainCut, suffix.chainCut),
        source: cuts.source ?? suffix.source,
      };
      known.set(cuts.index, suffix);
    }
    return suffix;
  };
  for (const location of paragraphs) {
    const paragraph = location.paragraph;
    const mark = paragraph.pPrMark;
    // A deleted mark holding a cut holds its inserted break's: an accepted
    // change at its edge retires it as it retires the inserted mark's.
    if (mark === undefined || mark.resolutionJoin === undefined) continue;
    const splitDate = splitDateOf(mark);
    const trailing = acceptedClosedBoundary({
      nodes:
        resolvedContents.get(idKey(paragraph.paraId ?? "")) ??
        panic("Every source paragraph has a resolved content result."),
      edge: "last",
      resolution,
    });
    const list = blockListAt(body.content, location.list);
    const next = list.at(location.index + 1);
    const leading =
      next?.type === "paragraph"
        ? acceptedClosedBoundary({
            nodes:
              resolvedContents.get(idKey(next.paraId ?? "")) ??
              panic("Every following paragraph has a resolved content result."),
            edge: "first",
            resolution,
          })
        : undefined;
    const {
      leadingCut,
      chainCut,
      source: nextContent,
    } = cutsFollowing(list, location.index + 1);
    // Rejoining the split reaches only the levels its source pieces still hold.
    const retiredWithin = (levels: number): number =>
      retiredCutLevels({
        left: paragraph.content,
        right: nextContent,
        depth: levels,
        resolution,
        splitDate,
      });
    let depth = Math.max(
      mark.resolutionJoin - retiredWithin(mark.resolutionJoin),
      resolvedCutEdges.get(idKey(paragraph.paraId ?? ""))?.last ?? 0,
      leadingCut,
    );
    if (trailing !== undefined) depth = Math.min(depth, trailing);
    if (leading !== undefined) depth = Math.min(depth, leading);
    // Where this rejection removes the pieces the cut left at both edges, the
    // cut ends at the shallower of the two depths: no pieces stand on both
    // sides below it to join, as when they were removed earlier.
    const removedTrailing = removedClosedBoundary({
      nodes: paragraph.content,
      edge: "last",
      resolution,
      splitDate,
    });
    const removedLeading = removedClosedBoundary({
      nodes: nextContent,
      edge: "first",
      resolution,
      splitDate,
    });
    // Removed pieces joined to nothing there cut no record themselves: a cut
    // this resolution records past them, on a record beyond, is that
    // record's, and still stands there to join.
    const cutBeyondClosedPieces =
      removedTrailing === 0 &&
      removedLeading === 0 &&
      Math.max(
        resolvedCutEdges.get(idKey(paragraph.paraId ?? ""))?.last ?? 0,
        leadingCut,
      ) > 0;
    if (
      removedTrailing !== undefined &&
      removedLeading !== undefined &&
      !cutBeyondClosedPieces
    )
      depth = Math.min(
        depth,
        removedTrailing - retiredWithin(removedTrailing),
        removedLeading - retiredWithin(removedLeading),
      );
    // A piece an accepted removal takes whole leaves the cut to no record.
    // The levels above it are counted as the cut's are: those this resolution
    // unwraps are levels no more.
    for (const taken of [
      removedPieceBoundary({
        nodes: paragraph.content,
        edge: "last",
        resolution,
      }),
      removedPieceBoundary({ nodes: nextContent, edge: "first", resolution }),
    ])
      if (taken !== undefined)
        depth = Math.min(depth, taken - retiredWithin(taken));
    // The pieces the chain carries the cut to stand beyond the emptied
    // paragraph, so its removed edge does not end that cut.
    if (chainCut > depth) depth = Math.min(chainCut, trailing ?? chainCut);
    // Emptying away the piece the cut left at an edge of a pending break,
    // as an acceptance does, leaves the other piece all the cut keeps; with
    // both gone it joins nothing.
    if (markWasAdded(mark.kind) && depth > 0 && next?.type === "paragraph") {
      const gone = new Set(
        mark.emptiedCutPiece === undefined ? [] : [mark.emptiedCutPiece],
      );
      if (
        emptiesEdgeContainer({
          nodes: paragraph.content,
          edge: "last",
          resolution,
        })
      )
        gone.add("before");
      if (
        emptiesEdgeContainer({ nodes: next.content, edge: "first", resolution })
      )
        gone.add("after");
      if (gone.size === 2) depth = 0;
      else {
        const [side] = gone;
        if (side !== undefined && side !== mark.emptiedCutPiece)
          emptiedCutPieces.set(idKey(paragraph.paraId ?? ""), side);
      }
    }
    if (depth !== mark.resolutionJoin)
      retiredCutDepths.set(idKey(paragraph.paraId ?? ""), depth);
  }
  const keptBreaks = new Set<number>();
  for (const {
    paragraph: { pPrMark: mark },
  } of paragraphs) {
    if (
      mark !== undefined &&
      ids.has(mark.info.id) &&
      markWasAdded(mark.kind) === (op.decision === REVISION_DECISIONS.ACCEPT)
    )
      keptBreaks.add(mark.info.id);
  }
  const followingByList = new Map<
    readonly BlockContent[],
    Map<number, BlockContent | undefined>
  >();
  for (const location of paragraphs) {
    const { paragraph } = location;
    const paraId = paragraph.paraId ?? "";
    const mark = paragraph.pPrMark;
    const markResolved = mark !== undefined && ids.has(mark.info.id);
    const added = mark !== undefined && markWasAdded(mark.kind);
    // A deletion joining past tables pending deletion joins once those
    // deletions and its own are accepted, in any order: accepted first, it
    // waits under the record of a table deletion still pending; a table
    // deletion rejected retires it, the break staying as before.
    // Accepted first, it waits under the author of a table deletion still
    // pending, its own acceptance given (`awaitingTables`), and resolves
    // with those deletions.
    // So does one ending a block content control while the paragraph after
    // the control holds only content pending removal, which accepting
    // empties for the join to take (`awaitsFollower`).
    let awaited:
      | ReturnType<typeof tablesAwaitedByMark>
      | ReturnType<typeof followerAwaitedByMark>;
    if (mark?.kind === "del" && mark.joinsPastTables !== undefined)
      awaited = tablesAwaitedByMark(
        blockListAt(body.content, location.list),
        location.index,
        resolution,
      );
    else if (
      mark !== undefined &&
      !added &&
      (markResolved || mark.awaitsFollower === true)
    )
      awaited = followerAwaitedByMark(body, location, resolution);
    const accepting = op.decision === REVISION_DECISIONS.ACCEPT;
    const keepsBreak =
      awaited?.kind === "retired" || (markResolved && added === accepting);
    const awaitsAcceptance =
      mark !== undefined && isDeferredParagraphJoin(mark);
    const waits =
      markResolved && !keepsBreak && accepting && awaited?.kind === "pending";
    const joinsNow =
      !keepsBreak &&
      (awaited === undefined
        ? markResolved
        : awaited.kind === "clear" &&
          accepting &&
          (markResolved || (awaitsAcceptance && awaited.reached)));
    if (mark !== undefined && joinsNow) {
      let depth = retiredCutDepths.get(idKey(paraId)) ?? mark.resolutionJoin;
      const emptiedPiece =
        emptiedCutPieces.get(idKey(paraId)) ?? mark.emptiedCutPiece;
      const blocks = blockListAt(body.content, location.list);
      // The block the paragraph's joins end at: past paragraphs whose marks
      // this resolution takes too, as resolving them in turn reaches it.
      let following: BlockContent | undefined;
      if (purpose === "markup-view") {
        // Every mark of one run of removed marks ends at the same block:
        // walk each run once.
        const memo = followingByList.get(blocks) ?? new Map();
        followingByList.set(blocks, memo);
        if (memo.has(location.index)) following = memo.get(location.index);
        else {
          const walked = [location.index];
          let at = blockFollower(blocks, location.index);
          while (
            at.block?.type === "paragraph" &&
            at.block.pPrMark !== undefined &&
            ids.has(at.block.pPrMark.info.id) &&
            markWasAdded(at.block.pPrMark.kind) !==
              (op.decision === REVISION_DECISIONS.ACCEPT)
          ) {
            walked.push(at.index);
            at = blockFollower(blocks, at.index);
          }
          following = at.block;
          for (const index of walked) memo.set(index, following);
        }
      }
      const pendingReceiverTableIds =
        following?.type === "table" &&
        authoredTableReceiverIsPending({
          table: following,
          decision: op.decision,
          selected: ids,
        })
          ? new Set(
              storyParagraphs({ content: [following] }).flatMap(
                ({ paragraph: { paraId: receiverId } }) =>
                  receiverId === undefined ? [] : [idKey(receiverId)],
              ),
            )
          : undefined;
      if (
        added &&
        depth !== undefined &&
        op.decision === REVISION_DECISIONS.REJECT
      ) {
        const next = blocks.at(location.index + 1);
        // A deletion can have cut the source run before a later paragraph
        // split. Rejecting its wrapper exposes that source seam at the edge;
        // carry the recorded depth across the removed inserted break.
        depth = Math.max(
          depth,
          resolvedCutEdges.get(idKey(paraId))?.last ?? 0,
          next?.type === "paragraph"
            ? (resolvedCutEdges.get(idKey(next.paraId ?? ""))?.first ?? 0)
            : 0,
        );
      }
      joins.push({
        op,
        story: op.story,
        paraId,
        revisionId: mark.info.id,
        added,
        depth,
        holders,
        ...(pendingReceiverTableIds === undefined
          ? {}
          : { pendingReceiverTableIds }),
        ...(emptiedPiece === undefined ? {} : { emptiedPiece }),
      });
    }
    let review = resolveParagraphReview(paragraph, resolution, keepsBreak);
    if (mark !== undefined && waits && awaited?.kind === "pending") {
      review ??= reviewFieldsOf(paragraph);
      review.pPrMark = {
        ...mark,
        info: { ...awaited.info, id: mark.info.id },
        ...(mark.kind === "del" && mark.joinsPastTables !== undefined
          ? { joinsPastTables: "awaitingTables" as const }
          : { awaitsFollower: true as const }),
      };
    }
    if (
      mark?.takenOverMark !== undefined &&
      keptBreaks.has(mark.takenOverMark) &&
      !keepsBreak
    ) {
      const { takenOverMark: _takenOverMark, ...positional } = mark;
      review ??= reviewFieldsOf(paragraph);
      review.pPrMark = positional;
    }
    const retiredDepth = retiredCutDepths.get(idKey(paraId));
    const emptiedPiece = emptiedCutPieces.get(idKey(paraId));
    if (retiredDepth !== undefined || emptiedPiece !== undefined) {
      const remainingMark =
        review === undefined ? paragraph.pPrMark : review.pPrMark;
      if (remainingMark !== undefined) {
        review ??= reviewFieldsOf(paragraph);
        const { emptiedCutPiece: _gone, ...uncut } = remainingMark;
        review.pPrMark = Object.assign(
          {},
          retiredDepth === 0 ? uncut : remainingMark,
          retiredDepth === undefined ? {} : { resolutionJoin: retiredDepth },
          emptiedPiece === undefined ? {} : { emptiedCutPiece: emptiedPiece },
        );
      }
    }
    if (review !== undefined) {
      inline.push({
        type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
        story: op.story,
        blockId: paraId,
        expected: reviewFieldsOf(paragraph),
        review,
      });
    }
  }

  const materialized = tryMaterializeResolution({
    document,
    story: op.story,
    locations: paragraphs,
    inline,
    join:
      joins.length === 0
        ? { type: "noJoins" }
        : {
            type: "plan",
            prepare: (view) => {
              const ends = new Map(emptiedEnds);
              return planContiguousResolutionJoins({
                document,
                story: op.story,
                ...view,
                joins,
                // On a proven section-free main-list pair, joinOps only
                // needs these adjacent paragraphs. Its receiver is still
                // the real working follower, with its actual review fields.
                planPair: ({ join, first, second }) =>
                  joinOps(
                    {
                      package: {
                        readerCaptures: NO_READER_CAPTURES,
                        document: { content: [first, second] },
                      },
                    },
                    join,
                    ends,
                  ),
              });
            },
          },
    noteReferences,
    receiverEffects,
  });
  if (materialized.type === "materialized") {
    return Result.ok({
      edit: materialized.edit,
      receiverEffects: materialized.receiverEffects,
    });
  }

  const staged = applyOps(document, inline);
  if (staged.isErr()) {
    return Result.err(staged.error);
  }
  const rows = resolveTableRows({
    document: staged.value.document,
    op:
      op.decision === REVISION_DECISIONS.ACCEPT
        ? { ...op, revisionIds: [...ids] }
        : op,
    applyOps,
  });
  if (rows.isErr()) return Result.err(rows.error);
  const removedParagraphs = new Set(rows.value.touched.removed.map(idKey));
  const effects: (DocumentEditEffects & { document?: never })[] = [];
  const record = ({ inverse, touched }: DocumentEdit) => {
    effects.push({ inverse, touched });
  };
  record(staged.value);
  record(rows.value);
  let current = rows.value.document;
  const retireExhaustedComments = (): Result<void, DocumentOpRefusal> => {
    const retired = retireThreads({
      document: current,
      ids: newlyExhaustedCommentIds(
        document,
        current,
        op.decision === REVISION_DECISIONS.ACCEPT
          ? { type: "acceptance" }
          : TAKE_BACK,
      ),
      applyOps,
    });
    if (retired.isErr()) return Result.err(retired.error);
    for (const edit of retired.value.edits) record(edit);
    current = retired.value.document;
    return Result.ok(undefined);
  };
  // Comments whose covered content was already removed by inline or table
  // resolution retire before paragraph-mark joins inspect remaining anchors.
  if (joins.length > 0) {
    const retired = retireExhaustedComments();
    if (retired.isErr()) return Result.err(retired.error);
  }
  const ranInto = new Set<string>();
  // Marks normally resolve last to first. A keep-first mark that took over a
  // later mark is the exception: its join must happen first, as resolving it
  // in a separate operation does. The absorbed paragraph then retargets the
  // later join to the survivor carrying its mark and review fields.
  const reversedJoins = joins.toReversed();
  const joinById = new Map(joins.map((join) => [idKey(join.paraId), join]));
  const joinByRevision = new Map(joins.map((join) => [join.revisionId, join]));
  const prerequisites = new Map<number, JoinPlan[]>();
  const before = (join: JoinPlan, later: number) => {
    const earlier = prerequisites.get(later);
    if (earlier === undefined) prerequisites.set(later, [join]);
    else earlier.push(join);
  };
  const takenOver = new Map(
    paragraphs.flatMap(({ paragraph: { pPrMark } }) =>
      pPrMark?.takenOverMark === undefined
        ? []
        : [[pPrMark.info.id, pPrMark.takenOverMark] as const],
    ),
  );
  for (const join of reversedJoins) {
    const target = takenOver.get(join.revisionId);
    if (target !== undefined) before(join, target);
  }
  // Rejoin a split half before resolving its source paragraph's original
  // mark. A later keep-first split can have moved that mark to another
  // paragraph. Its takeover joins first, then the half, then the source mark.
  for (const { paragraph, list, index } of paragraphs) {
    const half = joinById.get(idKey(paragraph.paraId ?? ""));
    if (
      half === undefined ||
      !half.added ||
      half.depth === undefined ||
      paragraph.pPrMark?.survivor === "first"
    )
      continue;
    const source = blockListAt(body.content, list).at(index + 1);
    if (source?.type !== "paragraph") continue;
    const sourceJoin = joinById.get(idKey(source.paraId ?? ""));
    if (sourceJoin === undefined) continue;
    const target = takenOver.get(sourceJoin.revisionId);
    const original =
      target === undefined ? sourceJoin : joinByRevision.get(target);
    if (original !== undefined && original.depth === undefined)
      before(half, original.revisionId);
  }
  const orderedJoins: JoinPlan[] = [];
  const ordered = new Set<JoinPlan>();
  const ordering = new Set<JoinPlan>();
  const orderJoin = (join: JoinPlan): void => {
    if (ordered.has(join)) return;
    if (ordering.has(join)) panic("Paragraph-mark join orders are acyclic.");
    ordering.add(join);
    for (const earlier of prerequisites.get(join.revisionId) ?? [])
      orderJoin(earlier);
    ordering.delete(join);
    ordered.add(join);
    orderedJoins.push(join);
  };
  for (const join of reversedJoins) orderJoin(join);
  const joinsBefore = new Set(orderedJoins.map(({ paraId }) => idKey(paraId)));
  const rejoined = new Map(resolution.rejoined);
  const controlEnds: string[] = [];
  const vacated = new Set<string>();
  for (const [joinIndex, join] of orderedJoins.entries()) {
    joinsBefore.delete(idKey(join.paraId));
    if (removedParagraphs.has(idKey(join.paraId))) continue;
    const unsectioned = dropAddedSection({ document: current, join, applyOps });
    if (unsectioned.isErr()) return Result.err(unsectioned.error);
    if (unsectioned.value !== undefined) {
      record(unsectioned.value);
      current = unsectioned.value.document;
    }
    const planned = joinOps(
      current,
      join,
      emptiedEnds,
      ranInto,
      joinsBefore,
      rejoined,
      vacated,
    );
    if (planned.isErr()) {
      return Result.err(planned.error);
    }
    const { holdsInsertions } = planned.value;
    if (
      holdsInsertions !== undefined &&
      findStoryParagraph(
        storyBody(current, op.story),
        holdsInsertions,
      )?.paragraph.content.every(isKeptBoundaryCarrier)
    )
      vacated.add(idKey(holdsInsertions));
    receiverEffects.push(...planned.value.receiverEffects);
    for (const effect of planned.value.receiverEffects)
      if (effect.type === "table-run-in" || effect.type === "block-run-in")
        ranInto.add(idKey(effect.receiver.paraId ?? ""));
    const joined = applyOps(current, planned.value.ops);
    if (joined.isErr()) {
      return Result.err(joined.error);
    }
    const absorbing = withAbsorptions(
      joined.value,
      joinSurvivor(joined.value, join.paraId, planned.value.receiverEffects),
    );
    record(absorbing);
    current = joined.value.document;
    // A paragraph ending a control that an earlier one now absorbs (a join
    // keeping the first) hands the control's end to that survivor.
    for (const { absorbed, survivor } of absorbing.touched.absorbed ?? []) {
      const absorbedKey = idKey(absorbed);
      const survivorKey = idKey(survivor);
      for (const pending of orderedJoins.slice(joinIndex + 1))
        if (idKey(pending.paraId) === absorbedKey) pending.paraId = survivor;
      if (joinsBefore.delete(absorbedKey)) joinsBefore.add(survivorKey);
      for (const [index, end] of controlEnds.entries())
        if (idKey(end) === absorbedKey) controlEnds[index] = survivor;
      if (holders.has(absorbedKey)) holders.add(survivorKey);
    }
    if (planned.value.endsControl !== undefined)
      controlEnds.push(planned.value.endsControl);
    if (planned.value.holdsInsertions !== undefined)
      holders.add(idKey(planned.value.holdsInsertions));
  }
  for (const paraId of controlEnds) {
    const absorbed = absorbControlFollower({
      document: current,
      story: op.story,
      paraId,
      applyOps,
    });
    if (absorbed.isErr()) return Result.err(absorbed.error);
    if (absorbed.value === undefined) continue;
    const { edit, receiver } = absorbed.value;
    receiverEffects.push({ type: "paragraph-join", receiver });
    record(withAbsorptions(edit, paraId));
    current = edit.document;
  }
  for (const paraId of holders) {
    const removed = removeEmptiedHolder({
      document: current,
      story: op.story,
      paraId,
      applyOps,
    });
    if (removed.isErr()) return Result.err(removed.error);
    if (removed.value === undefined) continue;
    record(removed.value);
    current = removed.value.document;
  }
  // Kept cuts are settled where the joins and removals leave each marker, so
  // a cut waits on the same pending changes whichever order brought the
  // pieces together, and on a pending mark only where a paragraph follows it.
  if ([...resolvedContents.values()].some(holdsKeptCut)) {
    const settledCuts = settledParagraphKeptCuts(
      storyBody(current, op.story),
    ).map(({ paragraph, content }) => ({
      type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
      story: op.story,
      blockId: paragraph.paraId ?? "",
      expected: paragraph.content,
      content: asParagraphContent(content),
    }));
    if (settledCuts.length > 0) {
      const settled = applyOps(current, settledCuts);
      if (settled.isErr()) return Result.err(settled.error);
      record(settled.value);
      current = settled.value.document;
    }
  }
  // Notes whose last reference went are removed first: a comment anchored in
  // one of them is then exhausted too and retires below.
  const orphaned = orphanedNoteReferences(current, noteReferences);
  if (orphaned.length > 0) {
    const footnotes = new Set(
      orphaned.filter(({ kind }) => kind === "footnote").map(({ id }) => id),
    );
    const endnotes = new Set(
      orphaned.filter(({ kind }) => kind === "endnote").map(({ id }) => id),
    );
    const packageParts = { ...current.package };
    const removesAddedFootnote = orphaned.some(
      ({ kind, added }) => kind === "footnote" && added,
    );
    const removesAddedEndnote = orphaned.some(
      ({ kind, added }) => kind === "endnote" && added,
    );
    if (footnotes.size > 0 && packageParts.footnotes !== undefined) {
      packageParts.footnotes = packageParts.footnotes.filter(
        ({ id }) => !footnotes.has(id),
      );
      if (packageParts.footnotes.length === 0 && removesAddedFootnote)
        delete packageParts.footnotes;
    }
    if (endnotes.size > 0 && packageParts.endnotes !== undefined) {
      packageParts.endnotes = packageParts.endnotes.filter(
        ({ id }) => !endnotes.has(id),
      );
      if (packageParts.endnotes.length === 0 && removesAddedEndnote)
        delete packageParts.endnotes;
    }
    const removed = replaceNoteParts({
      document: current,
      parts: packageParts,
      op,
      applyOps,
    });
    if (removed.isErr()) return Result.err(removed.error);
    record(removed.value);
    current = removed.value.document;
  }
  // A note whose reference is back gets back the text deleted with it.
  if (rejectedNoteReferences.restored.size > 0) {
    const liveAfter = liveNoteReferenceKeys(
      storyParagraphs(storyBody(current, op.story)),
    );
    for (const [key, reference] of rejectedNoteReferences.restored) {
      if (!liveAfter.has(key)) continue;
      const noteBody = findStoryBody(current, reference.story);
      if (noteBody === undefined) continue;
      const revisionIds = noteDeletionRevisionIds(noteBody, reference);
      if (revisionIds.length === 0) continue;
      const restored = applyOps(current, [
        {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: reference.story,
          revisionIds,
          decision: REVISION_DECISIONS.REJECT,
        },
      ]);
      if (restored.isErr()) return Result.err(restored.error);
      record(restored.value);
      current = restored.value.document;
    }
  }
  const retired = retireExhaustedComments();
  if (retired.isErr()) return Result.err(retired.error);
  const edit = combineEditEffects(current, effects);
  if (orphaned.length > 0) {
    const { absorbed } = edit.touched;
    edit.touched = {
      ...storyLifecycleTouched({ before: document, after: current }),
      ...(absorbed === undefined ? {} : { absorbed }),
    };
  }
  const absorbedRevisions = rejoinedRevisions({
    rejoined,
    present: storyIdentityKeys(current, op.story),
  });
  if (absorbedRevisions.length > 0)
    edit.touched = { ...edit.touched, absorbedRevisions };
  return Result.ok({ edit, receiverEffects });
};

type RejoinedRevisionsOptions = {
  /** Ids seam joins retired, each with the id of the piece it merged into. */
  rejoined: ReadonlyMap<number, number>;
  /** The identity keys the resolved story holds. */
  present: ReadonlySet<string>;
};

/**
 * Each change a resolution's joins retired, with the change that holds its
 * content in the end: a piece merged into one a later join merged on names
 * the last. A retired id the story still holds, or one whose survivor it
 * does not, was no absorption.
 */
const rejoinedRevisions = ({
  rejoined,
  present,
}: RejoinedRevisionsOptions): RevisionAbsorption[] => {
  const holds = (id: number) =>
    present.has(slotKey({ space: IDENTITY_SPACES.REVISION, id }));
  const absorptions: RevisionAbsorption[] = [];
  for (const absorbed of rejoined.keys()) {
    let survivor = absorbed;
    for (let next = rejoined.get(survivor); next !== undefined;) {
      survivor = next;
      next = rejoined.get(survivor);
    }
    if (!holds(absorbed) && holds(survivor))
      absorptions.push({ absorbed, survivor });
  }
  return absorptions;
};

/** Source coordinates of the inline text a resolved view omitted. */
export type IndependentMarkupParagraph = {
  index: number;
  sourceLength: number;
  omitted: readonly { from: number; to: number }[];
};

/**
 * Resolve an independent text story with the same inline planner. With no
 * structural records, anchors or cut provenance, a paragraph's resolution
 * cannot change the next one. A view can keep every unchanged block and skip
 * building write operations and inverses for the parallel replacements.
 */
export const resolveIndependentTextParagraphs = (
  body: DocumentBody,
  decision: RevisionDecision,
):
  | { body: DocumentBody; changes: readonly IndependentMarkupParagraph[] }
  | undefined => {
  if ((body.finalSectionProperties?.propertyChanges?.length ?? 0) > 0)
    return undefined;
  const revised: {
    paragraph: Paragraph;
    ids: Set<number>;
    change: IndependentMarkupParagraph;
  }[] = [];
  const plainRunWidth = (node: TrackedRunContent): number => {
    if (node.type !== "run" || (node.propertyChanges?.length ?? 0) > 0)
      return 0;
    let width = 0;
    for (const leaf of node.content) {
      if (leaf.type !== "text" || leaf.text.length === 0) return 0;
      width += leaf.text.length;
    }
    return width;
  };
  for (const [index, paragraph] of body.content.entries()) {
    if (
      paragraph.type !== "paragraph" ||
      paragraph.reviewCarrier !== undefined ||
      paragraph.pPrMark !== undefined ||
      paragraph.markPropertyChange !== undefined ||
      (paragraph.propertyChanges?.length ?? 0) > 0 ||
      (paragraph.sectionProperties?.propertyChanges?.length ?? 0) > 0
    )
      return undefined;
    let ids: Set<number> | undefined;
    let omitted: IndependentMarkupParagraph["omitted"][number][] | undefined;
    let sourceLength = 0;
    for (const inline of paragraph.content) {
      if (inline.type === "run") {
        const width = plainRunWidth(inline);
        if (width === 0) return undefined;
        sourceLength += width;
        continue;
      }
      if (
        (inline.type !== "insertion" && inline.type !== "deletion") ||
        inline.resolutionJoins !== undefined ||
        !isRevisionId(inline.info.id) ||
        inline.content.length === 0
      )
        return undefined;
      const from = sourceLength;
      for (const run of inline.content) {
        const width = plainRunWidth(run);
        if (width === 0) return undefined;
        sourceLength += width;
      }
      if (removesContent(inline, decision))
        (omitted ??= []).push({ from, to: sourceLength });
      (ids ??= new Set()).add(inline.info.id);
    }
    if (ids !== undefined)
      revised.push({
        paragraph,
        ids,
        change: { index, sourceLength, omitted: omitted ?? [] },
      });
  }
  if (revised.length === 0) return { body, changes: [] };
  const content = [...body.content];
  for (const { paragraph, ids, change } of revised) {
    const resolved = resolveList({
      nodes: paragraph.content,
      resolution: createResolution(ids, decision),
      path: [],
    });
    const resolvedContent = asParagraphContent(resolved.nodes);
    // The ordinary resolver validates replaced text. A view of malformed
    // imported text must get the same refusal and keep the authored story.
    if (textsIn(resolvedContent).some(hasIllegalXmlCharacters))
      return undefined;
    const target = { ...paragraph, content: resolvedContent };
    transferParagraphPropertySnapshot({ source: paragraph, target });
    content[change.index] = target;
  }
  return {
    body: withBodyContent(body, content),
    changes: revised.map(({ change }) => change),
  };
};

export const resolveRevision = (
  options: RevisionResolutionPlanOptions,
): Result<DocumentEdit, DocumentOpRefusal> =>
  planRevisionResolution(options).map(({ edit }) => edit);
