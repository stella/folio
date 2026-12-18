/** Tracked replacement fragments share deletion's validation and physical-id pool. */
import { panic, Result } from "better-result";

import type {
  Document,
  DocumentBody,
  Paragraph,
  TrackedChangeInfo,
} from "../model/document";
import { isPreservedClosingAnnotationMarker } from "../xml/preservedAnnotationMarkers";
import { storyBody, storyParagraphs } from "./blocks";
import {
  commentExhaustionCheck,
  commentsRetiredOnceAccepted,
  coveredCommentIds,
  gapOutsideExhaustedComments,
  newlyExhaustedCommentIds,
} from "./comments";
import { identityKeysIn, type IdentitySlot, idKey, slotKey } from "./ids";
import { gapAfterInserted } from "./inline";
import {
  asParagraphContent,
  caretGapOf,
  childNodes,
  compareGaps,
  defaultInsertionGap,
  type Gap,
  type InlineNode,
  isCommentAnchor,
  isParagraphContent,
  leafSpans,
  rebuildNode,
  sameOwnFields,
  spanningRecords,
  zeroWidthLeavesAt,
} from "./leaves";
import { itemBefore } from "./listItems";
import { isClosingMarker, paragraphLength } from "./offsets";
import { findLastStoryParagraph, findStoryParagraph } from "./paragraphLocator";
import {
  appendTrackedDeletion,
  createTrackedPlan,
  type PlanTrackedDeletionOptions,
  selectedParagraphRuns,
} from "./plan";
import { DOCUMENT_OP_REFUSAL_REASONS, DocumentOpRefusal } from "./refusal";
import { isRemovedRevisionNode } from "./review";
import {
  isOwnRecord,
  isSameAuthorRecord,
  type RevisionOwner,
} from "./revisionOwner";
import { identitySlots } from "./slots";
import {
  type DeleteRangeOp,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type InlineSlice,
  type OpStory,
  type ReplaceInlineOp,
  type RevisionStamp,
  type SetSectionEndpointOp,
  SPLIT_HALVES,
  type TextPosition,
} from "./types";

type RetainedEnclosing = NonNullable<
  NonNullable<Extract<InlineNode, { type: "deletion" }>["resolutionJoins"]>
>["retainedEnclosing"];

const rangeParagraph = (body: DocumentBody, blockId: string) =>
  blockId === ""
    ? storyParagraphs(body).find(
        ({ paragraph }) => (paragraph.paraId ?? "") === "",
      )
    : findStoryParagraph(body, blockId);

type RangeEndAfterDeletionOptions = {
  before: Document;
  after: Document;
  from: TextPosition;
  to: TextPosition;
  /** Text goes there, tracked by `owner` or, without one, directly. */
  placesText?: { owner?: RevisionOwner };
};

/**
 * Where a text replacement leaves the comment anchors it reaches. The direct
 * edit and the accepted suggestion give the same answer, so a comment's fate
 * never depends on the mode:
 *
 * - A comment marker (range start, range end or reference) inside the
 *   replaced stretch is not deleted with the words. It stays, in its order,
 *   and the new words follow it (this gap). A comment straddling an edge
 *   keeps its outer marker: one ending inside now ends where the new words
 *   start, one starting inside now covers the new words and the rest of its
 *   own.
 * - A ranged comment whose every word went has nothing left to cover, and
 *   its thread goes, replies included, directly and once the suggestion is
 *   accepted (`newlyExhaustedCommentIds`). A point comment, or a range that
 *   covered nothing before, keeps its thread and stands where the new words
 *   start.
 * - The new words go past the ends of comments the range reached
 *   (`pastEndedComments`), in the document its author's edits leave once
 *   accepted: a tracked replacement reads its author's struck words as gone,
 *   so it places its words where the same edits made directly place them,
 *   and a comment keeps or loses the new words alike in both modes. Another
 *   author's struck words stand: their deletion is resolved on its own.
 * - A range opening before the replaced words, in their paragraph, that
 *   keeps no other content takes none of the new words: they go before its
 *   opening, and its comment retires with the words. What it keeps is read
 *   in the author's accepted view: only their own deletions are gone, and
 *   another author's struck words keep the range until that deletion is
 *   resolved. A range opening among
 *   the replaced words keeps its marker before the new words, as above; if
 *   it stays open past them, a range opening before it takes the new words
 *   too, as it does when its opening stands in a range that held nothing:
 *   the new words do not go back into that range, which rejecting them
 *   would leave empty and retire. The paragraph mark alone keeps no range.
 * - Tracked, the struck words keep every marker among them
 *   (`replacementDeletionSegments` ends a stretch at each), so rejecting
 *   restores each anchor exactly and accepting leaves the direct result.
 * - A replacement across paragraphs joins them: the markers of every
 *   paragraph it reaches gather, in order, before the new words.
 *
 * The gap just after a range deletion, where what replaces the range goes:
 * after the struck content in a redline, and after whatever a deletion keeps
 * in place, so that accepting a tracked replacement gives the direct one.
 * A range across containers is replaced in its first paragraph run, at that
 * run's end. Content after the range's end is untouched by the deletion, so
 * the gap is found by its distance from the end of the paragraph now holding
 * that content; joins may have moved it into an earlier paragraph of the run.
 * `after` may also hold content inserted at the gap; the gap then follows it.
 */
export const rangeEndAfterDeletion = ({
  before,
  after,
  from,
  to,
  placesText,
}: RangeEndAfterDeletionOptions): TextPosition => {
  const runs = selectedParagraphRuns(before, from, to);
  if (runs.isErr())
    panic("A successful range deletion must have its input paragraphs.");
  const run = runs.value.at(0) ?? [];
  const source = run.at(-1)?.paragraph;
  if (source === undefined)
    panic("A successful range deletion must select a paragraph.");
  const sourceLength = paragraphLength(source);
  // A range that selects nothing is a caret, at the gap its ends name.
  const caretAt =
    idKey(from.blockId) === idKey(to.blockId)
      ? caretGapOf(source.content, from, to)
      : undefined;
  const caret = caretAt !== undefined;
  const end =
    idKey(source.paraId ?? "") === idKey(to.blockId)
      ? (caretAt ?? {
          offset: to.offset,
          zeroWidthBefore: to.zeroWidthBefore ?? 0,
        })
      : {
          offset: sourceLength,
          zeroWidthBefore: zeroWidthLeavesAt(source.content, sourceLength)
            .length,
        };
  const body = storyBody(after, from.story);
  let holder: Paragraph | undefined;
  let target: Paragraph | undefined;
  let checkedUnnamed = false;
  for (let index = run.length - 1; index >= 0; index -= 1) {
    const candidate = run.at(index)?.paragraph;
    if (candidate === undefined) continue;
    const key = idKey(candidate.paraId ?? "");
    // The old story map kept the last physical occurrence, including unnamed
    // paragraphs and duplicate IDs. The locator preserves that order for IDs.
    if (key === "") {
      if (checkedUnnamed) continue;
      checkedUnnamed = true;
      target = storyParagraphs(body).findLast(
        ({ paragraph }) => (paragraph.paraId ?? "") === "",
      )?.paragraph;
    } else {
      target = findLastStoryParagraph(body, key)?.paragraph;
    }
    if (target !== undefined) {
      holder = candidate;
      break;
    }
  }
  if (holder === undefined || target === undefined)
    panic("A successful range deletion must retain a selected paragraph.");
  const offset = paragraphLength(target) - (sourceLength - end.offset);
  const following =
    zeroWidthLeavesAt(source.content, end.offset).length - end.zeroWidthBefore;
  const zeroWidthBefore =
    zeroWidthLeavesAt(target.content, offset).length - following;
  const gap = { offset, zeroWidthBefore };
  if (caret)
    return { story: from.story, blockId: holder.paraId ?? to.blockId, ...gap };
  const owner = placesText?.owner;
  const isGone = (info: TrackedChangeInfo) =>
    owner !== undefined && isSameAuthorRecord(info, owner);
  const ownView =
    owner === undefined ? undefined : acceptedViewOf(before, isGone);
  if (placesText !== undefined && idKey(from.blockId) === idKey(to.blockId)) {
    // Ranges opening before the replaced words (see the doc comment), from
    // where the deletion starts: an unstated gap begins past every marker.
    const start = {
      offset: from.offset,
      zeroWidthBefore:
        from.zeroWidthBefore ??
        zeroWidthLeavesAt(source.content, from.offset).length,
    };
    const opensBefore = new Set(
      leafSpans(source.content).flatMap(({ node, before: opening }) =>
        node.type === "commentRangeStart" && compareGaps(opening, start) < 0
          ? [node.id]
          : [],
      ),
    );
    // The document-wide coverage scan runs only for a range opening before.
    let covered: ReadonlySet<number> | undefined;
    const passed = pastEndedComments(target.content, gap, ownView);
    const placed = gapOutsideExhaustedComments({
      document: after,
      empties: (id) => {
        if (!opensBefore.has(id)) return false;
        covered ??= coveredCommentIds(before, {
          view: "unstruck",
          isStruck: (node) => isRemovedRevisionNode(node) && isGone(node.info),
        });
        return covered.has(id);
      },
      story: from.story,
      paragraph: target,
      gap: passed,
      from: start,
      isGone,
    });
    // A range opening among the replaced words and still open past them
    // keeps its marker before the new words, so they stay past its opening.
    // Nor do they go back into a range that held nothing: rejecting them
    // would then leave it exhausted, and its comment would retire.
    const ended = new Set<number>();
    for (const { node, before: at } of leafSpans(target.content)) {
      if (compareGaps(at, passed) >= 0) break;
      if (node.type === "commentRangeEnd") ended.add(node.id);
    }
    let heldNothing: ((id: number) => boolean) | undefined;
    const openedPastPlaced = new Set<number>();
    let staysPast = false;
    for (const { node, before: at } of leafSpans(target.content)) {
      if (compareGaps(at, passed) >= 0) break;
      if (compareGaps(at, placed) < 0) continue;
      if (node.type === "commentRangeStart") {
        openedPastPlaced.add(node.id);
        if (
          !opensBefore.has(node.id) &&
          !ended.has(node.id) &&
          ownView?.isRetired(node.id) !== true
        )
          staysPast = true;
      }
      if (node.type === "commentRangeEnd" && !openedPastPlaced.has(node.id)) {
        heldNothing ??= commentExhaustionCheck(before);
        if (heldNothing(node.id)) staysPast = true;
      }
    }
    return {
      story: from.story,
      blockId: holder.paraId ?? to.blockId,
      ...(staysPast ? passed : placed),
    };
  }
  return {
    story: from.story,
    blockId: holder.paraId ?? to.blockId,
    ...pastEndedComments(target.content, gap, ownView),
  };
};

/**
 * A paragraph as accepting its author's edits leaves it: their deletions
 * (`isGone`) and the markers of the comments that retires (`isRetired`) gone.
 */
export type AcceptedView = {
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
 * Where what replaces a range goes among the zero-width leaves at the gap:
 * past the ends of comments the range reached, so the new words never extend
 * a comment whose end the range took, and past the ends of other ranges
 * standing before such a comment end, including references interleaved with
 * those ends. A deletion that merged with an earlier one can span the gap.
 * Pass its remaining text too, while keeping independent deletions in place.
 * A comment starting at the gap keeps the new words, as it does when
 * a tracked replacement is accepted. The new words continue the containers
 * the range's text stood in across the ends they pass (see `continuation`).
 * Given a `view`, its struck words are passed over as absent, and the
 * markers of comments it retires never stop the passing.
 */
export const pastEndedComments = (
  content: readonly InlineNode[],
  gap: Gap,
  view?: AcceptedView,
): Gap => {
  // The view's struck words are absent; the markers of comments it retires
  // stand, as ranges the new words keep out of.
  const spans = leafSpans(content).filter(
    ({ ancestors }) =>
      view === undefined ||
      !ancestors.some(
        (record) => isRemovedRevisionNode(record) && view.isGone(record.info),
      ),
  );
  const retired = (node: InlineNode) =>
    view !== undefined && isCommentAnchor(node) && view.isRetired(node.id);
  const first = spans.findIndex(({ after }) => compareGaps(after, gap) > 0);
  if (first === -1) return gap;
  const right = spans.at(first);
  const left =
    right !== undefined && compareGaps(right.before, gap) < 0
      ? right
      : itemBefore(spans, first);
  const folded = right?.ancestors.find(
    (node) => isRemovedRevisionNode(node) && left?.ancestors.includes(node),
  );
  let passed = gap;
  for (let index = first; index < spans.length; index += 1) {
    const span = spans[index];
    if (span === undefined) break;
    const { node, ancestors } = span;
    if (node.type === "commentRangeEnd") passed = span.after;
    else if (retired(node)) continue;
    else if (folded !== undefined && ancestors.includes(folded)) continue;
    else if (!isParagraphContent(node)) break;
    else if (
      node.type !== "commentReference" &&
      !isClosingMarker(node) &&
      !(
        node.type === "preservedInline" &&
        isPreservedClosingAnnotationMarker(node)
      )
    )
      break;
  }
  return passed;
};

/**
 * A range replacement fragment: newly identified paragraphs before its last
 * paragraph, and the inline tail inserted into the retained original paragraph.
 * Each new paragraph's own fields apply to it, including when it takes the
 * source prefix. The last fragment keeps the original survivor's identity.
 * Closed inline slices are required. Imported review and content-control ids
 * must already be distinct from destination identities. A paragraph carrying
 * a section break ends a section once its inserted mark is accepted.
 */
export type PlanTrackedReplaceOptions = PlanTrackedDeletionOptions & {
  /** How the deletion carrying the edit's own id is recorded, when not as `revision`. */
  deletionRevision?: RevisionStamp;
  sourceContainerPolicy: "join" | "separate";
  seamPolicy?: Extract<DocumentOp, { type: "insertContent" }>["seamPolicy"];
  replacement: {
    paragraphs: readonly Paragraph[];
    tail: InlineSlice;
  };
};

type PlanTrackedReplacementOptions = PlanTrackedReplaceOptions & {
  cuts?: readonly TextPosition[];
  retainedControlInsertion?: { at: TextPosition; slice: InlineSlice };
  retainControls?: {
    ranges: readonly { start: TextPosition; end: TextPosition }[];
    moveInside: (options: {
      document: Document;
      start: TextPosition;
      operations: readonly DocumentOp[];
    }) => ReplaceInlineOp | undefined;
  };
};

/** Owned comment anchors outside the replaced text, newest first. */
const retiredAnchorsOutsideRange = (
  document: Document,
  from: TextPosition,
  to: TextPosition,
  ids: readonly number[],
): DeleteRangeOp[] => {
  if (ids.length === 0) return [];
  const owned = new Set(ids);
  const paragraphs = storyParagraphs(storyBody(document, from.story));
  const first = paragraphs.findIndex(
    ({ paragraph }) => idKey(paragraph.paraId ?? "") === idKey(from.blockId),
  );
  const last = paragraphs.findIndex(
    ({ paragraph }) => idKey(paragraph.paraId ?? "") === idKey(to.blockId),
  );
  if (first < 0 || last < first) return [];
  const fromGap = {
    offset: from.offset,
    zeroWidthBefore: from.zeroWidthBefore ?? 0,
  };
  const toGap = { offset: to.offset, zeroWidthBefore: to.zeroWidthBefore ?? 0 };
  return paragraphs
    .flatMap(({ paragraph }, index) =>
      leafSpans(paragraph.content).flatMap(({ node, before, after }) => {
        if (!isCommentAnchor(node) || !owned.has(node.id)) return [];
        const selected =
          index >= first &&
          index <= last &&
          (index !== first || compareGaps(fromGap, before) <= 0) &&
          (index !== last || compareGaps(after, toGap) <= 0);
        return selected
          ? []
          : [
              {
                type: DOCUMENT_OP_TYPES.DELETE_RANGE,
                from: {
                  story: from.story,
                  blockId: paragraph.paraId ?? "",
                  ...before,
                },
                to: {
                  story: from.story,
                  blockId: paragraph.paraId ?? "",
                  ...after,
                },
                deletesCommentAnchors: [node.id],
              } as const,
            ];
      }),
    )
    .toReversed();
};

/**
 * Plan the replacement with its deletion cut at the supplied source gaps.
 * Every piece draws revision ids from the same pool.
 */
export const planTrackedReplacement = (
  document: Document,
  options: PlanTrackedReplacementOptions,
): Result<DocumentOp[], DocumentOpRefusal> => {
  const { replacement, from, revision, newIds, cuts = [] } = options;
  const to = options.to;
  const deletesOnlyInlineRecords =
    replacement.paragraphs.length === 0 &&
    replacement.tail.content.length === 0 &&
    idKey(from.blockId) === idKey(to.blockId) &&
    from.offset === to.offset;
  const refuse = (message: string, reason: DocumentOpRefusal["reason"]) =>
    Result.err(
      new DocumentOpRefusal({
        reason,
        message,
        opType: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      }),
    );
  if (replacement.tail.openStart !== 0 || replacement.tail.openEnd !== 0) {
    return refuse(
      "Tracked replacement requires a closed tail slice.",
      DOCUMENT_OP_REFUSAL_REASONS.INVALID_OPERATION,
    );
  }
  const plan = createTrackedPlan({
    document,
    revision,
    newIds,
    ...(options.deletionRevision === undefined
      ? {}
      : { deletionRevision: options.deletionRevision }),
  });
  const edges = [from, ...cuts, options.to];
  const sameGap = (left: TextPosition, right: TextPosition) =>
    left.offset === right.offset &&
    (left.zeroWidthBefore ?? 0) === (right.zeroWidthBefore ?? 0);
  const pieces = [];
  for (let index = edges.length - 1; index > 0; index -= 1) {
    const start = itemBefore(edges, index);
    const end = edges.at(index);
    if (start === undefined || end === undefined)
      panic("A replacement deletion has both endpoints.");
    const retainsControl =
      options.retainControls?.ranges.some(
        (range) => sameGap(start, range.start) && sameGap(end, range.end),
      ) === true;
    pieces.push({ start, end, retainsControl });
  }
  // Move the control's deletion inside it before the neighbouring pieces
  // can join its record. These pieces only stage tracked deletions, so the
  // following source positions are unchanged.
  for (const { start, end, retainsControl } of pieces.toSorted(
    (left, right) => Number(right.retainsControl) - Number(left.retainsControl),
  )) {
    const operationStart = plan.ops.length;
    const deleted = appendTrackedDeletion({
      document: plan.document(),
      options: { ...options, from: start, to: end },
      plan,
      ...(deletesOnlyInlineRecords ? { recordsLoneEmptyContainers: true } : {}),
    });
    if (deleted.isErr()) return Result.err(deleted.error);
    if (!retainsControl) continue;
    const move = options.retainControls?.moveInside({
      document: plan.document(),
      start,
      operations: plan.ops.slice(operationStart),
    });
    if (move !== undefined) {
      const moved = plan.append(move);
      if (moved.isErr()) return Result.err(moved.error);
    }
  }
  for (const anchor of retiredAnchorsOutsideRange(
    document,
    from,
    to,
    options.retireCommentIds ?? [],
  )) {
    const deleted = plan.append({ ...anchor, revision });
    if (deleted.isErr()) return Result.err(deleted.error);
  }
  if (
    options.sourceContainerPolicy === "separate" &&
    (replacement.tail.content.length > 0 ||
      replacement.paragraphs.some((paragraph) => paragraph.content.length > 0))
  ) {
    const deletionIds = new Set(
      plan.ops.flatMap((op) =>
        op.type === DOCUMENT_OP_TYPES.DELETE_RANGE && op.revision !== undefined
          ? [op.revision.id]
          : [],
      ),
    );
    const deletionBlocks = new Set(
      plan.ops.flatMap((op) => {
        if (op.type === DOCUMENT_OP_TYPES.DELETE_RANGE)
          return [idKey(op.from.blockId)];
        if (op.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS)
          return [idKey(op.nextBlockId)];
        return [];
      }),
    );
    const breakRemovedSeam = (node: InlineNode): InlineNode => {
      let next = node;
      if (
        node.type === "deletion" &&
        deletionIds.has(node.info.id) &&
        node.resolutionJoins !== undefined &&
        node.resolutionJoins.remove > 0
      ) {
        next = Object.assign({}, node, {
          resolutionJoins: Object.assign({}, node.resolutionJoins, {
            remove: 0,
          }),
        });
      }
      const children = childNodes(next);
      if (children === undefined) return next;
      const changed = children.map(breakRemovedSeam);
      return changed.every((child, index) => child === children[index])
        ? next
        : rebuildNode(next, changed);
    };
    // The new authored payload separates the source's two cut pieces.
    // Removing this deletion must retain its identity transfers without
    // joining the payload to the retained suffix.
    for (const { paragraph } of storyParagraphs(
      storyBody(plan.document(), from.story),
    )) {
      if (!deletionBlocks.has(idKey(paragraph.paraId ?? ""))) continue;
      const content = paragraph.content.map(breakRemovedSeam);
      if (content.every((node, index) => node === paragraph.content[index]))
        continue;
      const patched = plan.append({
        type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
        story: from.story,
        blockId: paragraph.paraId ?? "",
        expected: paragraph.content,
        content: asParagraphContent(content),
      });
      if (patched.isErr()) return Result.err(patched.error);
    }
  }
  // Tracking leaves selected content in place. The replacement follows it, as
  // the struck words come first in a redline; splitting moves the old mark to
  // the original half.
  let at = rangeEndAfterDeletion({
    before: document,
    after: plan.document(),
    from,
    to: options.to,
    ...(replacement.paragraphs.length > 0 || replacement.tail.content.length > 0
      ? { placesText: { owner: options.revision } }
      : {}),
  });
  const sectionBreaks: SetSectionEndpointOp[] = [];
  for (const paragraph of replacement.paragraphs) {
    const sourceBlockId = at.blockId;
    const source = rangeParagraph(
      storyBody(plan.document(), from.story),
      sourceBlockId,
    );
    if (source === undefined)
      return refuse(
        "The replacement's source paragraph does not exist.",
        DOCUMENT_OP_REFUSAL_REASONS.BLOCK_NOT_FOUND,
      );
    const gap =
      at.zeroWidthBefore === undefined
        ? defaultInsertionGap(source.paragraph.content, at.offset)
        : { offset: at.offset, zeroWidthBefore: at.zeroWidthBefore };
    const end = gapAfterInserted(gap, paragraph.content);
    if (paragraph.content.length > 0) {
      const inserted = plan.append({
        type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
        at,
        slice: { content: paragraph.content, openStart: 0, openEnd: 0 },
        ...(options.seamPolicy === undefined
          ? {}
          : { seamPolicy: options.seamPolicy }),
        revision,
      });
      if (inserted.isErr()) return Result.err(inserted.error);
    }
    const {
      type: _type,
      paraId,
      content: _content,
      sectionProperties: _section,
      pPrMark: _mark,
      propertyChanges: _changes,
      markPropertyChange: _markChange,
      ...newParagraph
    } = paragraph;
    const split = plan.append({
      type: DOCUMENT_OP_TYPES.SPLIT_BLOCK,
      at: { ...at, ...end },
      newBlockId: paraId ?? "",
      newHalf: SPLIT_HALVES.FIRST,
      newParagraph,
      revision,
    });
    if (split.isErr()) return Result.err(split.error);
    // The new paragraph's mark is the inserted one, so a section break it
    // carries goes with that mark: rejecting joins its section into the
    // next, and accepting keeps it, as `w:pPr/w:sectPr` beside `w:rPr/w:ins`.
    // Setting it moves no position, so it is set once the text is planned.
    if (paragraph.sectionProperties !== undefined)
      sectionBreaks.push({
        type: DOCUMENT_OP_TYPES.SET_SECTION_ENDPOINT,
        endpoint: { type: "paragraph", blockId: paraId ?? "" },
        expected: { type: "omitted" },
        properties: { type: "present", value: paragraph.sectionProperties },
      });
    at = {
      story: from.story,
      blockId: at.blockId,
      offset: 0,
      zeroWidthBefore: 0,
    };
  }
  // New paragraphs part the pieces of a record the deletion cut at the
  // range's end. The first fragment records that cut as an insertion made
  // there would, so rejecting the changes in any order rejoins the pieces.
  const leadingFragment = replacement.paragraphs.at(0);
  const toParagraph =
    leadingFragment === undefined || leadingFragment.content.length === 0
      ? undefined
      : rangeParagraph(storyBody(document, from.story), options.to.blockId)
          ?.paragraph;
  const cutDepth =
    toParagraph === undefined
      ? 0
      : spanningRecords(
          toParagraph.content,
          [
            {
              offset: options.to.offset,
              zeroWidthBefore: options.to.zeroWidthBefore ?? 0,
            },
          ],
          0,
          1,
        ).length;
  if (
    cutDepth > 0 &&
    leadingFragment !== undefined &&
    leadingFragment.content.length > 0
  ) {
    const first = rangeParagraph(
      storyBody(plan.document(), from.story),
      leadingFragment.paraId ?? "",
    )?.paragraph;
    const payload = first?.content.at(-1);
    if (
      first !== undefined &&
      payload?.type === "insertion" &&
      isOwnRecord(payload.info, revision) &&
      (payload.resolutionJoins?.remove ?? 0) < cutDepth
    ) {
      const recorded = plan.append({
        type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
        story: from.story,
        blockId: first.paraId ?? "",
        expected: first.content,
        content: asParagraphContent([
          ...first.content.slice(0, -1),
          Object.assign({}, payload, {
            resolutionJoins: Object.assign(
              { before: 0, after: 0, remove: 0 },
              payload.resolutionJoins,
              { remove: cutDepth },
            ),
          }),
        ]),
      });
      if (recorded.isErr()) return Result.err(recorded.error);
    }
  }
  if (replacement.tail.content.length > 0) {
    const inserted = plan.append({
      type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
      at: options.retainedControlInsertion?.at ?? at,
      slice: options.retainedControlInsertion?.slice ?? replacement.tail,
      ...(options.seamPolicy === undefined
        ? {}
        : { seamPolicy: options.seamPolicy }),
      revision,
    });
    if (inserted.isErr()) return Result.err(inserted.error);
  }
  plan.ops.push(...sectionBreaks);
  // Retracting one's own pending insertion physically removes text. Any
  // range it exhausts goes with that text, even before review is resolved.
  if (
    plan.ops.some(
      (op) =>
        op.type === DOCUMENT_OP_TYPES.DELETE_RANGE && op.revision === undefined,
    )
  ) {
    for (const id of newlyExhaustedCommentIds(document, plan.document()))
      plan.ops.push({
        type: DOCUMENT_OP_TYPES.DELETE_COMMENT,
        id,
        scope: "thread",
      });
  }
  return Result.ok(plan.ops);
};

/** Plan a same-list range deletion followed by tracked replacement insertions. */
export const planTrackedReplace = (
  document: Document,
  options: PlanTrackedReplaceOptions,
): Result<DocumentOp[], DocumentOpRefusal> =>
  planTrackedReplacement(document, options);

type CutPieceHandoffsOptions = {
  before: Document;
  after: Document;
  story: OpStory;
};

/**
 * Handoffs for the records an edit cut whose first piece holds only content
 * on its way out. Accepting that removal empties the first piece, which then
 * goes; the piece cut off after it, wherever the edit left it in the story,
 * takes back the record's identities, as the same edit made directly leaves
 * the record whole. Each removal in the first piece carries the handoff.
 */
export const cutPieceHandoffs = ({
  before,
  after,
  story,
}: CutPieceHandoffsOptions): ReplaceInlineOp[] => {
  // The census of `before` walks the whole story: read it only once a record
  // could have been cut, which most edits never meet.
  let present: ReadonlySet<string> | undefined;
  const isPresent = (slot: IdentitySlot): boolean => {
    present ??= new Set(identityKeysIn(storyBody(before, story).content));
    return present.has(slotKey(slot));
  };
  const paragraphs = storyParagraphs(storyBody(after, story)).map(
    ({ paragraph }) => paragraph,
  );
  type Located = { node: InlineNode; paragraph: number };
  const order: Located[] = [];
  const visit = (nodes: readonly InlineNode[], paragraph: number) => {
    for (const node of nodes) {
      order.push({ node, paragraph });
      visit(childNodes(node) ?? [], paragraph);
    }
  };
  for (const [index, paragraph] of paragraphs.entries())
    visit(paragraph.content, index);
  const handoffs = new Map<InlineNode, NonNullable<RetainedEnclosing>>();
  for (const [index, { node: first }] of order.entries()) {
    const children = childNodes(first);
    const source = identitySlots(first);
    if (
      children === undefined ||
      children.length === 0 ||
      !children.every(isRemovedRevisionNode) ||
      source.length === 0 ||
      !source.every(isPresent)
    )
      continue;
    // The next record alike in fields is the piece cut off this one when it
    // is new; when it is another record of the source, this one was not cut,
    // and a new piece further on was cut off that other record.
    const next = order
      .slice(index + 1)
      .find(
        ({ node }) =>
          sameOwnFields(node, first) &&
          identitySlots(node).length === source.length,
      )?.node;
    const piece =
      next !== undefined &&
      identitySlots(next).every((slot) => !isPresent(slot))
        ? next
        : undefined;
    if (piece === undefined) continue;
    const target = identitySlots(piece);
    for (const removal of children)
      handoffs.set(removal, [
        ...(handoffs.get(removal) ?? []),
        { levels: 1, source, target },
      ]);
  }
  if (handoffs.size === 0) return [];
  const carry = (node: InlineNode): InlineNode => {
    const entries = handoffs.get(node);
    let next = node;
    if (
      entries !== undefined &&
      (node.type === "deletion" || node.type === "moveFrom")
    ) {
      const joins = node.resolutionJoins ?? { before: 0, after: 0, remove: 0 };
      next = Object.assign({}, node, {
        resolutionJoins: Object.assign({}, joins, {
          retainedEnclosing: [...(joins.retainedEnclosing ?? []), ...entries],
        }),
      });
    }
    const children = childNodes(next);
    if (children === undefined) return next;
    const changed = children.map(carry);
    return changed.every((child, index) => child === children[index])
      ? next
      : rebuildNode(next, changed);
  };
  return paragraphs.flatMap((paragraph) => {
    const content = paragraph.content.map(carry);
    return content.every((node, index) => node === paragraph.content[index])
      ? []
      : [
          {
            type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
            story,
            blockId: paragraph.paraId ?? "",
            expected: paragraph.content,
            content: asParagraphContent(content),
          },
        ];
  });
};
