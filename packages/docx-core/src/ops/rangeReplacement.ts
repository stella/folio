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
  type AuthorView,
  authorViewOf,
  gapExits,
  newlyExhaustedCommentIds,
  ParagraphView,
  withoutAnchors,
} from "./comments";
import { caretGapOf, gapBeforeAll, gapOf, ZERO_WIDTH_DEFAULTS } from "./gaps";
import { identityKeysIn, type IdentitySlot, idKey, slotKey } from "./ids";
import { gapAfterInserted } from "./inline";
import {
  asParagraphContent,
  childNodes,
  compareGaps,
  type Gap,
  type InlineNode,
  isCommentAnchor,
  isParagraphContent,
  type LeafSpan,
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
  placesText?: { owner?: RevisionOwner; retireBlocked?: (id: number) => void };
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
 * - Placement reads one value, the author's accepted view (`authorViewOf`):
 *   the paragraph without their own deletions and without the markers of
 *   the comments accepting those retires (`ParagraphView`), and the
 *   comments' coverage read the same way. A direct edit reads the document
 *   as it is, so a tracked replacement, once accepted, and the same edit
 *   made directly on the accepted document decide alike, and a comment keeps
 *   or loses the new words alike in both modes. Another author's struck
 *   words stand: their deletion is resolved on its own.
 * - The new words go past the ends of comments the range reached
 *   (`pastEndedComments`).
 * - A range opening before the replaced words, in their paragraph, that
 *   keeps no other content takes none of the new words: they go before its
 *   opening, and its comment retires with the words. What it keeps is read
 *   in the author's accepted view: only their own deletions are gone, and
 *   another author's struck words keep the range until that deletion is
 *   resolved. A range opening among
 *   the replaced words keeps its marker before the new words, as above; if
 *   it stays open past them, a range opening before it takes the new words
 *   too. The paragraph mark alone keeps no range.
 * - The new words never go into a comment range whose markers enclosed no
 *   content, struck content included, whatever anchor kind it carries:
 *   a reload reads it as a range once it holds them, and rejecting them
 *   would then leave it empty and retire its comment. The gaps are tried in one order:
 *   those the rules above choose (`gapExits`), then the gap past the ended
 *   comments, then every boundary between the view's leaves, nearest
 *   first, and, across paragraphs, those of the paragraph where the
 *   replaced words began, nearest its end, where the joined paragraph has
 *   them. The boundary where the replaced words stood is in no such range,
 *   which would have held them, so a gap is always found once the view
 *   holds any of those words. The first gap no such range encloses is
 *   taken, at a point outside the ranges of the comments the view retires
 *   (`ParagraphView.standingGap`).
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
 * run's end. Content after the range's end is untouched by the deletion but
 * for the anchors of comments it retires, so the gap is found by its distance
 * from the end of the paragraph now holding that content, less those anchors;
 * joins may have moved it into an earlier paragraph of the run. Where the
 * text would pass retired end marks, it goes where accepting the same
 * suggestion puts it.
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
      ? (caretAt ?? gapBeforeAll(to))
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
  // Retiring a comment removes every anchor of it (`withoutAnchors`), past
  // the range too: they no longer stand between the gap and the paragraph's
  // end. A comment the deletion only shrinks keeps its anchors past the end,
  // so one with none left in the paragraph holding them is retired.
  const anchoredIds = (content: readonly InlineNode[]) =>
    new Set(
      leafSpans(content).flatMap(({ node }) =>
        isCommentAnchor(node) ? [node.id] : [],
      ),
    );
  const remainingIds = anchoredIds(target.content);
  const sourceSpans = leafSpans(source.content);
  const retiredIds = new Set(
    [...anchoredIds(source.content)].filter((id) => !remainingIds.has(id)),
  );
  const isRetired = (node: InlineNode) =>
    isCommentAnchor(node) && retiredIds.has(node.id);
  const pastEnd = sourceSpans.filter(
    ({ before: leafStart }) => compareGaps(end, leafStart) <= 0,
  );
  // Text replacing the range goes past the comment ends closing at it
  // (`pastEndedComments`). Where retired anchors are among them, the gap
  // is past them: the suggestion's text goes there, and accepting it leaves
  // what they passed before the text. A caret stays at its gap.
  const endsPassed = pastEndedComments(ParagraphView.of(source.content), end);
  const cut =
    !caret &&
    pastEnd.some(
      ({ node, after: leafEnd }) =>
        isRetired(node) && compareGaps(leafEnd, endsPassed) <= 0,
    )
      ? endsPassed
      : end;
  const pastCut = pastEnd.filter(
    ({ before: leafStart }) => compareGaps(cut, leafStart) <= 0,
  );
  const retiredWidth = pastCut
    .filter(({ node }) => isRetired(node))
    .reduce(
      (width, { before: leafStart, after: leafEnd }) =>
        width + leafEnd.offset - leafStart.offset,
      0,
    );
  const offset =
    paragraphLength(target) - (sourceLength - cut.offset - retiredWidth);
  // The outermost wrapper around a retired anchor that retiring leaves as
  // an empty leaf (`withoutAnchors`), if any.
  const emptiedWrapper = (ancestors: readonly InlineNode[]) =>
    ancestors.find((ancestor) => {
      const kept = withoutAnchors([ancestor], retiredIds).at(0);
      return kept !== undefined && childNodes(kept)?.length === 0;
    });
  // The zero-width leaves that stand at the gap's offset after it: those
  // past the cut that land on its offset once the retired anchors before
  // them are gone, up to the first unit that stays. A wrapper retiring
  // empties stands where its first leaf did.
  const emptied = new Set(
    sourceSpans
      .filter(
        ({ node, before: leafStart }) =>
          isRetired(node) && compareGaps(cut, leafStart) > 0,
      )
      .flatMap(({ ancestors }) => emptiedWrapper(ancestors) ?? []),
  );
  let following = 0;
  let retiredSoFar = 0;
  for (const {
    node,
    ancestors,
    before: leafStart,
    after: leafEnd,
  } of pastCut) {
    if (leafStart.offset - retiredSoFar !== cut.offset) break;
    if (isRetired(node)) {
      retiredSoFar += leafEnd.offset - leafStart.offset;
      const wrapper = emptiedWrapper(ancestors);
      if (wrapper === undefined || emptied.has(wrapper)) continue;
      emptied.add(wrapper);
      following += 1;
      continue;
    }
    if (leafStart.offset !== leafEnd.offset) break;
    following += 1;
  }
  const zeroWidthBefore =
    zeroWidthLeavesAt(target.content, offset).length - following;
  const gap = { offset, zeroWidthBefore };
  if (caret)
    return { story: from.story, blockId: holder.paraId ?? to.blockId, ...gap };
  const owner = placesText?.owner;
  const isGone = (info: TrackedChangeInfo) =>
    owner !== undefined && isSameAuthorRecord(info, owner);
  const viewOf = (paragraph: Paragraph) =>
    authorViewOf({ before, after, story: from.story, paragraph, isGone });
  const view = viewOf(target);
  const { spans } = view.paragraph;
  const passed = pastEndedComments(view.paragraph, gap);
  const at = (place: Gap) => ({
    story: from.story,
    blockId: holder.paraId ?? to.blockId,
    ...place,
  });
  if (placesText === undefined) return at(passed);
  // The first gap of `candidates` in `within` no range that held nothing
  // encloses, where it stands outside the ranges of the comments the view
  // retires. Such a range encloses a gap once it opened before it, in the
  // paragraph or an earlier one, and has not ended before it.
  const settleIn = (
    within: AuthorView,
    candidates: readonly Gap[],
    space: "physical" | "accepted" = "physical",
  ) => {
    const starts = new Map<number, Gap>();
    const ends = new Map<number, Gap>();
    for (const { node, before: marker } of within.paragraph.spans) {
      if (node.type === "commentRangeStart" && within.heldNothing(node.id))
        starts.set(node.id, marker);
      if (node.type === "commentRangeEnd" && within.heldNothing(node.id))
        ends.set(node.id, marker);
    }
    const open = [...within.openAtStart()].filter(within.heldNothing);
    const ids = new Set([...starts.keys(), ...ends.keys(), ...open]);
    const enclosed = (candidate: Gap) =>
      [...ids].some((id) => {
        const opening = starts.get(id);
        const ending = ends.get(id);
        return (
          (opening === undefined
            ? open.includes(id)
            : compareGaps(opening, candidate) < 0) &&
          (ending === undefined || compareGaps(ending, candidate) >= 0)
        );
      });
    for (const candidate of candidates) {
      if (enclosed(candidate)) continue;
      if (space === "accepted") return candidate;
      const standing = within.paragraph.standingGap(candidate);
      if (standing !== undefined) return standing;
    }
    return undefined;
  };
  const settle = (candidates: readonly Gap[]) => settleIn(view, candidates);
  if (idKey(from.blockId) !== idKey(to.blockId)) {
    const exact = settle([passed]);
    if (exact !== undefined) return at(exact);
    // In a pending join the start of this paragraph and the end of the
    // preceding one represent the same gap. A retiring range may block
    // only one side. Try both before moving past any standing markers.
    const endOf = (paragraph: Paragraph) => {
      const length = paragraphLength(paragraph);
      return {
        offset: length,
        zeroWidthBefore: zeroWidthLeavesAt(paragraph.content, length).length,
      };
    };
    const leading = spans.at(0);
    if (leading === undefined || compareGaps(leading.before, passed) >= 0) {
      const current = run.findIndex(({ paragraph }) => paragraph === holder);
      for (let index = current - 1; index >= 0; index -= 1) {
        const blockId = run.at(index)?.paragraph.paraId;
        if (blockId === undefined) continue;
        const paragraph = rangeParagraph(body, blockId)?.paragraph;
        if (paragraph === undefined || paragraph === target) continue;
        const prior = viewOf(paragraph);
        const point = settleIn(prior, [endOf(paragraph)]);
        if (point !== undefined)
          return { story: from.story, blockId, ...point };
        if (prior.paragraph.spans.length > 0) break;
      }
    }
    const joined = settle(boundariesNear(spans, gap));
    if (joined !== undefined) return at(joined);
    const first = rangeParagraph(body, from.blockId)?.paragraph;
    if (first === undefined || first === target) return at(passed);
    const firstView = viewOf(first);
    const began = settleIn(
      firstView,
      boundariesNear(firstView.paragraph.spans, endOf(first)),
    );
    return began === undefined
      ? at(passed)
      : { story: from.story, blockId: first.paraId ?? from.blockId, ...began };
  }
  // Ranges opening before the replaced words (see the doc comment), from
  // where the deletion starts: an unstated gap begins past every marker.
  const start = gapOf(source.content, from, ZERO_WIDTH_DEFAULTS.AFTER_ALL);
  const opensBefore = new Set(
    spans.flatMap(({ node, before: opening }) =>
      node.type === "commentRangeStart" && compareGaps(opening, start) < 0
        ? [node.id]
        : [],
    ),
  );
  const exits = gapExits(view, {
    gap: passed,
    from: start,
    empties: (id) => opensBefore.has(id) && view.covered(id),
  });
  // A range opening among the replaced words and still open past them
  // keeps its marker before the new words, so they stay past its opening.
  const physical = settle(exits);
  const desired = physical ?? settleIn(view, exits, "accepted");
  const placed = desired ?? passed;
  const ended = new Set<number>();
  let crossesKept = false;
  for (const { node, before: marker } of spans) {
    if (compareGaps(marker, passed) >= 0) break;
    if (node.type === "commentRangeEnd") ended.add(node.id);
  }
  for (const { node, before: marker } of spans) {
    if (compareGaps(marker, passed) >= 0) break;
    if (
      node.type === "commentRangeStart" &&
      compareGaps(marker, placed) >= 0 &&
      !opensBefore.has(node.id) &&
      !ended.has(node.id)
    )
      crossesKept = true;
  }
  const last = boundariesNear(spans, gap);
  const position =
    settle(crossesKept ? [passed, ...last] : [...exits, passed, ...last]) ??
    passed;
  // A retired range from an earlier paragraph can cross the opening of a
  // range emptied here. No physical gap then represents the accepted gap.
  // Track the emptied range's anchors with the edit so rejecting restores
  // them, while accepting cannot attach them to the replacement.
  if (
    !crossesKept &&
    placesText.retireBlocked &&
    physical === undefined &&
    desired !== undefined
  ) {
    const closed = new Set(
      spans.flatMap(({ node, before: marker }) =>
        node.type === "commentRangeEnd" && compareGaps(marker, position) < 0
          ? [node.id]
          : [],
      ),
    );
    for (const { node, before: opening } of spans) {
      if (
        node.type !== "commentRangeStart" ||
        !opensBefore.has(node.id) ||
        compareGaps(opening, desired) < 0 ||
        compareGaps(opening, position) >= 0 ||
        !view.covered(node.id) ||
        view.survives(node.id)
      )
        continue;
      if (closed.has(node.id)) continue;
      placesText.retireBlocked(node.id);
    }
  }
  return at(position);
};

/**
 * Every boundary between `spans`, nearest `around` first, counted in leaves,
 * so documents with the same leaves order them alike.
 */
const boundariesNear = (spans: readonly LeafSpan[], around: Gap): Gap[] => {
  const reached = spans.filter(
    ({ after }) => compareGaps(after, around) <= 0,
  ).length;
  const boundary = (index: number) =>
    spans[index]?.before ?? spans.at(-1)?.after ?? around;
  const near: Gap[] = [];
  for (let distance = 0; distance <= spans.length; distance += 1) {
    if (reached + distance <= spans.length)
      near.push(boundary(reached + distance));
    if (distance > 0 && reached - distance >= 0)
      near.push(boundary(reached - distance));
  }
  return near;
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
 * It reads the leaves `view` leaves standing.
 */
export const pastEndedComments = (view: ParagraphView, gap: Gap): Gap => {
  const { spans } = view;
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
  const fromGap = gapBeforeAll(from);
  const toGap = gapBeforeAll(to);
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
    gapBeforeAll(left).zeroWidthBefore === gapBeforeAll(right).zeroWidthBefore;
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
  const blocked: number[] = [];
  let at = rangeEndAfterDeletion({
    before: document,
    after: plan.document(),
    from,
    to: options.to,
    ...(replacement.paragraphs.length > 0 || replacement.tail.content.length > 0
      ? {
          placesText: {
            owner: options.revision,
            retireBlocked: (id: number) => blocked.push(id),
          },
        }
      : {}),
  });
  if (blocked.length > 0) {
    // Implicit ownership requires a single unambiguous range and reference.
    const candidates = new Map(
      blocked.map((id) => [
        id,
        new Set(["commentRangeStart", "commentRangeEnd", "commentReference"]),
      ]),
    );
    for (const { paragraph } of storyParagraphs(
      storyBody(plan.document(), from.story),
    )) {
      for (const { node } of leafSpans(paragraph.content)) {
        if (
          isCommentAnchor(node) &&
          !candidates.get(node.id)?.delete(node.type)
        )
          candidates.delete(node.id);
      }
    }
    const unique = [...candidates].flatMap(([id, missing]) =>
      missing.size === 0 ? [id] : [],
    );
    // A collapsed exclusion includes every anchor in the story.
    for (const anchor of retiredAnchorsOutsideRange(
      plan.document(),
      from,
      from,
      unique,
    )) {
      const deleted = plan.append({ ...anchor, revision });
      if (deleted.isErr()) return Result.err(deleted.error);
    }
  }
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
    const gap = gapOf(
      source.paragraph.content,
      at,
      ZERO_WIDTH_DEFAULTS.INSERTION,
    );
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
      : spanningRecords(toParagraph.content, [gapBeforeAll(options.to)], 0, 1)
          .length;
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
