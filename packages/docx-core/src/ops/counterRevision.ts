/**
 * Rejecting tracked changes as tracked changes of one's own: each selected
 * revision is resolved and replaced by a new revision, stamped by the
 * rejecting author, that reverses it. Accepting the new revisions gives what
 * rejecting the old ones would; rejecting them gives back what accepting the
 * old ones would.
 */
import { Result, TaggedError, type TaggedErrorClass } from "better-result";

import type {
  BlockContent,
  Document,
  DocumentBody,
  Paragraph,
  ParagraphMarkChange,
  ParagraphMarkChangeKind,
  Run,
  RunPropertyChange,
  TrackedChangeInfo,
} from "../model/document";
import {
  paragraphMarkDeletionRecords,
  paragraphMarkOwnRecords,
} from "../model/paragraphMarkRecords";
import { storyParagraphs } from "./blocks";
import { packageIdOccupancy } from "./editorIntentCensus";
import { structurallyEqual } from "./equality";
import {
  freshLeasedIds,
  ID_KIND_LIMITS,
  ID_LEASE_KINDS,
  type IdLease,
  sourceRevisionIds,
} from "./idLease";
import { packageMoveRangeCensus } from "./ids";
import {
  asParagraphContent,
  type InlineNode,
  nestedRecords,
  withNestedRecords,
} from "./leaves";
import { onlyEarlierMarkRecords } from "./paragraphMarkRecords";
import {
  getParagraphPropertySnapshot,
  registerParagraphPropertySnapshot,
  registerStatedParagraphFormatting,
  transferParagraphPropertySnapshot,
} from "./paragraphPropertySnapshot";
import {
  isTrackedWrapper,
  paragraphMarkPropertyChange,
  paragraphPropertyChange,
  reviewFieldsOf,
  type TrackedWrapper,
  withMarkFormatting,
} from "./review";
import { storyBody } from "./stories";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  type OpStory,
  type ParagraphReviewFields,
} from "./types";

const CounterRevisionRefusalBase: TaggedErrorClass<"CounterRevisionRefusal"> =
  TaggedError("CounterRevisionRefusal");

/**
 * A selected revision has no reversing revision of its own: a table, cell or
 * section change, a change inside another tracked change or holding one, a
 * stacked property change, a paragraph join carrying a property change, or a
 * pending suggestion. Nothing is planned.
 */
export class CounterRevisionRefusal extends CounterRevisionRefusalBase<{
  message: string;
  revisionId: number;
}> {}

/** Who the reversing revisions are attributed to. */
export type CounterRevisionAuthor = {
  author: string;
  /** `w:date`. */
  date: string;
};

export type PlanCounterRevisionsOptions = {
  document: Document;
  /** The revision ids to reverse in each story, every physical record of a change. */
  targets: readonly { story: OpStory; revisionIds: ReadonlySet<number> }[];
  stamp: CounterRevisionAuthor;
  lease?: IdLease;
};

export type CounterRevisionPlan = {
  /** One `replaceInline` or `setParagraphReview` per paragraph changed. */
  ops: DocumentOp[];
  /** The revision ids the reversing revisions carry. */
  created: number[];
};

const ADDED_KINDS = new Set<ParagraphMarkChangeKind>(["ins", "moveTo"]);

type Walk = {
  targets: ReadonlySet<number>;
  /** The next reversing record's info. */
  info: () => TrackedChangeInfo;
  /** Selected ids a reversing record now stands for. */
  reversed: Set<number>;
  refusal?: CounterRevisionRefusal;
};

const refuse = (walk: Walk, revisionId: number, message: string): void => {
  walk.refusal ??= new CounterRevisionRefusal({ message, revisionId });
};

/** Whether content holds a tracked change: a wrapper or a run's formatting change. */
const holdsTrackedChange = (nodes: readonly InlineNode[]): boolean =>
  nodes.some(
    (node) =>
      isTrackedWrapper(node) ||
      (node.type === "run" && (node.propertyChanges?.length ?? 0) > 0) ||
      holdsTrackedChange(nestedRecords(node) ?? []),
  );

/** The id a move range marker pairs its start and end by. */
const moveRangeId = (node: InlineNode): number | undefined => {
  switch (node.type) {
    case "moveFromRangeStart":
    case "moveFromRangeEnd":
    case "moveToRangeStart":
    case "moveToRangeEnd":
      return node.id;
    default:
      return undefined;
  }
};

/** An inserted or moved-here wrapper becomes a deletion; a deleted or moved-away one, an insertion. */
const reversedWrapper = (
  wrapper: TrackedWrapper,
  walk: Walk,
  insideTracked: boolean,
): InlineNode => {
  const { id } = wrapper.info;
  if (insideTracked)
    refuse(
      walk,
      id,
      `Change ${String(id)} lies inside another tracked change.`,
    );
  if (holdsTrackedChange(wrapper.content))
    refuse(walk, id, `Change ${String(id)} holds another tracked change.`);
  walk.reversed.add(id);
  const content = asParagraphContent(reverseNodes(wrapper.content, walk, true));
  const info = walk.info();
  switch (wrapper.type) {
    case "insertion":
    case "moveTo":
      return { type: "deletion", info, content };
    case "deletion":
    case "moveFrom":
      return { type: "insertion", info, content };
    default: {
      const unreachable: never = wrapper;
      return unreachable;
    }
  }
};

/** A run whose selected property change is reversed: the old formatting, recording the new one. */
const reversedRun = (run: Run, walk: Walk, insideTracked: boolean): Run => {
  const changes = run.propertyChanges ?? [];
  const selected = changes.find(({ info }) => walk.targets.has(info.id));
  if (selected === undefined) return run;
  const { id } = selected.info;
  if (insideTracked)
    refuse(
      walk,
      id,
      `Change ${String(id)} sits inside another tracked change.`,
    );
  if (changes.length > 1)
    refuse(
      walk,
      id,
      `Change ${String(id)} is stacked on another formatting change.`,
    );
  walk.reversed.add(id);
  const change: RunPropertyChange = {
    type: "runPropertyChange",
    info: walk.info(),
  };
  if (run.formatting !== undefined) change.previousFormatting = run.formatting;
  if (selected.previousFormatting !== undefined)
    change.currentFormatting = selected.previousFormatting;
  const next: Run = { ...run, propertyChanges: [change] };
  if (selected.previousFormatting === undefined) delete next.formatting;
  else next.formatting = selected.previousFormatting;
  return next;
};

const reverseNodes = (
  nodes: readonly InlineNode[],
  walk: Walk,
  insideTracked: boolean,
): InlineNode[] =>
  nodes.map((node) => {
    if (isTrackedWrapper(node)) {
      if (walk.targets.has(node.info.id))
        return reversedWrapper(node, walk, insideTracked);
      const children = reverseNodes(node.content, walk, true);
      return children.every((child, index) => child === node.content[index])
        ? node
        : withNestedRecords(node, children);
    }
    if (node.type === "run") return reversedRun(node, walk, insideTracked);
    const children = nestedRecords(node);
    if (children === undefined) return node;
    const next = reverseNodes(children, walk, insideTracked);
    return next.every((child, index) => child === children[index])
      ? node
      : withNestedRecords(node, next);
  });

type MoveKind = "moveFrom" | "moveTo";

/** A move range as a story walk finds it, and the moves it encloses. */
type MoveRange = {
  kind: MoveKind;
  name: string;
  /** Whether a marker of the range stands between blocks, not in a paragraph. */
  blockLevel: boolean;
  selected: boolean;
  unselected: boolean;
};

const MOVE_RANGE_MARKERS = {
  moveFromRangeStart: { kind: "moveFrom", edge: "start" },
  moveFromRangeEnd: { kind: "moveFrom", edge: "end" },
  moveToRangeStart: { kind: "moveTo", edge: "start" },
  moveToRangeEnd: { kind: "moveTo", edge: "end" },
} as const satisfies Record<string, { kind: MoveKind; edge: "start" | "end" }>;

type MoveRangeMarkerType = keyof typeof MOVE_RANGE_MARKERS;

const isMoveRangeMarker = <Node extends { type: string }>(
  node: Node,
): node is Extract<Node, { type: MoveRangeMarkerType }> =>
  Object.hasOwn(MOVE_RANGE_MARKERS, node.type);

type MoveRangeMarker = Extract<
  InlineNode | BlockContent,
  { type: MoveRangeMarkerType }
>;

/** The ids of every move range marker under a value, wherever it stands. */
const moveRangeMarkerIds = (value: unknown, out: Set<number>): void => {
  if (Array.isArray(value)) {
    for (const item of value) moveRangeMarkerIds(item, out);
    return;
  }
  if (typeof value !== "object" || value === null) return;
  const type = "type" in value ? value.type : undefined;
  const id = "id" in value ? value.id : undefined;
  if (
    typeof type === "string" &&
    Object.hasOwn(MOVE_RANGE_MARKERS, type) &&
    typeof id === "number"
  )
    out.add(id);
  for (const field of Object.values(value)) moveRangeMarkerIds(field, out);
};

/** The ids of the move range markers inline content holds. */
const moveRangeMarkersOf = (nodes: readonly InlineNode[]): Set<number> => {
  const out = new Set<number>();
  moveRangeMarkerIds(nodes, out);
  return out;
};

/**
 * The move ranges of a story by id, each with whether it encloses a
 * selected or an unselected move (a `w:moveFrom`/`w:moveTo` wrapper or a
 * moved paragraph mark of its kind), in document order.
 */
type StoryMoveRanges = {
  ranges: Map<number, MoveRange>;
  /** Selected moves no range of their kind encloses, so no pair names. */
  unranged: number[];
  /** Marker ids the walk did not reach, such as a table row's. */
  unplaced: number[];
  /** A selected move the walk met, inside a range or not. */
  selectedMove: number | undefined;
};

const moveRangesIn = (
  body: DocumentBody,
  targets: ReadonlySet<number>,
): StoryMoveRanges => {
  let selectedMove: number | undefined;
  const unranged: number[] = [];
  const ranges = new Map<number, MoveRange>();
  const open = new Map<number, MoveRange>();
  const marker = (node: MoveRangeMarker, blockLevel: boolean): void => {
    const { kind, edge } = MOVE_RANGE_MARKERS[node.type];
    const name =
      node.type === "moveFromRangeStart" || node.type === "moveToRangeStart"
        ? node.name
        : "";
    const range = ranges.get(node.id) ?? {
      kind,
      name,
      blockLevel,
      selected: false,
      unselected: false,
    };
    range.blockLevel ||= blockLevel;
    ranges.set(node.id, range);
    if (edge === "start") open.set(node.id, range);
    else open.delete(node.id);
  };
  const move = (
    kind: MoveKind,
    id: number,
    within: Iterable<MoveRange> = open.values(),
  ): void => {
    if (targets.has(id)) selectedMove ??= id;
    let enclosed = false;
    for (const range of within)
      if (range.kind === kind) {
        enclosed = true;
        if (targets.has(id)) range.selected = true;
        else range.unselected = true;
      }
    if (!enclosed && targets.has(id)) unranged.push(id);
  };
  const visitInline = (nodes: readonly InlineNode[]): void => {
    for (const node of nodes) {
      if (isMoveRangeMarker(node)) {
        marker(node, false);
        continue;
      }
      if (node.type === "moveFrom" || node.type === "moveTo")
        move(node.type, node.info.id);
      visitInline(nestedRecords(node) ?? []);
    }
  };
  const visitBlocks = (blocks: readonly BlockContent[]): void => {
    for (const block of blocks) {
      if (isMoveRangeMarker(block)) {
        marker(block, true);
        continue;
      }
      switch (block.type) {
        case "paragraph": {
          // A moved paragraph mark belongs to every range the paragraph
          // touches: one open across it, or one it opens or closes.
          const touched = new Set(open.values());
          visitInline(block.content);
          for (const id of moveRangeMarkersOf(block.content)) {
            const range = ranges.get(id);
            if (range !== undefined) touched.add(range);
          }
          const mark = block.pPrMark;
          if (mark?.kind === "moveFrom" || mark?.kind === "moveTo")
            move(mark.kind, mark.info.id, touched);
          if (mark?.deletion?.kind === "moveFrom")
            move("moveFrom", mark.deletion.info.id, touched);
          break;
        }
        case "table":
          for (const row of block.rows)
            for (const cell of row.cells) visitBlocks(cell.content);
          break;
        case "blockSdt":
        case "blockCustomXml":
          visitBlocks(block.content);
          break;
        default:
          break;
      }
    }
  };
  visitBlocks(body.content);
  const everywhere = new Set<number>();
  moveRangeMarkerIds(body.content, everywhere);
  return {
    ranges,
    unranged,
    unplaced: [...everywhere].filter((id) => !ranges.has(id)),
    selectedMove,
  };
};

/**
 * The ids of the move ranges whose moves are all reversed, so their markers
 * go. A range holding an unselected move too, a move whose other end is not
 * reversed, or a range marked between blocks refuses.
 */
const reversedMoveRanges = (body: DocumentBody, walk: Walk): Set<number> => {
  const { ranges, unranged, unplaced, selectedMove } = moveRangesIn(
    body,
    walk.targets,
  );
  // Only a move range names a move's other end; a move outside one cannot
  // be paired, so reversing it alone would leave half a move.
  for (const id of unranged)
    refuse(
      walk,
      id,
      `Move ${String(id)} has no move range naming its other end; resolve it without tracking.`,
    );
  // A marker the walk does not reach (on a table row, say) belongs to a
  // range it cannot place, which may hold the move.
  if (selectedMove !== undefined && unplaced.length > 0)
    refuse(
      walk,
      selectedMove,
      `Move ${String(selectedMove)} has range markers outside paragraphs; resolve it without tracking.`,
    );
  const unselectedNames = new Set(
    [...ranges.values()]
      .filter(({ unselected }) => unselected)
      .map(({ name }) => name.toLowerCase()),
  );
  const selectedEnds = new Set(
    [...ranges.values()]
      .filter(({ selected }) => selected)
      .map(({ kind, name }) => `${kind}:${name.toLowerCase()}`),
  );
  const out = new Set<number>();
  for (const [id, range] of ranges) {
    if (!range.selected) continue;
    const otherEnd = `${range.kind === "moveFrom" ? "moveTo" : "moveFrom"}:${range.name.toLowerCase()}`;
    if (
      range.unselected ||
      unselectedNames.has(range.name.toLowerCase()) ||
      !selectedEnds.has(otherEnd)
    )
      refuse(
        walk,
        id,
        `Move ${range.name} has an end that is not being rejected: reject both ends together.`,
      );
    if (range.blockLevel)
      refuse(
        walk,
        id,
        `Move ${range.name} marks its range between paragraphs; resolve it without tracking.`,
      );
    out.add(id);
  }
  return out;
};

/** Content without the move range markers of reversed moves. */
const withoutMoveRanges = (
  nodes: readonly InlineNode[],
  ids: ReadonlySet<number>,
): InlineNode[] => {
  const out: InlineNode[] = [];
  for (const node of nodes) {
    const id = moveRangeId(node);
    if (id !== undefined && ids.has(id)) continue;
    const children = nestedRecords(node);
    if (children === undefined) {
      out.push(node);
      continue;
    }
    const next = withoutMoveRanges(children, ids);
    out.push(
      next.length === children.length &&
        next.every((child, index) => child === children[index])
        ? node
        : withNestedRecords(node, next),
    );
  }
  return out;
};

const reversedMark = (
  mark: ParagraphMarkChange,
  info: TrackedChangeInfo,
): ParagraphMarkChange => ({
  kind: ADDED_KINDS.has(mark.kind) ? "del" : "ins",
  info,
});

/** The paragraph's review fields with its selected records reversed; `undefined` when none is selected. */
const reversedReview = (
  paragraph: Paragraph,
  walk: Walk,
): ParagraphReviewFields | undefined => {
  const { targets } = walk;
  const review = reviewFieldsOf(paragraph);
  // The fields keep the paragraph's authored properties until a reversal
  // states new ones: list or style values a projection added stay unstated.
  transferParagraphPropertySnapshot({ source: paragraph, target: review });
  let changed = false;
  let restatesProperties = false;
  const mark = paragraph.pPrMark;
  const joinChange = (paragraph.propertyChanges ?? []).find(
    ({ resolvesWith }) => resolvesWith !== undefined,
  );
  const isTarget = ({ info: { id } }: { info: TrackedChangeInfo }): boolean =>
    targets.has(id);
  if (mark !== undefined && paragraphMarkOwnRecords(mark).some(isTarget)) {
    const { id } = mark.info;
    if (onlyEarlierMarkRecords(paragraph).length > 0)
      refuse(
        walk,
        id,
        `The paragraph mark of change ${String(id)} records an earlier change; resolve it without tracking.`,
      );
    if (mark.deletion !== undefined)
      refuse(
        walk,
        id,
        `The paragraph mark of change ${String(id)} is also pending removal.`,
      );
    if (joinChange !== undefined)
      refuse(
        walk,
        id,
        `The paragraph join of change ${String(id)} carries a property change.`,
      );
    // Which paragraph a join keeps, and where it cuts, ride the mark; the
    // opposite mark cannot carry them, so such a mark is resolved directly.
    if (
      mark.resolutionJoin !== undefined ||
      mark.splitDate !== undefined ||
      mark.handsOverProperties !== undefined ||
      mark.joinsPastTables !== undefined ||
      mark.awaitsFollower !== undefined ||
      mark.survivor !== undefined ||
      mark.takenOverMark !== undefined
    )
      refuse(
        walk,
        id,
        `The paragraph mark of change ${String(id)} records how its split resolves; resolve it without tracking.`,
      );
    for (const { info } of paragraphMarkOwnRecords(mark))
      walk.reversed.add(info.id);
    review.pPrMark = reversedMark(mark, walk.info());
    if (review.markPropertyChange?.previousMarkRecords !== undefined) {
      // Every record left there is this change stated again.
      const { previousMarkRecords, ...kept } = review.markPropertyChange;
      for (const { info } of previousMarkRecords) walk.reversed.add(info.id);
      review.markPropertyChange = kept;
    }
    changed = true;
  }
  if (
    mark?.deletion !== undefined &&
    paragraphMarkDeletionRecords(mark).some(isTarget)
  )
    refuse(
      walk,
      mark.deletion.info.id,
      `Change ${String(mark.deletion.info.id)} removes a paragraph mark another change added.`,
    );
  const changes = paragraph.propertyChanges ?? [];
  const selected = changes.find(({ info }) => targets.has(info.id));
  if (selected !== undefined) {
    const { id } = selected.info;
    if (changes.length > 1)
      refuse(
        walk,
        id,
        `Change ${String(id)} is stacked on another formatting change.`,
      );
    if (selected.resolvesWith !== undefined)
      refuse(walk, id, `Change ${String(id)} belongs to a paragraph join.`);
    walk.reversed.add(id);
    const formatting = withMarkFormatting(
      selected.previousFormatting,
      paragraph.formatting,
    );
    review.propertyChanges = [
      paragraphPropertyChange(walk.info(), paragraph, formatting),
    ];
    if (formatting === undefined) delete review.formatting;
    else review.formatting = formatting;
    // The restored properties are the recorded ones the paragraph states.
    registerStatedParagraphFormatting(review);
    restatesProperties = true;
    changed = true;
  }
  const markProperties = paragraph.markPropertyChange;
  if (markProperties !== undefined && targets.has(markProperties.info.id)) {
    if (onlyEarlierMarkRecords(paragraph).length > 0)
      refuse(
        walk,
        markProperties.info.id,
        `Change ${String(markProperties.info.id)} records an earlier change of the paragraph mark; resolve it without tracking.`,
      );
    walk.reversed.add(markProperties.info.id);
    review.markPropertyChange = paragraphMarkPropertyChange(
      walk.info(),
      paragraph,
    );
    const authored = restatesProperties
      ? review.formatting
      : getParagraphPropertySnapshot(paragraph);
    const formatting = withMarkFormatting(
      review.formatting,
      markProperties.previousFormatting,
    );
    if (formatting === undefined || Object.keys(formatting).length === 0)
      delete review.formatting;
    else review.formatting = formatting;
    // As a direct rejection does: the authored properties with the restored
    // mark properties, stated when they are what the paragraph shows.
    const snapshot = withMarkFormatting(
      authored,
      markProperties.previousFormatting,
    );
    if (structurallyEqual(snapshot, review.formatting))
      registerStatedParagraphFormatting(review);
    else registerParagraphPropertySnapshot({ paragraph: review, snapshot });
    changed = true;
  }
  return changed ? review : undefined;
};

type StoryPlan = { ops: DocumentOp[]; reversed: Set<number> };

const planStory = (
  document: Document,
  story: OpStory,
  walk: Walk,
): StoryPlan => {
  const ops: DocumentOp[] = [];
  const body = storyBody(document, story);
  const moveRanges = reversedMoveRanges(body, walk);
  for (const { paragraph } of storyParagraphs(body)) {
    const reversed = reverseNodes(paragraph.content, walk, false);
    const content =
      moveRanges.size === 0
        ? reversed
        : withoutMoveRanges(reversed, moveRanges);
    const review = reversedReview(paragraph, walk);
    const changesContent =
      content.length !== paragraph.content.length ||
      content.some((node, index) => node !== paragraph.content[index]);
    if (!changesContent && review === undefined) continue;
    const blockId = paragraph.paraId;
    if (blockId === undefined) {
      refuse(walk, -1, "A paragraph holding a selected change has no id.");
      continue;
    }
    if (changesContent)
      ops.push({
        type: DOCUMENT_OP_TYPES.REPLACE_INLINE,
        story,
        blockId,
        expected: paragraph.content,
        content: asParagraphContent(content),
      });
    if (review !== undefined)
      ops.push({
        type: DOCUMENT_OP_TYPES.SET_PARAGRAPH_REVIEW,
        story,
        blockId,
        expected: reviewFieldsOf(paragraph),
        review,
      });
  }
  for (const id of moveRanges) walk.reversed.add(id);
  return { ops, reversed: walk.reversed };
};

/** The first selected revision a suggestion proposes, under a value. */
const proposedRevision = (
  value: unknown,
  ids: ReadonlySet<number>,
): number | undefined => {
  if (Array.isArray(value)) {
    for (const item of value) {
      const found = proposedRevision(item, ids);
      if (found !== undefined) return found;
    }
    return undefined;
  }
  if (typeof value !== "object" || value === null) return undefined;
  const info = "info" in value ? value.info : undefined;
  if (
    typeof info === "object" &&
    info !== null &&
    "id" in info &&
    typeof info.id === "number" &&
    ids.has(info.id) &&
    "suggestionId" in info &&
    typeof info.suggestionId === "string"
  )
    return info.id;
  for (const field of Object.values(value)) {
    const found = proposedRevision(field, ids);
    if (found !== undefined) return found;
  }
  return undefined;
};

/** `count` revision ids no record of the package holds. */
const freshRevisionIds = (
  document: Document,
  count: number,
  lease: IdLease | undefined,
): number[] => {
  if (count === 0) return [];
  const occupied = packageIdOccupancy(document.package).revisions;
  const commentIds = new Set(
    (document.package.document.comments ?? []).map(({ id }) => id),
  );
  const sourceRevisions = sourceRevisionIds(document);
  const moveRangeIds = packageMoveRangeCensus(document.package).ids;
  const kind = ID_LEASE_KINDS.REVISION;
  return freshLeasedIds({
    lease,
    kind,
    count,
    from:
      lease === undefined
        ? occupied.occupiedPrefixEnd(ID_KIND_LIMITS[kind])
        : 1,
    // Comments, move ranges and revisions share the annotation id space a
    // reader checks; a source wrapper the parser coalesced keeps its id.
    taken: (id) =>
      occupied.has(id) ||
      commentIds.has(id) ||
      moveRangeIds.has(id) ||
      sourceRevisions?.has(id) === true,
  });
};

/**
 * The operations that reverse the selected revisions as revisions of
 * `stamp`'s author:
 *
 * - an insertion or a move's destination becomes a deletion of its content;
 * - a deletion or a move's source becomes an insertion of its content, and a
 *   reversed move's range markers go;
 * - an inserted paragraph mark becomes a deleted one, and a deleted mark an
 *   inserted one;
 * - a run, paragraph or paragraph-mark property change restores the
 *   previous properties and records the changed ones as their previous.
 *
 * Content, comment anchors and notes stay where they are. A selected id this
 * cannot reverse refuses the whole plan.
 */
export const planCounterRevisions = ({
  document,
  targets,
  stamp,
  lease,
}: PlanCounterRevisionsOptions): Result<
  CounterRevisionPlan,
  CounterRevisionRefusal
> => {
  // One walk per story: two walks of one paragraph would each expect its
  // original content.
  const byStory = new Map<
    string,
    { story: OpStory; revisionIds: Set<number> }
  >();
  for (const { story, revisionIds } of targets) {
    const key = JSON.stringify(story);
    const merged = byStory.get(key) ?? { story, revisionIds: new Set() };
    for (const id of revisionIds) merged.revisionIds.add(id);
    byStory.set(key, merged);
  }
  // A proposal resolves through its suggestion, never by a reversal.
  for (const { story, revisionIds } of byStory.values()) {
    const proposed = proposedRevision(storyBody(document, story), revisionIds);
    if (proposed !== undefined)
      return Result.err(
        new CounterRevisionRefusal({
          message: `Change ${String(proposed)} is a pending suggestion; resolve it through its suggestion.`,
          revisionId: proposed,
        }),
      );
  }
  const run = (info: () => TrackedChangeInfo) => {
    const plans: StoryPlan[] = [];
    let refusal: CounterRevisionRefusal | undefined;
    for (const { story, revisionIds } of byStory.values()) {
      if (revisionIds.size === 0) continue;
      const walk: Walk = {
        targets: revisionIds,
        info,
        reversed: new Set(),
      };
      const plan = planStory(document, story, walk);
      refusal ??= walk.refusal;
      const missing = [...revisionIds].find((id) => !plan.reversed.has(id));
      if (missing !== undefined)
        refusal ??= new CounterRevisionRefusal({
          message: `Change ${String(missing)} has no tracked reversal: resolve it without tracking.`,
          revisionId: missing,
        });
      plans.push(plan);
    }
    return { plans, refusal };
  };
  // The first pass counts the records the plan stamps; the second stamps them.
  let demand = 0;
  const counted = run(() => {
    demand += 1;
    return { id: 0, author: stamp.author, date: stamp.date };
  });
  if (counted.refusal !== undefined) return Result.err(counted.refusal);
  const ids = freshRevisionIds(document, demand, lease);
  if (ids.length < demand)
    return Result.err(
      new CounterRevisionRefusal({
        message: "No revision id is left for the reversing changes.",
        revisionId: -1,
      }),
    );
  const created: number[] = [];
  const stamped = run(() => {
    const id = ids[created.length] ?? -1;
    created.push(id);
    return { id, author: stamp.author, date: stamp.date };
  });
  if (stamped.refusal !== undefined) return Result.err(stamped.refusal);
  return Result.ok({
    ops: stamped.plans.flatMap(({ ops }) => ops),
    created,
  });
};
