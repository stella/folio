/**
 * Consecutive tracked edits by one author read as one change: text typed
 * beside the author's own pending insertion goes into it, and a deletion
 * beside the author's own pending deletion takes its stamp, so the new
 * struck piece merges into it. Beside means a text leaf just before or just
 * after the edit, the way the editor finds the change an edit continues;
 * the date or session of the earlier edit does not matter.
 */
import type { ParagraphContent } from "../model/document";
import {
  asParagraphContent,
  compareGaps,
  type Gap,
  type InlineNode,
  type LeafSpan,
  leafSpans,
  rebuildNode,
  sameOwnFields,
} from "./leaves";
import {
  carriesStamp,
  isRemovedRevisionNode,
  isTrackedWrapper,
  type TrackedWrapper,
} from "./review";
import { isOwnRecord } from "./revisionOwner";
import type { InlineSlice, RevisionStamp } from "./types";

/** The leaf just before a gap and the leaf just after it, partly covered ones included. */
const leavesBeside = (
  spans: readonly LeafSpan[],
  gap: Gap,
): readonly [LeafSpan | undefined, LeafSpan | undefined] => [
  spans.findLast(({ before }) => compareGaps(before, gap) < 0),
  spans.find(({ after }) => compareGaps(after, gap) > 0),
];

/** The innermost tracked record of `kind` holding a text leaf, when `author` made it. */
const ownRecord = (
  span: LeafSpan | undefined,
  kind: "insertion" | "deletion",
  author: string,
): TrackedWrapper | undefined => {
  if (span?.node.type !== "text") return undefined;
  const record = span.ancestors.findLast(
    (ancestor) => isTrackedWrapper(ancestor) && ancestor.type === kind,
  );
  // An ordinary change of the author's: a suggestion's records never group.
  return record !== undefined &&
    isTrackedWrapper(record) &&
    isOwnRecord(record.info, { author })
    ? record
    : undefined;
};

type GroupedDeletionOptions = {
  /** The paragraph content at the range's start, and the start's gap. */
  start: { items: readonly ParagraphContent[]; gap: Gap };
  /** The paragraph content at the range's end, and the end's gap. */
  end: { items: readonly ParagraphContent[]; gap: Gap };
  stamp: RevisionStamp;
};

/**
 * The stamp a tracked deletion of the range takes: that of the author's own
 * pending deletion beside the range, looked for before and after its start,
 * then before and after its end, with the deletion's own id; else `stamp`.
 */
export const groupedDeletionStamp = ({
  start,
  end,
  stamp,
}: GroupedDeletionOptions): RevisionStamp => {
  if (stamp.suggestionId !== undefined) return stamp;
  const beside = [
    ...leavesBeside(leafSpans(start.items), start.gap),
    ...leavesBeside(leafSpans(end.items), end.gap),
  ];
  for (const span of beside) {
    const record = ownRecord(span, "deletion", stamp.author);
    const date = record?.info.date;
    if (record === undefined || date === undefined) continue;
    const continued: RevisionStamp = {
      id: stamp.id,
      author: record.info.author,
      date,
      ...(record.info.initials === undefined
        ? {}
        : { initials: record.info.initials }),
    };
    // A record whose metadata no stamp writes stays a change of its own.
    if (carriesStamp(record.info, continued)) return continued;
  }
  return stamp;
};

/**
 * Where text typed at a caret goes when it continues the author's own
 * pending insertion beside it, the one before the caret first: `content`
 * inside that insertion and the containers the typed text continues anyway,
 * open into them on each side the source holds them. `undefined` when no
 * such insertion is beside the caret.
 */
export const ownInsertionSlice = ({
  items,
  gap,
  continued,
  author,
  content,
}: {
  items: readonly ParagraphContent[];
  gap: Gap;
  /** The content controls and wrappers the typed text continues, outermost first. */
  continued: readonly InlineNode[];
  author: string;
  content: readonly ParagraphContent[];
}): InlineSlice | undefined => {
  const [before, after] = leavesBeside(leafSpans(items), gap);
  for (const span of [before, after]) {
    if (
      span === undefined ||
      !continued.every(
        (container, depth) => span.ancestors[depth] === container,
      )
    )
      continue;
    const record = ownRecord(span, "insertion", author);
    // Only directly inside what the typed text continues: an insertion
    // inside a hyperlink it reaches the edge of stays where it is.
    if (record === undefined || span.ancestors[continued.length] !== record)
      continue;
    const chain = [...continued, record];
    // A hyperlink inside the insertion holds the typed text too where the
    // gap is inside it, or where the insertion joins it to the piece of the
    // link standing across the gap: a tracked record cannot stand inside a
    // link, so the inserted text stands in a piece of it.
    const across = span === before ? after : before;
    const facing = span === before ? "after" : "before";
    for (
      let depth = chain.length;
      span.ancestors[depth]?.type === "hyperlink";
      depth += 1
    ) {
      const link = span.ancestors[depth];
      const piece = across?.ancestors[depth - 1];
      const joined =
        link !== undefined &&
        piece?.type === "hyperlink" &&
        sameOwnFields(piece, link) &&
        (record.resolutionJoins?.[facing] ?? 0) >= depth - continued.length;
      if (link === undefined || (across?.ancestors[depth] !== link && !joined))
        break;
      chain.push(link);
    }
    const open = (side: LeafSpan | undefined) => {
      let depth = 0;
      while (depth < chain.length && side?.ancestors[depth] === chain[depth])
        depth += 1;
      return depth;
    };
    let wrapped: InlineNode[] = content.slice();
    for (const container of chain.toReversed())
      wrapped = [rebuildNode(container, wrapped)];
    return {
      openStart: open(before),
      openEnd: open(after),
      content: asParagraphContent(wrapped),
    };
  }
  return undefined;
};

/**
 * The leaves text typed over them replaces in place: a run's plain content.
 * A field, drawing or note reference keeps the tracked replacement.
 */
const PLAIN_RUN_LEAVES: ReadonlySet<string> = new Set([
  "text",
  "tab",
  "break",
  "softHyphen",
  "noBreakHyphen",
  "symbol",
]);

/** Containers text typed over a range stays in when they hold the whole range. */
const HOLDING_CONTAINERS: ReadonlySet<string> = new Set([
  "hyperlink",
  "inlineSdt",
  "inlineWrapper",
]);

/**
 * What text typed over the range from `from` to `to` inserts at `at` when
 * the range lies inside the author's own pending insertion: the text inside
 * that insertion and the links, content controls and wrappers within it
 * that hold the whole range, open into those standing beside `at`, so the
 * insertion is edited in place. `at` is where a tracked replacement puts
 * its words: the range's end, past the ends of comments the range reached.
 * `undefined` when the range reaches past the insertion, when a leaf of it
 * is not plain run content or stands in another record or in another
 * container within the insertion, when the insertion stands on neither side
 * of `at`, or when `stamp` belongs to a suggestion, whose records never
 * group.
 */
export const ownInsertionReplacementSlice = ({
  items,
  from,
  to,
  at,
  stamp,
  content,
}: {
  items: readonly ParagraphContent[];
  from: Gap;
  to: Gap;
  at: Gap;
  stamp: RevisionStamp;
  content: readonly ParagraphContent[];
}): InlineSlice | undefined => {
  if (stamp.suggestionId !== undefined) return undefined;
  const spans = leafSpans(items);
  const selected = spans.filter(
    ({ before, after }) =>
      compareGaps(before, to) < 0 && compareGaps(from, after) < 0,
  );
  const first = selected.at(0);
  if (first === undefined) return undefined;
  const record = first.ancestors.findLast(isTrackedWrapper);
  // An ordinary change of the author's: a suggestion's records never group.
  if (
    record?.type !== "insertion" ||
    !isOwnRecord(record.info, { author: stamp.author })
  )
    return undefined;
  const depth = first.ancestors.indexOf(record);
  // Each leaf is plain run content whose innermost record is the insertion,
  // and below it stand only containers the typed text can stay in, and runs.
  const inside = selected.every(
    ({ node, ancestors }) =>
      PLAIN_RUN_LEAVES.has(node.type) &&
      ancestors.at(depth) === record &&
      !ancestors.some(isRemovedRevisionNode) &&
      ancestors
        .slice(depth + 1)
        .every(
          (ancestor) =>
            ancestor.type === "run" || HOLDING_CONTAINERS.has(ancestor.type),
        ),
  );
  if (!inside) return undefined;
  const chain = first.ancestors.slice(0, depth + 1);
  for (const container of first.ancestors.slice(depth + 1)) {
    if (
      !HOLDING_CONTAINERS.has(container.type) ||
      !selected.every(({ ancestors }) => ancestors.includes(container))
    )
      break;
    chain.push(container);
  }
  const shared = (side: LeafSpan | undefined) => {
    let level = 0;
    while (level < chain.length && side?.ancestors[level] === chain[level])
      level += 1;
    return level;
  };
  const [before, after] = leavesBeside(spans, at);
  const openStart = shared(before);
  const openEnd = shared(after);
  // The text merges into the insertion on one side at least: a piece of it
  // standing alone would be a second record.
  if (Math.max(openStart, openEnd) <= depth) return undefined;
  let wrapped: InlineNode[] = content.slice();
  for (const container of chain.toReversed())
    wrapped = [rebuildNode(container, wrapped)];
  return { openStart, openEnd, content: asParagraphContent(wrapped) };
};
