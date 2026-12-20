/**
 * The one owner of what a paragraph position that names no `zeroWidthBefore`
 * stands for. Every operation and editor intent resolves an unnamed gap here,
 * by a named default, so two intents at one offset agree on which side of the
 * zero-width leaves there, and of the containers they open or close, the
 * position stands (`gapOwnership.test.ts` keeps them from doing it elsewhere).
 */
import type { Paragraph } from "../model/document";
import { idKey } from "./ids";
import {
  type Gap,
  type InlineNode,
  isParagraphContent,
  type LeafSpan,
  leafSpans,
  zeroWidthLeavesAt,
} from "./leaves";
import { isOpeningMarker, paragraphLogicalText } from "./offsets";
import {
  DOCUMENT_OP_REFUSAL_REASONS,
  type DocumentOpRefusalReason,
} from "./refusal";
import { sameStory } from "./stories";
import type { TextPosition } from "./types";

const isHighSurrogate = (code: number): boolean =>
  code >= 0xd8_00 && code <= 0xdb_ff;
const isLowSurrogate = (code: number): boolean =>
  code >= 0xdc_00 && code <= 0xdf_ff;

/** What a position that states no `zeroWidthBefore` assumes. */
export const ZERO_WIDTH_DEFAULTS: Readonly<{
  /** After every zero-width leaf at the offset: where a range starts. */
  readonly AFTER_ALL: "afterAll";
  /** Before every zero-width leaf at the offset: where a range ends. */
  readonly BEFORE_ALL: "beforeAll";
  /** Where a caret stands: see {@link defaultInsertionGap}. */
  readonly INSERTION: "insertion";
}> = Object.freeze({
  AFTER_ALL: "afterAll",
  BEFORE_ALL: "beforeAll",
  INSERTION: "insertion",
} as const);

/** One of {@link ZERO_WIDTH_DEFAULTS}. */
export type ZeroWidthDefault =
  (typeof ZERO_WIDTH_DEFAULTS)[keyof typeof ZERO_WIDTH_DEFAULTS];

/** A place in a paragraph's offset space that may leave its gap unnamed. */
type GapPosition = { offset: number; zeroWidthBefore?: number | undefined };

/**
 * Containers a caret at their edge stands outside of: an edit names a gap
 * inside one to reach in.
 */
const EDGED_CONTAINERS: ReadonlySet<InlineNode["type"]> = new Set([
  "hyperlink",
  "inlineSdt",
  "inlineWrapper",
]);

const isZeroWidthAt = ({ before, after }: LeafSpan, offset: number): boolean =>
  before.offset === offset && after.offset === offset;

/**
 * The gap an insertion defaults to: before the first zero-width leaf at the
 * offset that opens a range, so a marker opening there stays with what
 * follows it and every other one with what precedes it. A link, content
 * control or wrapper whose edge is at the offset stays whole on its side:
 * the gap is never among its own zero-width leaves there, so a container
 * that opens with a rendered page break or an empty wrapper opens after the
 * gap, as one without them does.
 */
export const defaultInsertionGap = (
  items: readonly InlineNode[],
  offset: number,
): Gap => {
  const leaves = zeroWidthLeavesAt(items, offset);
  const opening = leaves.findIndex(
    (leaf) => isParagraphContent(leaf) && isOpeningMarker(leaf),
  );
  const preferred = opening === -1 ? leaves.length : opening;
  if (leaves.length === 0) return { offset, zeroWidthBefore: preferred };
  // Each edged container holding a leaf here: its first and last leaves,
  // and the indices of the first and last of them here.
  type Extent = {
    first: LeafSpan;
    last: LeafSpan;
    here?: { first: number; last: number };
  };
  const extents = new Map<InlineNode, Extent>();
  for (const span of leafSpans(items))
    for (const ancestor of span.ancestors) {
      if (!EDGED_CONTAINERS.has(ancestor.type)) continue;
      const extent = extents.get(ancestor) ?? { first: span, last: span };
      extent.last = span;
      if (isZeroWidthAt(span, offset)) {
        const index = span.before.zeroWidthBefore;
        extent.here = { first: extent.here?.first ?? index, last: index };
      }
      extents.set(ancestor, extent);
    }
  let low = 0;
  let high = leaves.length;
  const whole: { first: number; last: number }[] = [];
  for (const { first, last, here } of extents.values()) {
    if (here === undefined) continue;
    const opens = isZeroWidthAt(first, offset);
    const closes = isZeroWidthAt(last, offset);
    if (opens && closes) whole.push(here);
    else if (opens) high = Math.min(high, here.first);
    else if (closes) low = Math.max(low, here.last + 1);
  }
  let gap = Math.min(Math.max(preferred, low), high);
  // A container whose leaves all stand here falls inside the gap only when
  // it holds the opening marker: it goes after the gap with that marker.
  for (const { first, last } of whole)
    if (first < gap && gap <= last) gap = first;
  return { offset, zeroWidthBefore: gap };
};

/** The gap a position names, or the one `fallback` gives it in `items`. */
export const gapOf = (
  items: readonly InlineNode[],
  { offset, zeroWidthBefore }: GapPosition,
  fallback: ZeroWidthDefault,
): Gap => {
  if (zeroWidthBefore !== undefined) return { offset, zeroWidthBefore };
  switch (fallback) {
    case ZERO_WIDTH_DEFAULTS.AFTER_ALL:
      return {
        offset,
        zeroWidthBefore: zeroWidthLeavesAt(items, offset).length,
      };
    case ZERO_WIDTH_DEFAULTS.BEFORE_ALL:
      return gapBeforeAll({ offset });
    case ZERO_WIDTH_DEFAULTS.INSERTION:
      return defaultInsertionGap(items, offset);
    default: {
      const unreachable: never = fallback;
      return unreachable;
    }
  }
};

/**
 * The gap a position names, or the one before every zero-width leaf at its
 * offset: {@link gapOf} with `beforeAll`, which reads no content.
 */
export const gapBeforeAll = ({
  offset,
  zeroWidthBefore,
}: GapPosition): Gap => ({
  offset,
  zeroWidthBefore: zeroWidthBefore ?? 0,
});

/**
 * Whether a position names a gap past some zero-width leaf at its offset.
 * It reads only what the position names: an unnamed one names none.
 */
export const namesZeroWidthLeaf = ({ zeroWidthBefore }: GapPosition): boolean =>
  zeroWidthBefore !== undefined && zeroWidthBefore > 0;

/**
 * How two gaps at one offset compare without their paragraph, as sequencing
 * transforms compare them: by their zero-width leaves when both name them;
 * an unnamed gap is the one before every zero-width leaf, but only against
 * a gap that names none either. Undefined when that cannot be told.
 *
 * This reading ignores the default an unnamed gap resolves by
 * ({@link ZERO_WIDTH_DEFAULTS}): an unnamed insertion at an offset holding
 * a closing marker, or an unnamed text insertion at one holding any leaf,
 * stands past a leaf, where a named gap before them all does not. Only the
 * paragraph tells those apart.
 */
export const compareGapsWithoutParagraph = (
  left: GapPosition,
  right: GapPosition,
): -1 | 0 | 1 | undefined => {
  if (left.zeroWidthBefore === undefined || right.zeroWidthBefore === undefined)
    return namesZeroWidthLeaf(left) || namesZeroWidthLeaf(right)
      ? undefined
      : 0;
  if (left.zeroWidthBefore === right.zeroWidthBefore) return 0;
  return left.zeroWidthBefore < right.zeroWidthBefore ? -1 : 1;
};

/**
 * The gap two ends of a selection in one paragraph stand at when they select
 * nothing, or `undefined` when they select something: ends naming two
 * stories or paragraphs always do. An end that names no
 * gap stands where a deletion takes it, a start after the zero-width leaves at
 * its offset and an end before them, so with one end unnamed the two meet or
 * cross: the caret stands at the gap the other end names. With neither named
 * it stands at the default insertion gap.
 */
export const caretGapOf = (
  items: readonly InlineNode[],
  from: GapPosition & Partial<Pick<TextPosition, "story" | "blockId">>,
  to: GapPosition & Partial<Pick<TextPosition, "story" | "blockId">>,
): Gap | undefined => {
  if (
    from.offset !== to.offset ||
    (from.story !== undefined &&
      to.story !== undefined &&
      !sameStory(from.story, to.story)) ||
    (from.blockId !== undefined &&
      to.blockId !== undefined &&
      idKey(from.blockId) !== idKey(to.blockId))
  )
    return undefined;
  if (
    from.zeroWidthBefore !== undefined &&
    to.zeroWidthBefore !== undefined &&
    from.zeroWidthBefore !== to.zeroWidthBefore
  )
    return undefined;
  return gapOf(
    items,
    from.zeroWidthBefore === undefined ? to : from,
    ZERO_WIDTH_DEFAULTS.INSERTION,
  );
};

/** The gap a position names, or why it names none in this paragraph. */
type ResolveGapOptions = {
  paragraph: Paragraph;
  position: TextPosition;
  fallback: ZeroWidthDefault;
};
export const resolveGap = ({
  paragraph,
  position,
  fallback,
}: ResolveGapOptions): Gap | DocumentOpRefusalReason => {
  const text = paragraphLogicalText(paragraph);
  const { offset, zeroWidthBefore } = position;
  if (!Number.isInteger(offset) || offset < 0 || offset > text.length) {
    return DOCUMENT_OP_REFUSAL_REASONS.INVALID_OFFSET;
  }
  if (
    offset > 0 &&
    offset < text.length &&
    isHighSurrogate(text.charCodeAt(offset - 1)) &&
    isLowSurrogate(text.charCodeAt(offset))
  ) {
    return DOCUMENT_OP_REFUSAL_REASONS.SPLITS_SURROGATE_PAIR;
  }
  if (
    zeroWidthBefore !== undefined &&
    !(
      Number.isInteger(zeroWidthBefore) &&
      zeroWidthBefore >= 0 &&
      zeroWidthBefore <= zeroWidthLeavesAt(paragraph.content, offset).length
    )
  )
    return DOCUMENT_OP_REFUSAL_REASONS.INVALID_OFFSET;
  return gapOf(paragraph.content, position, fallback);
};
