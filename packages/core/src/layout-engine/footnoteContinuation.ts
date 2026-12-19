/**
 * A footnote taller than the room its page leaves continues on the next page.
 *
 * The note's reference line keeps its page as long as the note's first lines
 * fit below it, and the note fills what is left of the page. What remains opens
 * the next page's note area, ahead of that page's own notes, and the body there
 * moves up to make room. A note never breaks through a line: each page shows a
 * window of the note between two line bottoms, and widow/orphan control in the
 * note's paragraphs keeps two of their lines on each side of a break. A page
 * whose area opens with the rest of a note opens it with the
 * `w:continuationSeparator` story (§17.11.23) instead of the `w:separator` one.
 */

import { measuredLineAdvance } from "./lineFlow";
import { noteSpaceBefore } from "./measure/storyParagraphSpacing";
import type {
  FlowBlock,
  FootnoteContent,
  FootnoteSeparatorBand,
  FootnoteWindow,
  Layout,
  Measure,
  Page,
} from "./types";
import { FOOTNOTE_ENTRY_MARGIN_BOTTOM, footnoteSeparatorBandOf } from "./types";

/** The most of a page a note may claim, keeping body beside its reference. */
const NOTE_SHARE_OF_PAGE = 0.75;
const EPSILON = 0.01;

type PageBox = Pick<Page, "size" | "margins">;

const contentHeightOf = (page: PageBox): number =>
  page.size.h - page.margins.top - page.margins.bottom;

const noteShareOf = (contentHeight: number): number =>
  Math.max(0, contentHeight) * NOTE_SHARE_OF_PAGE;

type NoteContent = Pick<FootnoteContent, "measures" | "height"> &
  Partial<Pick<FootnoteContent, "blocks">>;

/** What each note's reference reserves on a page of this content height. */
export const footnoteReservationHeights = (
  heights: ReadonlyMap<number, number>,
  contentHeight: number,
): Map<number, number> => {
  const share = noteShareOf(contentHeight);
  const reserved = new Map<number, number>();
  for (const [id, height] of heights) {
    reserved.set(id, Math.min(height, share));
  }
  return reserved;
};

const blockHeight = (measure: Measure): number => {
  if (measure.kind === "paragraph" || measure.kind === "table") {
    return measure.totalHeight;
  }
  return measure.kind === "image" || measure.kind === "textBox"
    ? measure.height
    : 0;
};

/** Widow/orphan control holds unless the paragraph turns it off. */
const keepsTwoLines = (block: FlowBlock | undefined): boolean =>
  block?.kind === "paragraph" && block.attrs?.widowControl !== false;

/** One block of a note, in the note's own heights. */
export type NoteBlockExtent = {
  /** Below each line of a paragraph or each row of a table; none otherwise. */
  readonly partBottoms: readonly number[];
  readonly bottom: number;
};

/**
 * Where each of a note's blocks ends, and each of its lines or rows: the
 * heights a window of the note is cut at.
 */
export const footnoteBlockExtents = (
  content: NoteContent,
): NoteBlockExtent[] => {
  let top = 0;
  return content.measures.map((measure, index) => {
    const partBottoms: number[] = [];
    let bottom = top + noteSpaceBefore(content.blocks?.[index], measure);
    if (measure.kind === "paragraph") {
      for (const line of measure.lines) {
        bottom += measuredLineAdvance(line);
        partBottoms.push(bottom);
      }
    } else if (measure.kind === "table") {
      for (const row of measure.rows) {
        bottom += row.height;
        partBottoms.push(bottom);
      }
    }
    top += blockHeight(measure);
    return { partBottoms, bottom: top };
  });
};

/** Where a block can be cut inside itself: below a line or below a row. */
const inBlockBreakOffsets = (
  { partBottoms }: NoteBlockExtent,
  block: FlowBlock | undefined,
): number[] => {
  // Under widow/orphan control a cut leaves two lines on either side.
  const minimum = keepsTwoLines(block) ? 2 : 1;
  return partBottoms.filter(
    (_, index) =>
      index + 1 >= minimum && partBottoms.length - (index + 1) >= minimum,
  );
};

/** Every height a window of the note may end at, ascending, the note's end last. */
export const footnoteBreakOffsets = (content: NoteContent): number[] => {
  const offsets: number[] = [];
  for (const [index, extent] of footnoteBlockExtents(content).entries()) {
    offsets.push(...inBlockBreakOffsets(extent, content.blocks?.[index]));
    offsets.push(extent.bottom);
  }
  offsets.push(content.height);
  return [...new Set(offsets)].toSorted((a, b) => a - b);
};

/** Whether a page's window of a note shows the line, row or block ending at `bottom`. */
export const footnoteWindowShows = (
  window: FootnoteWindow,
  bottom: number,
): boolean => bottom > window.from + EPSILON && bottom <= window.to + EPSILON;

/**
 * The least of each note that must fit below its reference for the reference
 * line to keep its page: the note's first lines up to its first allowed cut,
 * counted as `heights` counts the whole note (with the entry's own margin).
 */
export const footnoteHeadHeights = (
  contentById: ReadonlyMap<number, NoteContent>,
  heights: ReadonlyMap<number, number>,
): Map<number, number> => {
  const heads = new Map<number, number>();
  for (const [id, height] of heights) {
    const content = contentById.get(id);
    const firstCut = content ? footnoteBreakOffsets(content).at(0) : undefined;
    if (content === undefined || firstCut === undefined) {
      heads.set(id, height);
      continue;
    }
    heads.set(id, Math.min(height, firstCut + height - content.height));
  }
  return heads;
};

type Entry = { noteId: number; from: number };

const bodyBottomOf = (page: Page): number => {
  let bottom = 0;
  for (const fragment of page.fragments) {
    bottom = Math.max(
      bottom,
      fragment.y + ("height" in fragment ? fragment.height : 0),
    );
  }
  return Math.max(0, bottom - page.margins.top);
};

type PlanOptions = {
  pages: readonly Page[];
  contentById: ReadonlyMap<number, NoteContent>;
  /** Pages already added past the last body page for a note's rest. */
  trailingPages?: number;
  /**
   * The band of the `w:continuationSeparator` story, which opens the area of
   * a page that continues a note; absent, such a page opens with its own band.
   */
  continuationSeparator?: FootnoteSeparatorBand | undefined;
};

export type FootnoteContinuationPlan = {
  /** A page number's notes and their height, for each page the plan changes. */
  pages: Map<
    number,
    {
      ids: number[];
      windows: FootnoteWindow[];
      height: number;
      /** The continuation band the area opens with, when it continues a note. */
      separator: FootnoteSeparatorBand | undefined;
    }
  >;
  /** The note demand a carried note gives a page before the body is placed. */
  carriedHeights: Map<number, number>;
  /** Pages the rest of a note still needs beyond the ones laid out. */
  extraPages: number;
  /** How many pages past the last body page the layout should add. */
  trailingPages: number;
};

type PlaceOptions = {
  entries: readonly Entry[];
  /** What the page leaves for its notes after the body. */
  room: number;
  /** What the same page would leave with no body at all. */
  fullRoom: number;
  contentById: ReadonlyMap<number, NoteContent>;
  /** Height of the separator story the note area opens with. */
  separatorHeight: number;
};

/** What of these notes fits a page's room, and what goes on to the next page. */
const placeEntries = ({
  entries,
  room,
  fullRoom,
  contentById,
  separatorHeight,
}: PlaceOptions) => {
  const ids: number[] = [];
  const windows: FootnoteWindow[] = [];
  const rest: Entry[] = [];
  let left = room;
  let cut = false;
  let height = separatorHeight;
  for (const { noteId, from } of entries) {
    const content = contentById.get(noteId);
    if (!content) continue;
    if (cut) {
      rest.push({ noteId, from });
      continue;
    }
    const remaining = content.height - from;
    if (remaining + FOOTNOTE_ENTRY_MARGIN_BOTTOM <= left + EPSILON) {
      ids.push(noteId);
      if (from > 0) windows.push({ noteId, from, to: content.height });
      left -= remaining + FOOTNOTE_ENTRY_MARGIN_BOTTOM;
      height += remaining + FOOTNOTE_ENTRY_MARGIN_BOTTOM;
      continue;
    }
    const start = from + EPSILON;
    const offsets = footnoteBreakOffsets(content).filter(
      (offset) => offset > start,
    );
    let fitting: number | undefined;
    for (const offset of offsets) {
      if (offset - from <= left + EPSILON) fitting = offset;
    }
    // A line taller than any page still has to show somewhere. One that only
    // lacks room here waits for a later page instead of covering the body.
    const next = offsets.at(0);
    const oversized =
      ids.length === 0 &&
      next !== undefined &&
      next - from > fullRoom + EPSILON;
    const to = fitting ?? (oversized ? next : undefined);
    cut = true;
    if (to === undefined) {
      rest.push({ noteId, from });
      continue;
    }
    ids.push(noteId);
    windows.push({ noteId, from, to });
    height += to - from + FOOTNOTE_ENTRY_MARGIN_BOTTOM;
    if (to < content.height - EPSILON) rest.push({ noteId, from: to });
  }
  return { ids, windows, rest, height: ids.length === 0 ? 0 : height };
};

/** Where each note's windows fall, given how the body laid out. */
export const planFootnoteContinuation = ({
  pages,
  contentById,
  trailingPages = 0,
  continuationSeparator,
}: PlanOptions): FootnoteContinuationPlan => {
  const plan: FootnoteContinuationPlan = {
    pages: new Map(),
    carriedHeights: new Map(),
    extraPages: 0,
    trailingPages,
  };
  const last = pages.at(-1);
  if (!last) return plan;
  // A page's area opens with the separator story, or with the continuation
  // separator story when its first note is the rest of one from a page before.
  const continuationBandFor = (
    entries: readonly Entry[],
  ): FootnoteSeparatorBand | undefined =>
    (entries[0]?.from ?? 0) > 0 ? continuationSeparator : undefined;
  const bandFor = (page: Page, entries: readonly Entry[]) =>
    continuationBandFor(entries) ?? footnoteSeparatorBandOf(page);

  // Every page the rest will reach reserves its share now, so the body does
  // not have to find them one layout at a time.
  const reserveFor = (entries: readonly Entry[], fromPage: number) => {
    let needed = bandFor(pages[fromPage - 1] ?? last, entries).height;
    for (const { noteId, from } of entries) {
      const height = contentById.get(noteId)?.height ?? from;
      needed += height - from + FOOTNOTE_ENTRY_MARGIN_BOTTOM;
    }
    for (let next = fromPage; needed > EPSILON; next += 1) {
      const share = noteShareOf(contentHeightOf(pages[next - 1] ?? last));
      if (share <= EPSILON) {
        // A page with no content area takes nothing, and none past the end will.
        if (next > pages.length) break;
        continue;
      }
      plan.carriedHeights.set(next, Math.min(needed, share));
      needed -= share;
    }
  };

  let carried: Entry[] = [];
  for (const page of pages) {
    const own = (page.footnoteIds ?? []).map((noteId) => ({ noteId, from: 0 }));
    const entries = [...carried, ...own];
    const separatorHeight = bandFor(page, entries).height;
    const fullRoom = contentHeightOf(page) - separatorHeight;
    const placed = placeEntries({
      entries,
      room: fullRoom - bodyBottomOf(page),
      fullRoom,
      contentById,
      separatorHeight,
    });
    if (carried.length > 0 || placed.rest.length > 0) {
      plan.pages.set(page.number, {
        ids: placed.ids,
        windows: placed.windows,
        height: placed.height,
        separator: continuationBandFor(entries),
      });
    }
    carried = placed.rest;
    if (carried.length > 0) reserveFor(carried, page.number + 1);
  }
  while (carried.length > 0) {
    plan.extraPages += 1;
    const separatorHeight = bandFor(last, carried).height;
    const fullRoom = contentHeightOf(last) - separatorHeight;
    carried = placeEntries({
      entries: carried,
      room: fullRoom,
      fullRoom,
      contentById,
      separatorHeight,
    }).rest;
  }

  let surplus = 0;
  if (plan.extraPages === 0) {
    const noteOn = (page: Page) =>
      plan.pages.get(page.number)?.ids.length ?? page.footnoteIds?.length ?? 0;
    for (const page of pages.slice(pages.length - trailingPages).toReversed()) {
      if (page.fragments.length > 0 || noteOn(page) > 0) break;
      surplus += 1;
    }
  }
  plan.trailingPages = trailingPages + plan.extraPages - surplus;
  return plan;
};

/** Whether a layout was made with what this plan asks for. */
export const footnoteContinuationSettled = (
  used: {
    carriedHeights: ReadonlyMap<number, number> | undefined;
    trailingPages: number;
  },
  plan: FootnoteContinuationPlan,
): boolean => {
  if (used.trailingPages !== plan.trailingPages) return false;
  if ((used.carriedHeights?.size ?? 0) !== plan.carriedHeights.size) {
    return false;
  }
  for (const [page, height] of plan.carriedHeights) {
    if (Math.abs((used.carriedHeights?.get(page) ?? -1) - height) > EPSILON) {
      return false;
    }
  }
  return true;
};

/** The pages with a plan's note windows. */
export const applyFootnoteContinuation = (
  pages: readonly Page[],
  plan: FootnoteContinuationPlan,
): Page[] =>
  pages.map((page) => {
    const placed = plan.pages.get(page.number);
    if (!placed) return page;
    const next: Page = {
      ...page,
      footnoteIds: placed.ids,
      footnoteReservedHeight: placed.height,
    };
    if (placed.windows.length > 0) next.footnoteWindows = placed.windows;
    if (placed.separator !== undefined) {
      next.footnoteSeparator = placed.separator;
    }
    return next;
  });

/** Layout rounds a plan's reservations get to settle before it is applied. */
const MAX_CONTINUATION_ROUNDS = 4;

type SettleOptions = {
  /** The layout made with `used`. */
  layout: Layout;
  contentById: ReadonlyMap<number, NoteContent>;
  /** The band of the `w:continuationSeparator` story, when it was measured. */
  continuationSeparator?: FootnoteSeparatorBand | undefined;
  /** What the layout was made with. */
  used: {
    carriedHeights: Map<number, number> | undefined;
    trailingPages: number;
  };
  /** Lays the document out again with these carried notes and trailing pages. */
  relayout: (
    carriedHeights: Map<number, number> | undefined,
    trailingPages: number,
  ) => Layout;
};

/**
 * Lays the document out until its notes' windows settle, then gives each page
 * its windows. The editor and the headless layout share this loop, so both
 * continue a note on the same pages.
 */
export const settleFootnoteContinuation = ({
  layout,
  contentById,
  continuationSeparator,
  used,
  relayout,
}: SettleOptions): { layout: Layout; changed: boolean } => {
  let current = layout;
  let { carriedHeights, trailingPages } = used;
  const relayoutWith = (
    nextCarried: Map<number, number> | undefined,
    nextTrailing: number,
  ) => {
    current = relayout(nextCarried, nextTrailing);
    carriedHeights = nextCarried;
    trailingPages = nextTrailing;
  };
  const plan = () =>
    planFootnoteContinuation({
      pages: current.pages,
      contentById,
      trailingPages,
      continuationSeparator,
    });
  // A re-layout can move a reference, so the carried notes settle over a few
  // rounds; the last plan is applied however far they got.
  let continuation = plan();
  for (
    let round = 0;
    round < MAX_CONTINUATION_ROUNDS &&
    !footnoteContinuationSettled(
      { carriedHeights, trailingPages },
      continuation,
    );
    round += 1
  ) {
    relayoutWith(continuation.carriedHeights, continuation.trailingPages);
    continuation = plan();
  }
  // Whatever the rounds left, every line of every note has a page: with the
  // carried notes held, more pages only extend the end of the document.
  while (continuation.extraPages > 0) {
    relayoutWith(carriedHeights, continuation.trailingPages);
    continuation = plan();
  }
  if (continuation.pages.size === 0) {
    return { layout: current, changed: false };
  }
  return {
    layout: {
      ...current,
      pages: applyFootnoteContinuation(current.pages, continuation),
    },
    changed: true,
  };
};
