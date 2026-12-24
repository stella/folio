import type { Fragment, Layout, Page } from "./types";

function isFlowFragment(fragment: Fragment): boolean {
  switch (fragment.kind) {
    case "paragraph":
      return true;
    case "table":
      return !fragment.isFloating;
    case "image":
      return !fragment.isAnchored;
    case "textBox":
      return !fragment.isPositioned;
    default: {
      const exhaustive: never = fragment;
      return exhaustive;
    }
  }
}

const hasColumns = (page: Page): boolean => (page.columns?.count ?? 1) > 1;

/** A layout, and the height the notes on each page need, by page number. */
export type NotedLayout = {
  layout: Layout;
  noteDemands: ReadonlyMap<number, number>;
};

type NoteRoom = {
  noted: NotedLayout;
  /** The room the caller asks for on a page with notes, by page number. */
  callerFloors: ReadonlyMap<number, number> | undefined;
};

/** The room to reserve for a page's own notes; one column makes it itself. */
const roomNeeded = (page: Page, { noted, callerFloors }: NoteRoom): number =>
  (page.footnoteIds?.length ?? 0) === 0
    ? 0
    : Math.max(
        callerFloors?.get(page.number) ?? 0,
        hasColumns(page) ? (noted.noteDemands.get(page.number) ?? 0) : 0,
      );

/** Whether body text of a page in columns runs into its own notes. */
const runsIntoNotes = (page: Page, room: NoteRoom): boolean => {
  const needed = roomNeeded(page, room);
  if (needed === 0 || !hasColumns(page)) return false;
  const bodyBottom = page.size.h - page.margins.bottom - needed;
  return page.fragments.some(
    (fragment) =>
      isFlowFragment(fragment) && fragment.y + fragment.height > bodyBottom,
  );
};

const hasTextInNotes = (room: NoteRoom): boolean =>
  room.noted.layout.pages.some((page) => runsIntoNotes(page, room));

/**
 * The reserve to try after `floor` left text in the notes: what the notes need,
 * or, when they had that, the whole body. What starts a page is placed whether
 * it fits or not, and only a full page then keeps more notes away from it.
 */
const roomAfter = (floor: number, page: Page, room: NoteRoom): number => {
  const needed = roomNeeded(page, room);
  return needed > floor
    ? needed
    : page.size.h - page.margins.top - page.margins.bottom;
};

/**
 * The layout with no more room reserved than each page's own notes need: a
 * page may have been laid out with room for notes that then left it.
 */
const withOwnRoom = (room: NoteRoom): Layout => {
  const { layout } = room.noted;
  let pagesChanged = false;
  const pages = layout.pages.map((page) => {
    const { footnoteReservedHeight: reserved, ...rest } = page;
    if (reserved === undefined) return page;
    if ((page.footnoteIds?.length ?? 0) === 0) {
      pagesChanged = true;
      return rest;
    }
    const needed = roomNeeded(page, room);
    if (!hasColumns(page) || needed === 0 || needed >= reserved) {
      return page;
    }
    pagesChanged = true;
    return { ...rest, footnoteReservedHeight: needed };
  });

  if (!pagesChanged) {
    return layout;
  }
  return { ...layout, pages };
};

/** Names what a page starts with: pages with one name mostly lay out alike. */
const pageStart = ({ fragments }: Page): string => {
  const first = fragments.find(isFlowFragment);
  switch (first?.kind) {
    case undefined:
      return "";
    case "paragraph":
      return `${first.blockId}:${first.fromLine}`;
    case "table":
      return JSON.stringify([
        first.blockId,
        first.fromRow,
        first.topClip,
        first.opening,
        first.cellBands,
      ]);
    case "image":
    case "textBox":
      return String(first.blockId);
    default: {
      const exhaustive: never = first;
      return exhaustive;
    }
  }
};

/** Layouts to settle in: many more than any document seen has taken. */
const settlingLimit = ({ pages }: Layout): number =>
  pages.reduce(
    (count, { fragments, footnoteIds }) =>
      count + 1 + fragments.length + (footnoteIds?.length ?? 0),
    1,
  );

type RunLayout = (reserveFloors: Map<number, number>) => NotedLayout;

type ReserveAlikeOptions = {
  room: NoteRoom;
  floors: ReadonlyMap<number, number>;
  /** The first page that is not settled. */
  from: number;
  runLayout: RunLayout;
};

/**
 * Reserve on every page in columns the room of the largest notes on any of
 * them. It wastes room, but text stays out of the notes wherever they come to
 * stand. The reserves only grow, so this ends.
 */
const reserveAlike = ({
  room: { noted: unsettled, callerFloors },
  floors,
  from,
  runLayout,
}: ReserveAlikeOptions): NoteRoom => {
  let room: NoteRoom = { noted: unsettled, callerFloors };
  let reserved = new Map(
    [...floors].filter(([pageNumber]) => pageNumber < from),
  );
  let largest = 0;
  while (hasTextInNotes(room)) {
    const inColumns = room.noted.layout.pages.filter(
      (page) => page.number >= from && hasColumns(page),
    );
    const next = new Map(reserved);
    let changes = false;
    for (const page of inColumns) {
      largest = Math.max(largest, roomNeeded(page, room));
    }
    for (const page of inColumns) {
      const { number } = page;
      const floor = next.get(number) ?? 0;
      const following = runsIntoNotes(page, room)
        ? Math.max(largest, roomAfter(floor, page, room))
        : Math.max(largest, floor);
      changes ||= following !== floor;
      next.set(number, following);
    }
    if (!changes) break;
    reserved = next;
    room = { noted: runLayout(next), callerFloors };
  }
  return room;
};

type ReflowFootnoteColumnsOptions = {
  initial: NotedLayout;
  initialReserveFloors?: ReadonlyMap<number, number>;
  runLayout: RunLayout;
};

/**
 * Re-run a multi-column layout until its body flow clears the shared footnote
 * band. Columns placed before a note is met do not know its height, so a page
 * may need its notes' room reserved before it starts.
 *
 * Pages settle from the front. A page starts with the same content for as long
 * as no page before it gets another reserve, so what is learned about it holds
 * until then: a reserve that was too low is not tried again, and one that is
 * higher than its notes need is lowered to the need once. The first page that
 * changes therefore settles after finitely many layouts, and then stays. The
 * pages after it start anew from what their own notes need, or from the reserve
 * that content starting a page alike has needed before.
 */
export function reflowFootnoteColumns({
  initial,
  initialReserveFloors,
  runLayout,
}: ReflowFootnoteColumnsOptions): Layout {
  let room: NoteRoom = { noted: initial, callerFloors: initialReserveFloors };
  let floors: ReadonlyMap<number, number> = initialReserveFloors ?? new Map();
  /** The highest reserve that was too low for a page, by page number. */
  let tooLow = new Map<number, number>();
  /**
   * The same by what a page starts with, and the reserve needed instead. Only
   * a higher one replaces it, so this does not go round either.
   */
  const learned = new Map<string, { tooLow: number; needed: number }>();

  let layoutsLeft = settlingLimit(initial.layout);
  while (hasTextInNotes(room)) {
    const nextFloors = new Map<number, number>();
    const nextTooLow = new Map<number, number>();
    let firstChanged: number | undefined;
    for (const page of room.noted.layout.pages) {
      const { number } = page;
      const floor = floors.get(number) ?? 0;
      const needed = roomNeeded(page, room);
      const overlaps = runsIntoNotes(page, room);
      const start = pageStart(page);
      let known = learned.get(start);
      if (overlaps && floor > (known?.tooLow ?? -1)) {
        known = { tooLow: floor, needed: roomAfter(floor, page, room) };
        learned.set(start, known);
      }
      // What the notes need may be too low without them: they leave the page
      // that keeps their room, and return to the page that does not.
      const suits =
        known && needed <= known.tooLow
          ? Math.max(known.tooLow, known.needed)
          : needed;
      let next = suits;
      if (firstChanged === undefined) {
        const failed = overlaps ? floor : (tooLow.get(number) ?? -1);
        if (failed >= 0) nextTooLow.set(number, failed);
        const improves = overlaps ? suits > floor : suits < floor;
        next = improves && suits > failed ? suits : floor;
        if (next !== floor) firstChanged = number;
      }
      if (next > 0) nextFloors.set(number, next);
    }
    // Text still in the notes stands there with the whole body reserved: what
    // starts the page is too high for its own notes.
    if (firstChanged === undefined) break;
    if (layoutsLeft === 0) {
      room = reserveAlike({ room, floors, from: firstChanged, runLayout });
      break;
    }
    layoutsLeft -= 1;
    floors = nextFloors;
    tooLow = nextTooLow;
    room = { ...room, noted: runLayout(nextFloors) };
  }
  return withOwnRoom(room);
}
