/**
 * Bookmark markers a table holds beside its rows, or a row beside its cells
 * ({@link PositionedBookmarkMarker}), kept in place when rows or cells come
 * and go. A marker's index counts the siblings before it, so an edit that
 * adds or removes siblings moves it: a start stays before the sibling that
 * followed it, as the bookmark it opens selects that sibling, and an end
 * stays after the sibling that preceded it. Captured XML stays before the
 * next surviving sibling. Where a marker's sibling is gone, the marker
 * stands where it was, among the siblings that remain.
 */
import type {
  PositionedBookmarkMarker,
  PositionedMoveRangeMarker,
  SdtProperties,
  Table,
  TableCell,
  TableContentCarrier,
  TablePreservedMarkup,
  TableRow,
} from "../model/document";
import { structurallyEqual } from "./equality";
import { idKey, paragraphIdsIn } from "./ids";

type Wrapped = {
  carrierStack?: TableContentCarrier[];
  contentControls?: SdtProperties[];
};

const carriers = (item: Wrapped | undefined): TableContentCarrier[] =>
  item?.carrierStack ??
  (item?.contentControls ?? []).map((properties) => ({
    type: "sdt",
    properties,
  }));

const sameCarrier = (left: TableContentCarrier, right: TableContentCarrier) =>
  left.type === "customXml"
    ? right.type === "customXml" && left.wrapper.id === right.wrapper.id
    : right.type === "sdt" &&
      structurallyEqual(left.properties, right.properties);

const sharedDepth = (
  left: readonly TableContentCarrier[],
  right: readonly TableContentCarrier[],
): number => {
  let depth = 0;
  for (const [index, carrier] of left.entries()) {
    const peer = right[index];
    if (peer === undefined || !sameCarrier(carrier, peer)) break;
    depth += 1;
  }
  return depth;
};

type InheritCarriersOptions<T> = {
  siblings: T[];
  origins: readonly (number | null)[];
  preserveCarriers?: ReadonlySet<T> | undefined;
};
/** A new sibling between two members of one wrapper stays inside it. */
const inheritCarriers = <T extends TableRow | TableCell>({
  siblings,
  origins,
  preserveCarriers,
}: InheritCarriersOptions<T>): T[] => {
  if (!origins.includes(null)) return siblings;
  let changed = false;
  const next = [...siblings];
  for (let start = 0; start < siblings.length; start++) {
    if (origins[start] !== null) continue;
    const left = carriers(siblings[start - 1]);
    let end = start + 1;
    while (origins[end] === null) end += 1;
    const right = carriers(siblings[end]);
    const depth = sharedDepth(left, right);
    if (depth > 0) {
      const inherited = left.slice(0, depth);
      for (let index = start; index < end; index++) {
        const sibling = siblings[index];
        if (sibling === undefined || preserveCarriers?.has(sibling)) continue;
        const existing = carriers(sibling);
        const shared = sharedDepth(inherited, existing);
        if (shared === inherited.length) continue;
        const carrierStack = [...inherited, ...existing.slice(shared)];
        const contentControls = carrierStack.flatMap((carrier) =>
          carrier.type === "sdt" ? [carrier.properties] : [],
        );
        changed = true;
        next[index] = {
          ...sibling,
          ...(contentControls.length === 0 ? {} : { contentControls }),
          // Preserve the model's legacy SDT-only representation when the
          // neighbors have no recorded mixed order.
          ...(sibling.carrierStack === undefined &&
          siblings[start - 1]?.carrierStack === undefined &&
          siblings[end]?.carrierStack === undefined
            ? {}
            : { carrierStack }),
        };
      }
    }
    start = end - 1;
  }
  return changed ? next : siblings;
};

/**
 * For each sibling after an edit, the index of the sibling before it that it
 * continues, or `null` for a new one. A sibling continues the latest one
 * whose paragraphs it holds: a row that takes over a removed row's merged
 * cells holds both rows' paragraphs, and it is the later one.
 */
type OriginsOptions<T extends TableRow | TableCell> = {
  before: readonly T[];
  after: readonly T[];
  fresh?: (item: T) => boolean;
};
const originsOf = <T extends TableRow | TableCell>({
  before,
  after,
  fresh,
}: OriginsOptions<T>): (number | null)[] => {
  const owner = new Map<string, number>();
  for (const [index, sibling] of before.entries()) {
    if (fresh?.(sibling)) continue;
    for (const id of paragraphIdsIn(sibling)) owner.set(idKey(id), index);
  }
  return after.map((sibling) => {
    let origin: number | null = null;
    for (const id of paragraphIdsIn(sibling)) {
      const index = owner.get(idKey(id));
      if (index !== undefined && (origin === null || index > origin))
        origin = index;
    }
    return origin;
  });
};

const beforeFollowingSibling = (
  index: number,
  origins: readonly (number | null)[],
): number => {
  const following = origins.findIndex(
    (origin) => origin !== null && origin >= index,
  );
  return following === -1 ? origins.length : following;
};

type GapDestinations = {
  origins: readonly (number | null)[];
  siblings: readonly Wrapped[];
};

/** Keep positioned children beside siblings that share their wrapper. */
const relocatedIndex = (
  item: Wrapped & { index: number },
  { origins, siblings }: GapDestinations,
  sticksLeft: boolean,
): number => {
  const { index } = item;
  const right = beforeFollowingSibling(index, origins);
  const left =
    origins.findLastIndex((origin) => origin !== null && origin < index) + 1;
  if (left === right) return left;
  const wrapper = carriers(item);
  if (wrapper.length > 0) {
    const leftDepth = sharedDepth(wrapper, carriers(siblings[left - 1]));
    const rightDepth = sharedDepth(wrapper, carriers(siblings[right]));
    if (leftDepth !== rightDepth) return leftDepth > rightDepth ? left : right;
  }
  return sticksLeft ? left : right;
};

/** Starts and ends of one range share an id within their family. */
const RANGE_FAMILIES = {
  bookmarkStart: "bookmark",
  bookmarkEnd: "bookmark",
  moveFromRangeStart: "moveFrom",
  moveFromRangeEnd: "moveFrom",
  moveToRangeStart: "moveTo",
  moveToRangeEnd: "moveTo",
} as const satisfies Record<
  (PositionedBookmarkMarker | PositionedMoveRangeMarker)["marker"]["type"],
  string
>;

/** `markers`, indexed among the siblings `origins` describes. */
const relocated = <
  Marker extends PositionedBookmarkMarker | PositionedMoveRangeMarker,
>(
  markers: Marker[],
  destinations: GapDestinations,
): Marker[] => {
  let changed = false;
  const isEnd = (marker: Marker["marker"]) =>
    marker.type === "bookmarkEnd" ||
    marker.type === "moveFromRangeEnd" ||
    marker.type === "moveToRangeEnd";
  const startFamily = (marker: Marker["marker"]) => RANGE_FAMILIES[marker.type];
  // A range collapsed into one gap moves as one: its start sticks right and
  // its end left, so a sibling inserted into that gap would split them in
  // reverse order.
  const rangeKey = (marker: Marker["marker"]) =>
    `${startFamily(marker)}:${marker.id}`;
  const starts = new Map<string, Marker>();
  for (const positioned of markers)
    if (!isEnd(positioned.marker))
      starts.set(rangeKey(positioned.marker), positioned);
  const nextMarkers = markers.map((positioned) => {
    const start = isEnd(positioned.marker)
      ? starts.get(rangeKey(positioned.marker))
      : undefined;
    const collapsedInto = start?.index === positioned.index ? start : undefined;
    const next = relocatedIndex(
      collapsedInto ?? positioned,
      destinations,
      collapsedInto === undefined && isEnd(positioned.marker),
    );
    if (next === positioned.index) return positioned;
    changed = true;
    return { ...positioned, index: next };
  });
  return changed ? nextMarkers : markers;
};

/** Preserve a captured child's gap before the next surviving sibling. */
const relocateCaptured = (
  preserved: TablePreservedMarkup,
  destinations: GapDestinations,
): TablePreservedMarkup => {
  if (preserved.children === undefined) return preserved;
  let changed = false;
  const children = preserved.children.map((child) => {
    const index = relocatedIndex(child, destinations, false);
    if (index === child.index) return child;
    changed = true;
    return { ...child, index };
  });
  return changed ? { ...preserved, children } : preserved;
};

export type MergedTableOwner = { rowIndex: number; cellIndex: number };

export const pendingMergedOwner = (
  table: Table,
): MergedTableOwner | undefined => {
  const change = table.formatting?.gridChange?.geometryChange;
  if (change?.type !== "mergeCells") return undefined;
  const ids = new Set(change.revisionIds);
  for (const [rowIndex, row] of table.rows.entries()) {
    const cellIndex = row.cells.findIndex((cell) =>
      cell.propertyChanges?.some(({ info }) => ids.has(info.id)),
    );
    if (cellIndex !== -1) return { rowIndex, cellIndex };
  }
  return undefined;
};

type RelocateTableMarkupOptions = {
  mergedOwner?: MergedTableOwner | undefined;
  freshCellRevisions?: ReadonlySet<number>;
};

type KeepAbsorbedMoveRangeOptions = {
  source: TableRow;
  owner: TableCell;
  markers: PositionedMoveRangeMarker[];
};

/** An absorbed one-paragraph cell can hold its range inside the merged cell. */
const keepAbsorbedMoveRanges = ({
  source,
  owner,
  markers,
}: KeepAbsorbedMoveRangeOptions) => {
  const previous = source.moveRangeMarkers ?? [];
  let content = owner.content;
  const consumed = new Set<PositionedMoveRangeMarker>();
  for (const [index, open] of previous.entries()) {
    const start = open.marker;
    if (
      (start.type !== "moveFromRangeStart" &&
        start.type !== "moveToRangeStart") ||
      start.colFirst !== undefined ||
      start.colLast !== undefined ||
      start.displacedByCustomXml !== undefined ||
      open.sourceOrder !== undefined ||
      carriers(open).length > 0
    )
      continue;
    const kind = start.type === "moveFromRangeStart" ? "moveFrom" : "moveTo";
    const shiftedStart = markers[index];
    const closingType =
      kind === "moveFrom" ? "moveFromRangeEnd" : "moveToRangeEnd";
    const closeIndex = previous.findIndex(
      (item) =>
        item.marker.type === closingType &&
        item.marker.id === start.id &&
        item.index === open.index + 1 &&
        item.marker.displacedByCustomXml === undefined &&
        item.sourceOrder === undefined &&
        carriers(item).length === 0,
    );
    const shiftedEnd = markers[closeIndex];
    if (
      shiftedStart === undefined ||
      shiftedEnd === undefined ||
      shiftedStart.index !== shiftedEnd.index
    )
      continue;
    const before = source.cells.at(open.index)?.content;
    const payload = before?.at(0);
    if (
      before?.length !== 1 ||
      payload?.type !== "paragraph" ||
      payload.paraId === undefined ||
      payload.content.filter((node) => node.type === kind).length !== 1
    )
      continue;
    const retained = content.findIndex(
      (block) => block.type === "paragraph" && block.paraId === payload.paraId,
    );
    const paragraph = content[retained];
    if (paragraph?.type !== "paragraph") continue;
    content = content.with(retained, {
      ...paragraph,
      content: [start, ...paragraph.content, shiftedEnd.marker],
    });
    consumed.add(shiftedStart);
    consumed.add(shiftedEnd);
  }
  return consumed.size === 0
    ? undefined
    : {
        owner: { ...owner, content },
        markers: markers.filter((marker) => !consumed.has(marker)),
      };
};

/** Keep bookmarks and captured XML in their gaps beside the surviving members. */
export const relocatePositionedMarkers = (
  before: Table,
  after: Table,
  options?: RelocateTableMarkupOptions,
): Table => {
  // A merge keeps its owner's source position even when every original
  // paragraph was replaced, or its content includes paragraphs of later cells.
  const mergedOwner = options?.mergedOwner;
  const rowOrigins = originsOf({ before: before.rows, after: after.rows });
  if (mergedOwner !== undefined)
    rowOrigins[mergedOwner.rowIndex] = mergedOwner.rowIndex;
  const wrappedRows = inheritCarriers({
    siblings: after.rows,
    origins: rowOrigins,
  });
  let rowsChanged = wrappedRows !== after.rows;
  const rows = [...wrappedRows];
  for (const [index, row] of wrappedRows.entries()) {
    const origin = rowOrigins[index] ?? null;
    const source = origin === null ? undefined : before.rows[origin];
    if (
      source === undefined ||
      (row.bookmarks === undefined &&
        row.moveRangeMarkers === undefined &&
        row.preserved === undefined &&
        !row.cells.some(
          (cell) =>
            cell.contentControls !== undefined ||
            cell.carrierStack !== undefined,
        ))
    )
      continue;
    const fresh = options?.freshCellRevisions;
    const cellOrigins = originsOf({
      before: source.cells,
      after: row.cells,
      ...(fresh === undefined
        ? {}
        : {
            fresh: ({ structuralChange }) =>
              structuralChange?.type === "tableCellInsertion" &&
              fresh.has(structuralChange.info.id),
          }),
    });
    if (mergedOwner?.rowIndex === index)
      cellOrigins[mergedOwner.cellIndex] = mergedOwner.cellIndex;
    const preservesContinuations =
      after.formatting?.gridChange?.geometryChange?.type === "mergeCells"
        ? new Set(
            row.cells.filter(
              (cell) => cell.structuralChange?.type === "tableCellInsertion",
            ),
          )
        : undefined;
    let cells = inheritCarriers({
      siblings: row.cells,
      origins: cellOrigins,
      preserveCarriers: preservesContinuations,
    });
    const destinations = { origins: cellOrigins, siblings: cells };
    // Exact row replacements can state their own gaps. Re-address inherited
    // captures against the cells they originally stood beside.
    const markers =
      row.bookmarks !== undefined &&
      structurallyEqual(row.bookmarks, source.bookmarks)
        ? relocated(row.bookmarks, destinations)
        : row.bookmarks;
    const preserved =
      row.preserved !== undefined &&
      structurallyEqual(row.preserved, source.preserved)
        ? relocateCaptured(row.preserved, destinations)
        : row.preserved;
    let moveRangeMarkers =
      row.moveRangeMarkers !== undefined &&
      structurallyEqual(row.moveRangeMarkers, source.moveRangeMarkers)
        ? relocated(row.moveRangeMarkers, destinations)
        : row.moveRangeMarkers;
    if (
      mergedOwner?.rowIndex === index &&
      moveRangeMarkers !== undefined &&
      moveRangeMarkers !== row.moveRangeMarkers
    ) {
      const owner = cells[mergedOwner.cellIndex];
      const kept =
        owner === undefined
          ? undefined
          : keepAbsorbedMoveRanges({
              source,
              owner,
              markers: moveRangeMarkers,
            });
      if (kept !== undefined) {
        cells = cells.with(mergedOwner.cellIndex, kept.owner);
        moveRangeMarkers = kept.markers;
      }
    }
    if (
      preserved === row.preserved &&
      moveRangeMarkers === row.moveRangeMarkers &&
      markers === row.bookmarks &&
      cells === row.cells
    )
      continue;
    rowsChanged = true;
    const relocatedRow = {
      ...row,
      cells,
      ...(markers === undefined ? {} : { bookmarks: markers }),
      ...(moveRangeMarkers === undefined ? {} : { moveRangeMarkers }),
      ...(preserved === undefined ? {} : { preserved }),
    };
    if (
      moveRangeMarkers !== row.moveRangeMarkers &&
      moveRangeMarkers?.length === 0
    )
      delete relocatedRow.moveRangeMarkers;
    rows[index] = relocatedRow;
  }
  const destinations = { origins: rowOrigins, siblings: rows };
  const tableMarkers =
    after.bookmarks === undefined
      ? undefined
      : relocated(after.bookmarks, destinations);
  const preserved =
    after.preserved === undefined
      ? undefined
      : relocateCaptured(after.preserved, destinations);
  if (
    !rowsChanged &&
    tableMarkers === after.bookmarks &&
    preserved === after.preserved
  )
    return after;
  return {
    ...after,
    rows,
    ...(tableMarkers === undefined ? {} : { bookmarks: tableMarkers }),
    ...(preserved === undefined ? {} : { preserved }),
  };
};

/** Whether the inverse needs the original row and cell gaps. */
export const holdsPositionedRowMarkup = (row: TableRow): boolean =>
  row.bookmarks !== undefined ||
  row.moveRangeMarkers !== undefined ||
  row.preserved?.children !== undefined ||
  row.contentControls !== undefined ||
  row.carrierStack !== undefined ||
  row.cells.some(
    (cell) =>
      cell.contentControls !== undefined || cell.carrierStack !== undefined,
  );

export const holdsPositionedMarkup = (table: Table): boolean =>
  table.preserved?.children !== undefined ||
  table.bookmarks !== undefined ||
  table.rows.some(holdsPositionedRowMarkup);
