/**
 * Paginator - manages page state during layout
 *
 * Tracks the current page, cursor position, and available space.
 * Creates new pages when content doesn't fit.
 */

import { panic } from "better-result";

import { columnPictureClipViewportForColumn } from "../utils/paragraphInlineLayout";
import { recordFragmentColumn } from "./measure/tablePageEnds";
import {
  isAtFollowingColumnStart,
  resolveParagraphGap,
} from "./paragraphSpacing";
import type {
  ColumnLayout,
  FootnoteSeparatorBand,
  Fragment,
  Page,
  PageHeaderFooterRefs,
  PageMargins,
  ParagraphSpacing,
  SectionPageNumbering,
} from "./types";
import { DEFAULT_FOOTNOTE_SEPARATOR_BAND } from "./types";

/** The body column a page always keeps: one point, in CSS pixels. */
export const MIN_BODY_COLUMN_HEIGHT = 96 / 72;

/**
 * The bottom of a page's body column. Top and bottom margins (`w:pgMar`,
 * §17.6.11), or the header and footer that push them, may together reach past
 * the page height. The margins stay as they are and the body keeps one point
 * below its top, so each page still holds one line and pagination ends.
 */
const bodyColumnBottom = (
  pageHeight: number,
  { top, bottom }: Pick<PageMargins, "top" | "bottom">,
): number => Math.max(pageHeight - bottom, top + MIN_BODY_COLUMN_HEIGHT);

/**
 * Current state of a page being laid out.
 */
export type PageState = {
  /** The page being built. */
  page: Page;
  /** Current Y position (cursor) from page top. */
  cursorY: number;
  /** Current column index (0-based). */
  columnIndex: number;
  /** Top margin of content area. */
  topMargin: number;
  /**
   * Bottom boundary of usable body content area.
   * Equals `pageBottom - footnoteHeight`. Recomputed when footnote
   * demand grows (a line carrying a fn ref is placed on this page).
   */
  contentBottom: number;
  /** Raw bottom of content area (page height - bottom margin); excludes fn area. */
  rawContentBottom: number;
  /** Total height reserved for footnotes on this page (grows as refs are placed). */
  footnoteHeight: number;
  /** Static reservation supplied by a layout retry. */
  footnoteHeightFloor: number;
  /** Footnote demand discovered while placing reference-bearing content. */
  footnoteDemandHeight: number;
  /** Accumulated trailing spacing (space after previous block). */
  trailingSpacing: number;
};

/** The notes a page reserves room for below its body. */
export type FootnoteReserve = Pick<
  PageState,
  "footnoteHeight" | "footnoteHeightFloor" | "footnoteDemandHeight"
>;

/** A column of a page as the flow finds it, before it places anything there. */
export type FlowRegion = FootnoteReserve & {
  /** Height the flow has there, above the notes the page already holds. */
  height: number;
  /** Space below what the page opens with (see {@link PageTopContinuation}). */
  trailingSpacing: number;
  /** Notes the page already holds. */
  footnoteIds: readonly number[];
};

/**
 * Options for creating a paginator.
 */
export type PaginatorOptions = {
  /** Page size (width, height). */
  pageSize: { w: number; h: number };
  /** Page margins. */
  margins: PageMargins;
  /** Swap left/right margins on even physical pages. */
  mirrorMargins?: boolean;
  /**
   * Margins applied only to the very first page (page 1) of the paginator.
   * Used when a `<w:titlePg/>`-enabled section needs different margins for
   * its title page (typically extended top margin to clear an overflowing
   * first-page header) vs. its body pages. Pages 2+ use `margins`.
   */
  firstPageMargins?: PageMargins;
  /** Per-section body margins used on even authored page numbers. */
  sectionEvenPageMargins?: (PageMargins | undefined)[];
  /** Per-section body margins used on the first page of a `w:titlePg` section. */
  sectionFirstPageMargins?: (PageMargins | undefined)[];
  /** Page-number policy for the initial section. */
  pageNumbering?: SectionPageNumbering;
  /** Column configuration (optional). */
  columns?: ColumnLayout;
  /** Per-page footnote reserved heights (pageNumber → height in pixels). */
  footnoteReservedHeights?: Map<number, number>;
  /**
   * Note demand a page starts with (pageNumber → height in pixels, separator
   * included): the rest of a note continued from an earlier page. The page's
   * own notes add to it.
   */
  footnoteCarriedHeights?: Map<number, number>;
  /**
   * The measured `w:separator` footnote story each footnote area opens with.
   * Absent, {@link DEFAULT_FOOTNOTE_SEPARATOR_BAND}.
   */
  footnoteSeparator?: FootnoteSeparatorBand;
  /** Header/footer refs by section index. */
  sectionHeaderFooterRefs?: PageHeaderFooterRefs[];
  /** Callback when a new page is created. */
  onNewPage?: (state: PageState) => void;
};

type ForcePageBreakOptions = {
  coalesceBlankPage?: boolean;
  /**
   * A paragraph starting at the top of the page this break opens drops its
   * leading spacing, as on a page that overflow opened: set for a run-level
   * `w:br w:type="page"`, and for `w:pageBreakBefore` where compatibility
   * settings say so.
   */
  dropsLeadingSpacing?: boolean;
};

/**
 * Content that opens every page created while a flow continues from an
 * earlier page (a note area's continuation separator). The page's flow starts
 * below it. Its size is stated apart from its placement, so that the next page
 * can be priced before it exists.
 */
export type PageTopContinuation = {
  height: number;
  spaceAfter: number;
  /** Place it at the state's cursor, in the first column's box. */
  place: (state: PageState, x: number, width: number) => void;
};

export const SECTION_START_PLACEMENT = {
  CONTINUOUS: "continuous",
  NEXT_PAGE: "nextPage",
} as const;

type SectionStartPlacement =
  (typeof SECTION_START_PLACEMENT)[keyof typeof SECTION_START_PLACEMENT];

type SectionStartState =
  { type: "pending"; placement: SectionStartPlacement } | { type: "placed" };

type StartSectionOptions = {
  sectionIndex: number;
  pageNumbering?: SectionPageNumbering;
  placement?: SectionStartPlacement;
};

type PagePaginationState = {
  /** Updated at insertion so blank-page checks never rescan accumulated carriers. */
  visibleFragmentCount: number;
  /** Retargeted carriers take their final coordinates once, when the page is observed or closed. */
  carrierGeometryNeedsMaterialization: boolean;
  /**
   * A paragraph starting at the top of this page drops its leading spacing:
   * the page continues the previous page's flow (overflow, a column or
   * run-level page break), or a break that behaves so opened it.
   */
  dropsLeadingSpacing: boolean;
};

export const isEmptyCarrier = (fragment: Fragment): boolean =>
  fragment.kind === "paragraph" && fragment.paginationRole === "empty-carrier";

/** Calculate active column widths, preferring authored unequal widths. */
export function calculateColumnWidths(
  pageWidth: number,
  leftMargin: number,
  rightMargin: number,
  columns: ColumnLayout,
): number[] {
  if (
    columns.widths?.length === columns.count &&
    columns.widths.every((width) => Number.isFinite(width) && width > 0)
  ) {
    return [...columns.widths];
  }
  const contentWidth = pageWidth - leftMargin - rightMargin;
  const totalGaps = (columns.count - 1) * columns.gap;
  const equalWidth = (contentWidth - totalGaps) / columns.count;
  return Array.from({ length: columns.count }, () => equalWidth);
}

const gapAfterColumn = (columns: ColumnLayout, columnIndex: number): number =>
  columns.gaps?.[columnIndex] ?? columns.gap;

/** Resolve every column's absolute page X in one pass. */
export function calculateColumnLefts(
  leftMargin: number,
  columnWidths: readonly number[],
  columns: ColumnLayout,
): number[] {
  const lefts: number[] = [];
  let x = leftMargin;
  for (let index = 0; index < columnWidths.length; index++) {
    lefts.push(x);
    x += (columnWidths[index] ?? 0) + gapAfterColumn(columns, index);
  }
  return lefts;
}

type ResolveColumnLeftOptions = {
  leftMargin: number;
  columnWidths: readonly number[];
  columns: ColumnLayout;
  columnIndex: number;
};

/** Resolve an active column's absolute page X from the shared width/gap model. */
export function resolveColumnLeft({
  leftMargin,
  columnWidths,
  columns,
  columnIndex,
}: ResolveColumnLeftOptions): number {
  let x = leftMargin;
  for (let index = 0; index < columnIndex; index++) {
    x +=
      (columnWidths[index] ?? columnWidths[0] ?? 0) +
      gapAfterColumn(columns, index);
  }
  return x;
}

function arePageSizesEqual(
  left: { w: number; h: number },
  right: { w: number; h: number },
): boolean {
  return left.w === right.w && left.h === right.h;
}

function areMarginsEqual(left: PageMargins, right: PageMargins): boolean {
  return (
    left.top === right.top &&
    left.right === right.right &&
    left.bottom === right.bottom &&
    left.left === right.left &&
    left.header === right.header &&
    left.footer === right.footer
  );
}

/**
 * Creates a paginator for managing page layout state.
 */
export function createPaginator(options: PaginatorOptions): {
  /** All pages created so far. */
  readonly pages: Page[];
  /** All page states. */
  states: PageState[];
  /** Column width in pixels (use getColumnWidth() for current value after updates). */
  readonly columnWidth: number;
  /** Height the footnote separator story takes on a page that cites a note. */
  readonly footnoteSeparatorHeight: number;
  /** Get current column layout (returns copy to prevent external mutation). */
  readonly columns: {
    count: number;
    gap: number;
    equalWidth?: boolean;
    widths?: number[];
    gaps?: number[];
    separator?: boolean;
  };
  /** Get current state. */
  getCurrentState: () => PageState;
  /** Get available height in current column. */
  getAvailableHeight: () => number;
  /** Full content height of a fresh page in the active section. */
  getContentHeight: () => number;
  /** Get content width for the active section. */
  getContentWidth: () => number;
  /** Check if height fits in current column. */
  fits: (height: number) => boolean;
  /** Ensure height fits, advancing if needed. */
  ensureFits: {
    (height: number): PageState;
    (options: {
      requiredHeight: number;
      freshColumnHeight?: number;
    }): PageState;
  };
  isAtFreshColumnRegion: () => boolean;
  /**
   * Whether the cursor is at the top of a page, or of a following column as
   * high as one: moving on from there gains no room.
   */
  isAtFlowRegionTop: () => boolean;
  /** The region {@link forceColumnBreak} would continue in. */
  getNextFlowRegion: () => FlowRegion;
  /**
   * The region the next page would open with, where this page's columns start
   * below its top: what they are too short for, a whole page may hold.
   */
  getNextPageRegion: () => FlowRegion | undefined;
  /** Leave this page's other columns empty and go on with the next page. */
  advanceToNextPage: () => PageState;
  /** Add a fragment to current page. */
  addFragment: (
    fragment: Fragment,
    height: number,
    leading?: number | Pick<ParagraphSpacing, "before" | "adjacent">,
    spaceAfter?: number,
  ) => { state: PageState; x: number; y: number };
  /** Add an already-positioned fragment without advancing normal flow. */
  addUnflowedFragment: (fragment: Fragment) => PageState;
  /** Reserve additional footnote area on the current page. */
  addFootnoteHeight: (additionalHeight: number, footnoteIds?: number[]) => void;
  /** Force a page break. */
  forcePageBreak: (breakOptions?: ForcePageBreakOptions) => PageState;
  /** Reuse the current sheet while advancing authored page ordinals. */
  coalescePageBreak: () => PageState;
  /** Reuse an already blank current page for the active section/layout. */
  retargetCurrentBlankPage: () => boolean;
  /** Force a column break. */
  forceColumnBreak: () => PageState;
  reserveFollowingColumns: (x: number, width: number) => void;
  /** Get X position for column. */
  getColumnX: (columnIndex: number) => number;
  /** Update column layout (for section breaks). */
  updateColumns: (newColumns: ColumnLayout) => void;
  /** Update page size/margins for subsequent pages. */
  updatePageLayout: (
    newPageSize?: { w: number; h: number },
    newMargins?: PageMargins,
    applyImmediately?: boolean,
  ) => void;
  /** Mark the next created page as the first page of a new section. */
  startSection: ({
    sectionIndex,
    pageNumbering,
    placement,
  }: StartSectionOptions) => void;
  /** Set (or clear) the content that opens each page a flow continues onto. */
  setPageTopContinuation: (
    continuation: PageTopContinuation | undefined,
  ) => void;
} {
  const separatorBand =
    options.footnoteSeparator ?? DEFAULT_FOOTNOTE_SEPARATOR_BAND;
  let pageSize = { ...options.pageSize };
  let margins = { ...options.margins };
  let columns: ColumnLayout = options.columns ?? { count: 1, gap: 0 };
  let pendingPageSize: { w: number; h: number } | undefined;
  let pendingMargins: PageMargins | undefined;
  let currentSectionIndex = 0;
  let currentSectionPageNumber = 0;
  let currentPageNumbering: SectionPageNumbering = options.pageNumbering ?? {
    type: "continue",
  };
  let nextLogicalPageNumber =
    currentPageNumbering.type === "restart" ? currentPageNumbering.start : 1;
  let sectionStart: SectionStartState = {
    type: "pending",
    placement: "nextPage",
  };

  let pageTopContinuation: PageTopContinuation | undefined;

  const pages: Page[] = [];
  const states: PageState[] = [];
  const paginationStateByPage = new WeakMap<Page, PagePaginationState>();

  function getContentBottom(): number {
    return bodyColumnBottom(pageSize.h, margins);
  }

  function getContentHeight(): number {
    return getContentBottom() - margins.top;
  }

  function getContentWidth(): number {
    return pageSize.w - margins.left - margins.right;
  }

  function currentPageUsesActiveLayout(state: PageState): boolean {
    if (pendingPageSize || pendingMargins) {
      return false;
    }
    return (
      arePageSizesEqual(state.page.size, pageSize) &&
      areMarginsEqual(
        state.page.margins,
        getPageMargins(state.page.number, state.page.logicalNumber),
      )
    );
  }

  let columnWidths = calculateColumnWidths(
    pageSize.w,
    margins.left,
    margins.right,
    columns,
  );

  function recalculateColumnWidths(): void {
    columnWidths = calculateColumnWidths(
      pageSize.w,
      margins.left,
      margins.right,
      columns,
    );
  }

  function applyPendingLayout(): void {
    if (pendingPageSize) {
      pageSize = pendingPageSize;
    }
    if (pendingMargins) {
      margins = pendingMargins;
    }
    pendingPageSize = undefined;
    pendingMargins = undefined;
    recalculateColumnWidths();
  }

  function getPageMargins(
    pageNumber: number,
    logicalPageNumber: number,
    section = { pageNumber: currentSectionPageNumber, margins },
  ): PageMargins {
    const evenMargins =
      logicalPageNumber % 2 === 0
        ? options.sectionEvenPageMargins?.[currentSectionIndex]
        : undefined;
    // A title page selects its section's first-page header and footer
    // whatever its parity (§17.10.6), so it clears those parts instead.
    const titlePageMargins =
      section.pageNumber === 1
        ? options.sectionFirstPageMargins?.[currentSectionIndex]
        : undefined;
    let pageMargins: PageMargins;
    if (titlePageMargins) {
      pageMargins = { ...titlePageMargins };
    } else if (pageNumber === 1 && options.firstPageMargins) {
      pageMargins = { ...options.firstPageMargins };
    } else {
      pageMargins = { ...(evenMargins ?? section.margins) };
    }
    if (options.mirrorMargins === true && pageNumber % 2 === 0) {
      return {
        ...pageMargins,
        left: pageMargins.right,
        right: pageMargins.left,
      };
    }
    return pageMargins;
  }

  // Track where column content starts on the current page.
  // Defaults to topMargin but gets updated when columns change mid-page
  // (continuous section break). When advanceColumn moves to the next column,
  // it resets cursorY to this value instead of topMargin.
  let columnRegionTop = margins.top;
  let columnRegionMaxBottom = margins.top;
  const reservedTops: number[] = [];
  const columnTop = (index: number) => reservedTops[index] ?? columnRegionTop;

  // A page-positioned slice can reach columns other than its flow column.
  function reserveFollowingColumns(x: number, width: number): void {
    const state = getCurrentState();
    for (let i = state.columnIndex + 1; i < columns.count; i++) {
      const left = getColumnX(i);
      if (left >= x + width) break;
      if (left + (columnWidths[i] ?? 0) > x) {
        reservedTops[i] = Math.max(columnTop(i), state.cursorY);
      }
    }
  }

  /**
   * Get X position for a given column index.
   */
  function getColumnX(columnIndex: number): number {
    const activeLeftMargin =
      states.at(-1)?.page.margins.left ??
      getPageMargins(1, nextLogicalPageNumber).left;
    return resolveColumnLeft({
      leftMargin: activeLeftMargin,
      columnWidths,
      columns,
      columnIndex,
    });
  }

  function getColumnPictureViewport(columnIndex: number): {
    left: number;
    right: number;
  } {
    const state = getCurrentState();
    if (columns.count < 2) {
      return { left: 0, right: state.page.size.w };
    }
    const horizontalColumns = Array.from(
      { length: columns.count },
      (_, index) => ({
        left: getColumnX(index),
        width: columnWidths[index] ?? 0,
      }),
    );
    return columnPictureClipViewportForColumn({
      paper: { left: 0, right: state.page.size.w },
      columns: horizontalColumns,
      columnIndex,
    });
  }

  function getPagePaginationState(page: Page): PagePaginationState {
    const state = paginationStateByPage.get(page);
    if (!state) {
      panic("Paginator: page visibility state is missing");
    }
    return state;
  }

  function materializeCarrierGeometry(state: PageState | undefined): void {
    if (!state) {
      return;
    }
    const paginationState = getPagePaginationState(state.page);
    if (!paginationState.carrierGeometryNeedsMaterialization) {
      return;
    }

    const x = getColumnX(0);
    const width = columnWidths[0] ?? getContentWidth();
    for (const fragment of state.page.fragments) {
      if (!isEmptyCarrier(fragment)) {
        continue;
      }
      fragment.x = x;
      fragment.y = state.topMargin;
      fragment.width = width;
    }
    paginationState.carrierGeometryNeedsMaterialization = false;
  }

  /**
   * The notes a page reserves before anything is placed on it. A multi-column
   * retry may supply a static floor so earlier columns begin inside the shared
   * footnote band. Dynamic demand still starts at zero, or at the rest of a
   * continued note, and grows as reference-bearing lines are placed.
   */
  function startingFootnoteReserve(pageNumber: number): FootnoteReserve {
    const footnoteHeightFloor =
      options.footnoteReservedHeights?.get(pageNumber) ?? 0;
    const footnoteDemandHeight =
      options.footnoteCarriedHeights?.get(pageNumber) ?? 0;
    return {
      footnoteHeight: Math.max(footnoteHeightFloor, footnoteDemandHeight),
      footnoteHeightFloor,
      footnoteDemandHeight,
    };
  }

  /**
   * The page {@link createNewPage} would add, which it builds from here, so a
   * region priced before its page exists is the region the flow then finds.
   */
  function nextPageOpening() {
    const pageNumber = pages.length + 1;
    const logicalNumber = nextLogicalPageNumber;
    // Page 1 of the document may use first-page margins (extended top to
    // clear an overflowing first-page header on a titlePg section) while
    // pages 2+ use the regular section margins. Without this distinction
    // every page in the section would inherit page 1's title-page top
    // margin, leaving large empty space at the top of pages 2+ on
    // first-page-header docs (NVCA-style templates).
    const pageMargins = getPageMargins(pageNumber, logicalNumber, {
      pageNumber: currentSectionPageNumber + 1,
      margins: pendingMargins ?? margins,
    });
    const rawContentBottom = bodyColumnBottom(
      (pendingPageSize ?? pageSize).h,
      pageMargins,
    );
    const reserve = startingFootnoteReserve(pageNumber);
    const continuation = pageTopContinuation;
    return {
      pageNumber,
      logicalNumber,
      pageMargins,
      rawContentBottom,
      contentBottom: rawContentBottom - reserve.footnoteHeight,
      reserve,
      continuation,
      /** Where the flow starts: below what opens the page. */
      flowTop: pageMargins.top + (continuation?.height ?? 0),
      trailingSpacing: continuation?.spaceAfter ?? 0,
    };
  }

  /**
   * Create a new page and add it to the list.
   */
  function createNewPage(): PageState {
    materializeCarrierGeometry(states.at(-1));
    const {
      pageNumber,
      logicalNumber,
      pageMargins,
      rawContentBottom,
      contentBottom,
      reserve,
      continuation,
      flowTop,
      trailingSpacing,
    } = nextPageOpening();
    if (pendingPageSize || pendingMargins) {
      applyPendingLayout();
    }

    nextLogicalPageNumber += 1;
    sectionStart = { type: "placed" };
    currentSectionPageNumber += 1;
    const startingFootnoteHeight = reserve.footnoteHeight;

    const page: Page = {
      number: pageNumber,
      logicalNumber,
      ...(currentPageNumbering.format === undefined
        ? {}
        : { logicalNumberFormat: currentPageNumbering.format }),
      fragments: [],
      margins: pageMargins,
      size: { ...pageSize },
      ...(startingFootnoteHeight > 0
        ? { footnoteReservedHeight: startingFootnoteHeight }
        : {}),
      ...(options.footnoteSeparator === undefined
        ? {}
        : { footnoteSeparator: options.footnoteSeparator }),
      // Set initial columns; may be overwritten by updateColumns() for continuous section breaks
      ...(columns.count > 1 ? { columns: { ...columns } } : {}),
    };
    applySectionMetadata(page);

    const state: PageState = {
      page,
      cursorY: pageMargins.top,
      columnIndex: 0,
      topMargin: pageMargins.top,
      contentBottom,
      rawContentBottom,
      ...reserve,
      trailingSpacing: 0,
    };
    paginationStateByPage.set(page, {
      visibleFragmentCount: 0,
      carrierGeometryNeedsMaterialization: false,
      dropsLeadingSpacing: false,
    });

    pages.push(page);
    states.push(state);

    // A continued flow opens the page with its continuation content, and the
    // page's own flow (and every "at the top of the page" test) starts below.
    continuation?.place(
      state,
      getColumnX(0),
      columnWidths[0] ?? getContentWidth(),
    );
    state.cursorY = flowTop;
    state.topMargin = flowTop;
    state.trailingSpacing = trailingSpacing;
    reservedTops.length = 0;
    columnRegionTop = flowTop;
    columnRegionMaxBottom = flowTop;

    if (options.onNewPage) {
      options.onNewPage(state);
    }

    return state;
  }

  /**
   * Get the current page state, creating one if none exists.
   */
  function getCurrentState(): PageState {
    if (states.length === 0) {
      return createNewPage();
    }
    // states.length > 0 is guaranteed by the guard above
    const last = states.at(-1);
    if (!last) {
      return createNewPage();
    }
    return last;
  }

  /**
   * Get available height remaining on the current column.
   */
  function getAvailableHeight(state: PageState): number {
    return state.contentBottom - state.cursorY;
  }

  /**
   * Check if the given height fits in the current column.
   */
  function fits(height: number, state?: PageState): boolean {
    const s = state || getCurrentState();
    return getAvailableHeight(s) >= height;
  }

  /**
   * Advance to the next column, or create a new page if no more columns.
   */
  function advanceColumn(state: PageState): PageState {
    // Check if there are more columns on this page
    if (state.columnIndex < columns.count - 1) {
      columnRegionMaxBottom = Math.max(columnRegionMaxBottom, state.cursorY);
      state.columnIndex += 1;
      state.cursorY = columnTop(state.columnIndex);
      state.trailingSpacing = 0;
      return state;
    }

    // No more columns, create new page
    return createNewPage();
  }

  const isAtFollowingColumnTop = (state: PageState): boolean =>
    isAtFollowingColumnStart(
      state.columnIndex,
      state.cursorY === columnTop(state.columnIndex),
    );

  const isAtFlowPageTop = (state: PageState): boolean =>
    state.columnIndex === 0 &&
    state.cursorY === state.topMargin &&
    getPagePaginationState(state.page).dropsLeadingSpacing;

  /**
   * Whether a paragraph starting at the cursor drops its leading spacing: at
   * the top of a following column, or of a page whose opening drops it (see
   * `dropsLeadingSpacing`). Pages opened by a section break keep it.
   */
  const isAtFreshColumnRegion = (state: PageState): boolean =>
    isAtFollowingColumnTop(state) || isAtFlowPageTop(state);

  const getNextFlowRegion = (): FlowRegion => {
    const state = getCurrentState();
    if (state.columnIndex < columns.count - 1) {
      return {
        height: state.contentBottom - columnTop(state.columnIndex + 1),
        trailingSpacing: 0,
        footnoteHeight: state.footnoteHeight,
        footnoteHeightFloor: state.footnoteHeightFloor,
        footnoteDemandHeight: state.footnoteDemandHeight,
        footnoteIds: state.page.footnoteIds ?? [],
      };
    }
    return nextPageFlowRegion();
  };

  const nextPageFlowRegion = (): FlowRegion => {
    const opening = nextPageOpening();
    return {
      ...opening.reserve,
      height: opening.contentBottom - opening.flowTop,
      trailingSpacing: opening.trailingSpacing,
      footnoteIds: [],
    };
  };

  const getNextPageRegion = (): FlowRegion | undefined =>
    reservedTops.length > 0 || columnRegionTop > getCurrentState().topMargin
      ? nextPageFlowRegion()
      : undefined;

  const advanceFlow = (state: PageState): PageState => {
    const next = advanceColumn(state);
    if (next.page !== state.page) {
      getPagePaginationState(next.page).dropsLeadingSpacing = true;
    }
    return next;
  };

  const advanceToNextPage = (): PageState => {
    const { page } = getCurrentState();
    let next = advanceFlow(getCurrentState());
    while (next.page === page) {
      next = advanceFlow(next);
    }
    return next;
  };

  /**
   * Ensure content of given height can fit.
   * Advances column or creates new page if needed.
   * Returns the state to use for placement.
   */
  type EnsureFitsOptions = {
    requiredHeight: number;
    freshColumnHeight?: number;
  };
  function ensureFits(height: number): PageState;
  function ensureFits(options: {
    requiredHeight: number;
    freshColumnHeight?: number;
  }): PageState;
  function ensureFits(input: number | EnsureFitsOptions): PageState {
    let state = getCurrentState();
    const requiredHeight =
      typeof input === "number" ? input : input.requiredHeight;
    const safeHeight =
      Number.isFinite(requiredHeight) && requiredHeight > 0
        ? requiredHeight
        : 0;
    const freshColumnHeight =
      typeof input === "number" ? undefined : input.freshColumnHeight;
    const safeFreshColumnHeight =
      freshColumnHeight !== undefined &&
      Number.isFinite(freshColumnHeight) &&
      freshColumnHeight > 0
        ? freshColumnHeight
        : safeHeight;
    let heightToFit = isAtFreshColumnRegion(state)
      ? safeFreshColumnHeight
      : safeHeight;

    // Keep advancing until we have space
    while (!fits(heightToFit, state)) {
      const columnCapacity = state.contentBottom - columnRegionTop;
      if (heightToFit > columnCapacity) {
        if (
          state.columnIndex < columns.count - 1 &&
          safeFreshColumnHeight <= columnCapacity
        ) {
          state = advanceFlow(state);
          heightToFit = safeFreshColumnHeight;
          continue;
        }
        if (columnTop(state.columnIndex) > state.topMargin) {
          return forcePageBreak({ dropsLeadingSpacing: true });
        }
        if (state.cursorY !== state.topMargin) {
          state = advanceFlow(state);
        }
        return state;
      }
      state = advanceFlow(state);
      heightToFit = isAtFreshColumnRegion(state)
        ? safeFreshColumnHeight
        : safeHeight;
    }

    return state;
  }

  /**
   * Add a fragment to the current page at the cursor position.
   * Updates cursor position after placement.
   */
  function addFragment(
    fragment: Fragment,
    height: number,
    leading: number | Pick<ParagraphSpacing, "before" | "adjacent"> = 0,
    spaceAfter: number = 0,
  ): { state: PageState; x: number; y: number } {
    const initialState = getCurrentState();
    const initialColumnIndex = initialState.columnIndex;

    const spaceBefore =
      typeof leading === "number" ? leading : (leading.before ?? 0);
    const effectiveSpaceBefore = resolveParagraphGap({
      before: spaceBefore,
      after: initialState.trailingSpacing,
      adjacent: typeof leading === "number" ? undefined : leading.adjacent,
    });
    const totalHeight = effectiveSpaceBefore + height;

    // Ensure we have space
    const state = ensureFits({
      requiredHeight: totalHeight,
      freshColumnHeight: height,
    });

    const isSameFlowRegion =
      state === initialState && state.columnIndex === initialColumnIndex;
    let actualSpaceBefore = isSameFlowRegion
      ? effectiveSpaceBefore
      : spaceBefore;
    if (
      isAtFollowingColumnTop(state) ||
      (fragment.kind === "paragraph" && isAtFlowPageTop(state))
    ) {
      actualSpaceBefore = 0;
    }

    // Calculate position
    const x = getColumnX(state.columnIndex);
    const y = state.cursorY + actualSpaceBefore;

    // Position the fragment
    fragment.x = x;
    fragment.y = y;
    if (fragment.kind === "paragraph") {
      fragment.inlinePictureViewport = getColumnPictureViewport(
        state.columnIndex,
      );
    }

    commitFragment(state, fragment);

    // Update cursor
    state.cursorY = y + height;
    state.trailingSpacing = spaceAfter;

    return { state, x, y };
  }

  function consumeSharedSectionPage(state: PageState): void {
    if (
      sectionStart.type !== "pending" ||
      sectionStart.placement !== "continuous" ||
      state.page.sectionIndex === currentSectionIndex
    ) {
      return;
    }

    // A continuous section can begin after content already placed on a page
    // owned by the outgoing section. That shared page keeps its owner and
    // displayed number, but it consumes the incoming section's first-page
    // slot and any authored page-number restart.
    if (currentPageNumbering.type === "restart") {
      nextLogicalPageNumber = currentPageNumbering.start + 1;
    }
    currentSectionPageNumber = 1;
    sectionStart = { type: "placed" };
  }

  function commitFragment(state: PageState, fragment: Fragment): void {
    consumeSharedSectionPage(state);

    const paginationState = getPagePaginationState(state.page);
    if (!isEmptyCarrier(fragment)) {
      materializeCarrierGeometry(state);
      paginationState.visibleFragmentCount += 1;
    }
    const fragments = state.page.fragments;
    fragments.push(fragment);
    recordFragmentColumn(fragment, state.columnIndex);
  }

  function addUnflowedFragment(fragment: Fragment): PageState {
    const state = getCurrentState();
    if (
      fragment.kind === "paragraph" &&
      fragment.inlinePictureViewport === undefined
    ) {
      fragment.inlinePictureViewport = {
        left: fragment.x,
        right: fragment.x + fragment.width,
      };
    }
    commitFragment(state, fragment);
    return state;
  }

  /**
   * Reserve additional footnote area on the current page.
   *
   * Called by the layout engine each time a body line carrying a
   * footnote ref is placed: the page must shrink its body area by
   * the fn content's height so the fn can render below without
   * overflowing into the footer. Updates both `state.contentBottom`
   * (so subsequent line-fitting checks see the reduced space) and
   * `state.page.footnoteReservedHeight` (so the painter draws the fn
   * area at the correct top).
   *
   * On the first fn added to a page, additionally reserves the separator
   * story's height so the separator stays inside the reserved slot.
   *
   * Caller is responsible for ensuring the line itself fits *with*
   * `additionalHeight` already accounted for; if the line should have
   * advanced to the next page, the engine must check that *before*
   * committing the line + reservation.
   */
  function addFootnoteHeight(
    additionalHeight: number,
    footnoteIds?: number[],
  ): void {
    if (!Number.isFinite(additionalHeight) || additionalHeight <= 0) {
      return;
    }
    const state = getCurrentState();
    const separatorOverhead =
      state.footnoteDemandHeight === 0 ? separatorBand.height : 0;
    state.footnoteDemandHeight += additionalHeight + separatorOverhead;
    state.footnoteHeight = Math.max(
      state.footnoteHeightFloor,
      state.footnoteDemandHeight,
    );
    state.contentBottom = state.rawContentBottom - state.footnoteHeight;
    state.page.footnoteReservedHeight = state.footnoteHeight;
    // Record which fn IDs landed on *this* page. Driven by the
    // line-level placement in the engine (not by post-layout
    // pmRange mapping) so a fn ref in a continuation fragment of a
    // split paragraph is correctly attributed to the page where the
    // ref-bearing line actually lives — Codex PR #258 review.
    if (footnoteIds && footnoteIds.length > 0) {
      const existing = state.page.footnoteIds ?? [];
      for (const id of footnoteIds) {
        if (!existing.includes(id)) {
          existing.push(id);
        }
      }
      state.page.footnoteIds = existing;
    }
  }

  /** A reused blank page takes the opening of the break that reuses it. */
  function markPageOpening(
    state: PageState,
    breakOptions: ForcePageBreakOptions,
  ): PageState {
    getPagePaginationState(state.page).dropsLeadingSpacing =
      breakOptions.dropsLeadingSpacing === true;
    return state;
  }

  /**
   * Force a page break - move to a new page.
   */
  function forcePageBreak(breakOptions: ForcePageBreakOptions = {}): PageState {
    const current = states.at(-1);
    if (current?.page.fragments.length) {
      consumeSharedSectionPage(current);
    }
    if (
      breakOptions.coalesceBlankPage &&
      current &&
      getPagePaginationState(current.page).visibleFragmentCount === 0 &&
      current.cursorY === current.topMargin
    ) {
      if (current.page.sectionIndex !== currentSectionIndex) {
        retargetCurrentBlankPage();
        return markPageOpening(current, breakOptions);
      }
      if (currentPageUsesActiveLayout(current)) {
        return markPageOpening(current, breakOptions);
      }
    }
    return markPageOpening(createNewPage(), breakOptions);
  }

  function coalescePageBreak(): PageState {
    const state = getCurrentState();
    consumeSharedSectionPage(state);

    // A section boundary may already have opened the physical page that an
    // adjacent hard break targets. Reusing that sheet removes only the blank
    // page: the hard break still advances the section and authored PAGE
    // ordinals that select first/default furniture and field values.
    const previousMargins = state.page.margins;
    const logicalNumber = nextLogicalPageNumber;
    nextLogicalPageNumber += 1;
    currentSectionPageNumber += 1;
    state.page.logicalNumber = logicalNumber;
    if (currentPageNumbering.format === undefined) {
      delete state.page.logicalNumberFormat;
    } else {
      state.page.logicalNumberFormat = currentPageNumbering.format;
    }
    applySectionMetadata(state.page);

    const pageMargins = getPageMargins(state.page.number, logicalNumber);
    const xDelta = pageMargins.left - previousMargins.left;
    const yDelta = pageMargins.top - previousMargins.top;
    const paginationState = getPagePaginationState(state.page);
    if (paginationState.visibleFragmentCount === 0) {
      paginationState.carrierGeometryNeedsMaterialization =
        state.page.fragments.length > 0;
    } else {
      for (const fragment of state.page.fragments) {
        fragment.x += xDelta;
        fragment.y += yDelta;
      }
    }
    state.page.margins = pageMargins;
    state.topMargin = pageMargins.top;
    state.cursorY += yDelta;
    state.rawContentBottom = bodyColumnBottom(pageSize.h, pageMargins);
    state.contentBottom = state.rawContentBottom - state.footnoteHeight;
    columnRegionTop += yDelta;
    columnRegionMaxBottom += yDelta;

    return state;
  }

  function retargetCurrentBlankPage(): boolean {
    const current = states.at(-1);
    if (
      !current ||
      getPagePaginationState(current.page).visibleFragmentCount > 0 ||
      current.cursorY !== current.topMargin
    ) {
      return false;
    }

    if (pendingPageSize || pendingMargins) {
      applyPendingLayout();
    }

    retargetSectionMetadata(current.page);
    const pageMargins = getPageMargins(
      current.page.number,
      current.page.logicalNumber,
    );
    const topMargin = pageMargins.top;
    const rawContentBottom = bodyColumnBottom(pageSize.h, pageMargins);
    const footnoteHeightFloor =
      options.footnoteReservedHeights?.get(current.page.number) ?? 0;
    const carriedDemand =
      options.footnoteCarriedHeights?.get(current.page.number) ?? 0;
    const startingFootnoteHeight = Math.max(footnoteHeightFloor, carriedDemand);

    current.page.size = { ...pageSize };
    current.page.margins = pageMargins;
    if (startingFootnoteHeight > 0) {
      current.page.footnoteReservedHeight = startingFootnoteHeight;
    } else {
      delete current.page.footnoteReservedHeight;
    }
    if (columns.count > 1) {
      current.page.columns = { ...columns };
    } else {
      delete current.page.columns;
    }

    current.topMargin = topMargin;
    current.cursorY = topMargin;
    getPagePaginationState(current.page).carrierGeometryNeedsMaterialization =
      current.page.fragments.length > 0;
    current.columnIndex = 0;
    current.rawContentBottom = rawContentBottom;
    current.footnoteHeight = startingFootnoteHeight;
    current.footnoteHeightFloor = footnoteHeightFloor;
    current.footnoteDemandHeight = carriedDemand;
    current.contentBottom = rawContentBottom - startingFootnoteHeight;
    current.trailingSpacing = 0;
    columnRegionTop = topMargin;

    return true;
  }

  /**
   * Force a column break - move to next column or new page. The flow
   * continues there, as at the top of any following column.
   */
  function forceColumnBreak(): PageState {
    const state = getCurrentState();
    return advanceFlow(state);
  }

  /**
   * Update column configuration mid-document (for section breaks).
   * Recalculates column width based on current page/margin dimensions.
   * Sets columnRegionTop to the current cursor position so that
   * column advancement stays below existing content (for continuous breaks).
   */
  function updateColumns(newColumns: ColumnLayout): void {
    const previousColumnCount = columns.count;
    const state = getCurrentState();
    const previousRegionBottom = Math.max(columnRegionMaxBottom, state.cursorY);

    columns = newColumns;
    recalculateColumnWidths();

    // Update current page's column info for rendering
    if (columns.count > 1) {
      state.page.columns = { ...columns };
    } else {
      delete state.page.columns;
    }

    // A balanced section temporarily shortens contentBottom. Restore the
    // physical page boundary before starting the next column layout.
    state.contentBottom = state.rawContentBottom - state.footnoteHeight;

    if (previousColumnCount > 1) {
      state.cursorY = previousRegionBottom;
    }

    // Set column region top to current cursor position.
    // This ensures that when advancing columns, new columns start
    // at the same Y as where the multi-column content began (not page top).
    reservedTops.length = 0;
    columnRegionTop = state.cursorY;
    columnRegionMaxBottom = state.cursorY;

    // Reset to column 0 for the new column layout
    state.columnIndex = 0;
  }

  function updatePageLayout(
    newPageSize?: { w: number; h: number },
    newMargins?: PageMargins,
    applyImmediately = true,
  ): void {
    if (!applyImmediately) {
      pendingPageSize = newPageSize ? { ...newPageSize } : pendingPageSize;
      pendingMargins = newMargins ? { ...newMargins } : pendingMargins;
      return;
    }

    if (newPageSize) {
      pageSize = { ...newPageSize };
    }
    if (newMargins) {
      margins = { ...newMargins };
    }
    recalculateColumnWidths();
    pendingPageSize = undefined;
    pendingMargins = undefined;
  }

  function startSection({
    sectionIndex,
    pageNumbering = { type: "continue" },
    placement = SECTION_START_PLACEMENT.NEXT_PAGE,
  }: StartSectionOptions): void {
    currentSectionIndex = sectionIndex;
    currentSectionPageNumber = 0;
    currentPageNumbering = pageNumbering;
    sectionStart = { type: "pending", placement };
    if (pageNumbering.type === "restart") {
      nextLogicalPageNumber = pageNumbering.start;
    }
  }

  function retargetSectionMetadata(page: Page): void {
    currentSectionPageNumber = 1;
    if (
      sectionStart.type === "pending" &&
      currentPageNumbering.type === "restart"
    ) {
      page.logicalNumber = currentPageNumbering.start;
      nextLogicalPageNumber = currentPageNumbering.start + 1;
    }
    sectionStart = { type: "placed" };
    if (currentPageNumbering.format === undefined) {
      delete page.logicalNumberFormat;
    } else {
      page.logicalNumberFormat = currentPageNumbering.format;
    }
    applySectionMetadata(page);
  }

  function applySectionMetadata(page: Page): void {
    page.sectionIndex = currentSectionIndex;
    page.sectionPageNumber = currentSectionPageNumber;
    const refs = options.sectionHeaderFooterRefs?.[currentSectionIndex];
    if (refs) {
      page.headerFooterRefs = refs;
    } else {
      delete page.headerFooterRefs;
    }
  }

  return {
    /** All pages created so far. */
    get pages(): Page[] {
      materializeCarrierGeometry(states.at(-1));
      return pages;
    },
    /** All page states. */
    states,
    /** Column width in pixels (use getColumnWidth() for current value after updates). */
    get columnWidth(): number {
      const columnIndex = states.at(-1)?.columnIndex ?? 0;
      return columnWidths[columnIndex] ?? columnWidths[0] ?? getContentWidth();
    },
    footnoteSeparatorHeight: separatorBand.height,
    /** Get current column layout (returns copy to prevent external mutation). */
    get columns(): {
      count: number;
      gap: number;
      equalWidth?: boolean;
      widths?: number[];
      gaps?: number[];
      separator?: boolean;
    } {
      return { ...columns };
    },
    /** Get current state. */
    getCurrentState,
    /** Get available height in current column. */
    getAvailableHeight: (): number => getAvailableHeight(getCurrentState()),
    /** Full content height of a fresh page in the active section. */
    getContentHeight,
    /** Get content width for the active section. */
    getContentWidth,
    /** Check if height fits in current column. */
    fits: (height: number): boolean => fits(height),
    /** Ensure height fits, advancing if needed. */
    ensureFits,
    isAtFreshColumnRegion: (): boolean => {
      const state = getCurrentState();
      return isAtFreshColumnRegion(state);
    },
    isAtFlowRegionTop: (): boolean => {
      const state = getCurrentState();
      return (
        state.cursorY === state.topMargin ||
        (isAtFollowingColumnTop(state) &&
          columnTop(state.columnIndex) === state.topMargin)
      );
    },
    getNextFlowRegion,
    getNextPageRegion,
    advanceToNextPage,
    /** Add a fragment to current page. */
    addFragment,
    /** Add an already-positioned fragment without advancing normal flow. */
    addUnflowedFragment,
    /** Reserve additional footnote area on the current page. */
    addFootnoteHeight,
    /** Force a page break. */
    forcePageBreak,
    /** Reuse the current sheet while advancing authored page ordinals. */
    coalescePageBreak,
    /** Reuse an already blank current page for the active section/layout. */
    retargetCurrentBlankPage,
    /** Force a column break. */
    forceColumnBreak,
    /** Get X position for column. */
    reserveFollowingColumns,
    getColumnX,
    /** Update column layout (for section breaks). */
    updateColumns,
    /** Update page size/margins for subsequent pages. */
    updatePageLayout,
    /** Mark the next created page as the first page of a new section. */
    startSection,
    /** Set (or clear) the content that opens each page a flow continues onto. */
    setPageTopContinuation: (
      continuation: PageTopContinuation | undefined,
    ): void => {
      pageTopContinuation = continuation;
    },
  };
}

export type Paginator = ReturnType<typeof createPaginator>;
