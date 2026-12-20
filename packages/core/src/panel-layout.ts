/**
 * One layout model for the editor's side panels: the page is centred between
 * a start track (the document outline) and an end track (the comments).
 *
 * The editor measures the width it has once, and this module decides how
 * each panel is presented. Every track the page shares the row with is
 * counted here, so the page, the outline and the comments cannot overlap.
 * Explicitly opening the outline gives it a clamped track beside the viewport;
 * comments keep their existing column-or-drawer behavior.
 *
 * Space goes to the page first, then the outline rail, then the comments
 * column, then the full outline column:
 *
 * - comments: a column when the page, the comments and the outline rail fit;
 *   otherwise a drawer.
 * - outline: a column when it fits beside the page and comments; otherwise a
 *   rail of heading ticks when that fits, or a toolbar toggle for the opened track.
 *
 * The tier names the result: `wide` when every panel has its full column,
 * `medium` when the outline is a rail, `narrow` when a panel is a drawer.
 * The thresholds derive from the page width (at the current zoom) and the
 * panel widths below, never from fixed breakpoints: a zoomed-out page or a
 * landscape section moves them.
 */

/** Widths, in CSS pixels, every tier is derived from. */
export const PANEL_METRICS = {
  /** The outline column in the `wide` tier, border included. */
  outlineColumnWidth: 256,
  /** The outline rail in the `medium` tier, border included. */
  outlineRailWidth: 32,
  /** Minimum width and height of a shared panel control. */
  controlMinimumSize: 32,
  /** A comment card column. */
  commentsWidth: 280,
  /** Space between the page edge and the comment cards, and after them. */
  commentsGap: 12,
  /** Canvas kept clear on either side of the page. */
  pageMargin: 20,
  /** An outline or comments drawer, capped by the width it opens over. */
  drawerWidth: 304,
} as const;

/** Width the comments take beside the page: gap, cards, gap. */
export const COMMENTS_TRACK_WIDTH: number =
  PANEL_METRICS.commentsWidth + 2 * PANEL_METRICS.commentsGap;

export type PanelLayoutTier = "wide" | "medium" | "narrow";

/** How the outline is shown: a column, tick rail, drawer, or explicitly opened track. */
export type OutlinePresentation =
  "none" | "column" | "rail" | "drawer" | "expanded";

/** How the comments are shown: a column beside the page, a drawer, or not at all. */
export type CommentsPresentation = "hidden" | "column" | "drawer";

export type PanelLayoutInput = {
  /** Width of the row the outline track and the scroll viewport share, scrollbar excluded. */
  availableWidth: number;
  /** Width of the widest page at the current zoom. */
  pageWidth: number;
  /** Whether the document outline is absent, available, or explicitly opened. */
  outline: "absent" | "available" | "expanded" | "pinned";
  /** Whether the user (or the auto-open) wants the comments shown. */
  comments: "closed" | "open";
};

export type PanelLayout = {
  tier: PanelLayoutTier;
  outline: OutlinePresentation;
  comments: CommentsPresentation;
  /** Width of the outline track at the page's start (outside the scroll viewport). */
  outlineTrackWidth: number;
  /** Width reserved after the page inside the scroll viewport for the comments. */
  commentsGutter: number;
  /** Scroll viewport width: the available width less the outline track. */
  contentWidth: number;
  /** Comments column start in the scroll viewport; null unless a column at a known width. */
  commentsColumnStart: number | null;
  /** Smallest available width for each tier, for the same page and panels. */
  thresholds: { wide: number; medium: number };
};

const pageTrackWidth = (pageWidth: number) =>
  pageWidth + 2 * PANEL_METRICS.pageMargin;

/**
 * The smallest available width for each tier with the comments wanted as
 * given: `wide` fits every column, `medium` fits the outline rail and the
 * comments column.
 */
export const panelLayoutThresholds = ({
  pageWidth,
  outline,
  comments,
}: Omit<PanelLayoutInput, "availableWidth">): PanelLayout["thresholds"] => {
  const page = pageTrackWidth(pageWidth);
  const commentsTrack = comments === "open" ? COMMENTS_TRACK_WIDTH : 0;
  const hasOutline = outline !== "absent";
  return {
    wide:
      page +
      commentsTrack +
      (hasOutline ? PANEL_METRICS.outlineColumnWidth : 0),
    medium:
      page + commentsTrack + (hasOutline ? PANEL_METRICS.outlineRailWidth : 0),
  };
};

const OUTLINE_TRACK_WIDTH = {
  none: 0,
  column: PANEL_METRICS.outlineColumnWidth,
  rail: PANEL_METRICS.outlineRailWidth,
  drawer: 0,
} as const satisfies Record<Exclude<OutlinePresentation, "expanded">, number>;

const tierFor = (
  outline: OutlinePresentation,
  comments: CommentsPresentation,
): PanelLayoutTier => {
  if (outline === "drawer" || outline === "expanded" || comments === "drawer")
    return "narrow";
  if (outline === "rail") return "medium";
  return "wide";
};

/**
 * Where the widest page ends inside the scroll content. Each adapter centres
 * the page in the content with the comments gutter after it (React through
 * its viewport extent, Vue through the pages viewport's padding), which puts
 * the page's start at `max(0, (contentWidth - (pageWidth + gutter)) / 2)`.
 */
const pageEndInContent = ({
  contentWidth,
  pageWidth,
  commentsGutter,
}: {
  contentWidth: number;
  pageWidth: number;
  commentsGutter: number;
}): number =>
  Math.max(0, (contentWidth - (pageWidth + commentsGutter)) / 2) + pageWidth;

/** Space a comments column keeps from the edges of the surface it sits on. */
const COMMENTS_COLUMN_INSET = 8;

/**
 * Where a comments column starts beside the page: a gap after the page's end
 * edge, kept inside the surface it is positioned on. Both values are in that
 * surface's CSS pixels.
 */
export const commentsColumnStart = (
  pageEnd: number,
  surfaceWidth: number,
): number =>
  Math.max(
    COMMENTS_COLUMN_INSET,
    Math.min(
      pageEnd + PANEL_METRICS.commentsGap,
      surfaceWidth - PANEL_METRICS.commentsWidth - COMMENTS_COLUMN_INSET,
    ),
  );

/** An explicit host panel can navigate even a single heading. */
export const outlinePanelRequest = (
  visible: boolean,
  headingCount: number,
  presentation: "responsive" | "pinned" = "responsive",
): PanelLayoutInput["outline"] => {
  if (!visible || headingCount === 0) return "absent";
  if (presentation === "pinned") return "pinned";
  return headingCount > 1 ? "available" : "absent";
};

/** Decide each panel's presentation for the width the editor has. */
export const computePanelLayout = (input: PanelLayoutInput): PanelLayout => {
  const pinned = input.outline === "pinned";
  const { availableWidth } = input;
  const thresholds = panelLayoutThresholds(input);
  const page = pageTrackWidth(input.pageWidth);
  const comments = ((): CommentsPresentation => {
    if (input.comments === "closed") return "hidden";
    const requiredWidth =
      pinned || input.outline === "expanded"
        ? thresholds.wide
        : thresholds.medium;
    return availableWidth >= requiredWidth ? "column" : "drawer";
  })();
  const commentsGutter = comments === "column" ? COMMENTS_TRACK_WIDTH : 0;
  const outline = ((): OutlinePresentation => {
    if (input.outline === "absent") return "none";
    if (pinned) return "column";
    if (input.outline === "expanded") return "expanded";
    const beside = page + commentsGutter;
    if (availableWidth >= thresholds.wide) return "column";
    if (availableWidth >= beside + PANEL_METRICS.outlineRailWidth)
      return "rail";
    return "drawer";
  })();
  const outlineTrackWidth =
    pinned || outline === "expanded"
      ? Math.min(
          PANEL_METRICS.outlineColumnWidth,
          Math.max(
            PANEL_METRICS.controlMinimumSize,
            (availableWidth - commentsGutter) / 2,
          ),
        )
      : OUTLINE_TRACK_WIDTH[outline];
  const contentWidth = Math.max(0, availableWidth - outlineTrackWidth);
  return {
    tier: tierFor(outline, comments),
    outline,
    comments,
    outlineTrackWidth,
    commentsGutter,
    contentWidth,
    commentsColumnStart:
      comments === "column" && Number.isFinite(contentWidth)
        ? commentsColumnStart(
            pageEndInContent({
              contentWidth,
              pageWidth: input.pageWidth,
              commentsGutter,
            }),
            contentWidth,
          )
        : null,
    thresholds,
  };
};

/** Which drawer is open over the page: at most one at a time. */
export type PanelOverlay = "none" | "outline" | "comments";

/**
 * The outline presentation a layout is asked for: an opened outline takes a
 * track of its own beside the page rather than a drawer over it.
 */
export const requestedOutline = (
  overlay: PanelOverlay,
  outline: PanelLayoutInput["outline"],
): PanelLayoutInput["outline"] =>
  overlay === "outline" && outline === "available" ? "expanded" : outline;

/** An overlay stays open only while its panel is still opened by it. */
export const overlayAfterLayout = (
  overlay: PanelOverlay,
  layout: Pick<PanelLayout, "outline" | "comments">,
): PanelOverlay => {
  if (
    overlay === "outline" &&
    (layout.outline === "none" || layout.outline === "column")
  )
    return "none";
  if (overlay === "comments" && layout.comments !== "drawer") return "none";
  return overlay;
};
