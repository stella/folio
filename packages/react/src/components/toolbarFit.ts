/**
 * Which tools stand in a one-row toolbar of a given width. The tools come in
 * order of importance and the longest run from the front of that order that
 * fits is kept, so more room never hides a tool, and the same room and widths
 * always give the same answer, whatever stands in the bar now.
 */

/** Space between two neighbours in the bar, in CSS pixels. */
export const TOOLBAR_GAP_PX = 2;
/** The line between two sections, with the room on both its sides. */
export const TOOLBAR_SEPARATOR_PX = 11;

export type RankedToolbarEntry =
  | { type: "tool"; width: number; section: string }
  /** Words of a control that always stands: without room, only its icon. */
  | { type: "label"; width: number };

type FitToolbarOptions = {
  /** Room inside the bar. */
  available: number;
  /** What always stands, whatever fits beside it. */
  pinned: number;
  /** The button that holds the tools without room. */
  more: number;
  /** That button stands even when everything fits: it holds other tools. */
  isMorePinned: boolean;
  /** The most important entry first. */
  ranked: readonly RankedToolbarEntry[];
};

/** How many of `ranked` stand in the bar, counted from the front. */
export const fitToolbar = ({
  available,
  pinned,
  more,
  isMorePinned,
  ranked,
}: FitToolbarOptions): number => {
  const sections = new Set<string>();
  let used = pinned;
  let fitting = 0;
  for (const [index, entry] of ranked.entries()) {
    used += entry.width;
    if (entry.type === "tool") {
      used += TOOLBAR_GAP_PX;
      if (sections.size > 0 && !sections.has(entry.section)) {
        used += TOOLBAR_SEPARATOR_PX + TOOLBAR_GAP_PX;
      }
      sections.add(entry.section);
    }
    const count = index + 1;
    const needsMore = isMorePinned || count < ranked.length;
    if (used + (needsMore ? more + TOOLBAR_GAP_PX : 0) <= available) {
      fitting = count;
    }
  }
  return fitting;
};
