import type { PageState } from "./paginator";
import type { ImageMeasure, TableMeasure } from "./types";

/**
 * Leading space that puts a block below the float it was measured to clear.
 *
 * Measuring counts the step from below the previous block's spacing, while the
 * paginator still holds that spacing back to collapse it with the next block's.
 * The step is no paragraph spacing, so the two add up. The float stays on its
 * page, so a block that moved on to a later one has nothing left to clear.
 */
export const bandSkipSpaceBefore = (
  { bandSkipBefore = 0 }: Pick<ImageMeasure | TableMeasure, "bandSkipBefore">,
  { page, trailingSpacing }: Pick<PageState, "page" | "trailingSpacing">,
  reachedOn: PageState["page"],
): number =>
  bandSkipBefore > 0 && page === reachedOn
    ? bandSkipBefore + trailingSpacing
    : 0;
