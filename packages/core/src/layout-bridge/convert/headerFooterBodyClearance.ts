import { MIN_BODY_COLUMN_HEIGHT } from "../../layout-engine/paginator";
import type {
  HeaderFooterContent,
  PageMargins,
} from "../../layout-engine/types";

export type BodyMarginClearanceOptions = {
  authoredMargins: PageMargins;
  /** The height of the page these margins belong to. */
  pageHeight: number;
  preparedHeader: HeaderFooterContent | undefined;
  preparedFooter: HeaderFooterContent | undefined;
};

/**
 * The body margins of a page once its header and footer have pushed them.
 *
 * The authored top and bottom margins (`w:pgMar`, §17.6.11) are a floor: a
 * header or footer taller than its margin pushes the body by its full height.
 * A negative margin is an exact inset that the header or footer overlaps
 * instead; its magnitude is the distance from the page edge.
 *
 * The push stops where it would leave the body less than one point: the
 * header pushes at most to one point above the bottom margin, and the footer
 * at most to one point below the body top. Margins that already leave less
 * than that stay as authored; the paginator keeps the point there.
 */
export function bodyMarginsClearHeaderFooter({
  authoredMargins,
  pageHeight,
  preparedHeader,
  preparedFooter,
}: BodyMarginClearanceOptions): PageMargins {
  const headerPush = preparedHeader
    ? Math.max(
        (authoredMargins.header ?? 0) +
          (preparedHeader.marginPushBottom ?? preparedHeader.height),
        preparedHeader.bodyTopClearance ?? 0,
      )
    : 0;
  const top =
    authoredMargins.top < 0
      ? -authoredMargins.top
      : Math.max(
          authoredMargins.top,
          Math.min(
            headerPush,
            pageHeight -
              Math.abs(authoredMargins.bottom) -
              MIN_BODY_COLUMN_HEIGHT,
          ),
        );
  const footerPush = preparedFooter
    ? (authoredMargins.footer ?? 0) +
      (preparedFooter.marginPushBottom ?? preparedFooter.height)
    : 0;
  const bottom =
    authoredMargins.bottom < 0
      ? -authoredMargins.bottom
      : Math.max(
          authoredMargins.bottom,
          Math.min(footerPush, pageHeight - top - MIN_BODY_COLUMN_HEIGHT),
        );
  if (top === authoredMargins.top && bottom === authoredMargins.bottom) {
    return authoredMargins;
  }
  return { ...authoredMargins, top, bottom };
}
