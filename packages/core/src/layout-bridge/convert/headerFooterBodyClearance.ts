import { MIN_BODY_COLUMN_HEIGHT } from "../../layout-engine/paginator";
import type {
  HeaderFooterContent,
  PageMargins,
} from "../../layout-engine/types";

/**
 * A margin a story pushes: the push when it passes the authored margin,
 * bounded by `room`. A margin the push does not pass, or that already reaches
 * the room, stays exactly as authored.
 */
const pushedMargin = (authored: number, push: number, room: number): number =>
  push <= authored || room <= authored ? authored : Math.min(push, room);

/**
 * The bottom margin a footer pushes, up to one point below the body top. A
 * body top at the header room leaves the footer nothing to push into, so the
 * bottom margin stays as authored rather than recomputed from the room.
 */
const footerMargin = (
  authored: number,
  push: number,
  page: { top: number; headerRoom: number; pageHeight: number },
): number =>
  page.top >= page.headerRoom
    ? authored
    : pushedMargin(
        authored,
        push,
        page.pageHeight - page.top - MIN_BODY_COLUMN_HEIGHT,
      );

type BodyPush = {
  /** Lower edge of the flow, from the story's own distance to the page edge. */
  flowBottom: number;
  /** Lower edge on the page of a wrap band that reaches into the body. */
  pageBottom: number;
};

/** Everything about a header or footer that can move the body. */
const bodyPush = ({
  height,
  marginPushBottom = height,
  bodyTopClearance = 0,
}: HeaderFooterContent): BodyPush => ({
  flowBottom: marginPushBottom,
  pageBottom: bodyTopClearance,
});

/** Whether two layouts of one header or footer leave the body where it is. */
export const pushesBodyAlike = (
  before: HeaderFooterContent,
  after: HeaderFooterContent,
): boolean => {
  const from = bodyPush(before);
  const to = bodyPush(after);
  return from.flowBottom === to.flowBottom && from.pageBottom === to.pageBottom;
};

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
  const header = preparedHeader && bodyPush(preparedHeader);
  const headerPush = header
    ? Math.max(
        (authoredMargins.header ?? 0) + header.flowBottom,
        header.pageBottom,
      )
    : 0;
  // Where the body would keep only its one point above the bottom margin.
  const headerRoom =
    pageHeight - Math.abs(authoredMargins.bottom) - MIN_BODY_COLUMN_HEIGHT;
  const top =
    authoredMargins.top < 0
      ? -authoredMargins.top
      : pushedMargin(authoredMargins.top, headerPush, headerRoom);
  const footerPush = preparedFooter
    ? (authoredMargins.footer ?? 0) + bodyPush(preparedFooter).flowBottom
    : 0;
  const bottom =
    authoredMargins.bottom < 0
      ? -authoredMargins.bottom
      : footerMargin(authoredMargins.bottom, footerPush, {
          top,
          headerRoom,
          pageHeight,
        });
  if (top === authoredMargins.top && bottom === authoredMargins.bottom) {
    return authoredMargins;
  }
  return { ...authoredMargins, top, bottom };
}
