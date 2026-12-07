import type { PageMargins, SectionPageNumbering } from "../layout-engine/types";
import type { DocumentSettings, SectionProperties } from "../types/document";
import type { DeepReadonly } from "../types/documentModel";

export const DEFAULT_PAGE_WIDTH_PX = 816;
export const DEFAULT_PAGE_HEIGHT_PX = 1056;
export const DEFAULT_BODY_MARGIN_PX = 96;
export const DEFAULT_HEADER_FOOTER_DISTANCE_PX = 48;

const DEFAULT_MARGINS: PageMargins = {
  top: DEFAULT_BODY_MARGIN_PX,
  right: DEFAULT_BODY_MARGIN_PX,
  bottom: DEFAULT_BODY_MARGIN_PX,
  left: DEFAULT_BODY_MARGIN_PX,
};

export const twipsToPixels = (twips: number): number => (twips / 1440) * 96;

/**
 * Convert an offset-like twip dimension to px. Explicit 0 is meaningful for
 * page margins and header/footer distances; only absence should use fallback.
 */
export const twipsToPxOr = (
  twips: number | null | undefined,
  fallbackPx: number,
): number =>
  twips !== null && twips !== undefined ? twipsToPixels(twips) : fallbackPx;

/**
 * Convert a page-dimension twip value to px. Page dimensions must be positive:
 * a literal 0 is malformed and, like an absent value, uses the fallback.
 */
const pageDimToPx = (
  twips: number | null | undefined,
  fallbackPx: number,
): number =>
  twips !== null && twips !== undefined && twips > 0
    ? twipsToPixels(twips)
    : fallbackPx;

export const getPageSize = (
  sectionProps: DeepReadonly<SectionProperties> | null | undefined,
): { w: number; h: number } => ({
  w: pageDimToPx(sectionProps?.pageWidth, DEFAULT_PAGE_WIDTH_PX),
  h: pageDimToPx(sectionProps?.pageHeight, DEFAULT_PAGE_HEIGHT_PX),
});

/** The document settings that decide which margin a section's gutter joins. */
export type GutterSettings = Pick<DocumentSettings, "gutterAtTop">;

/**
 * Add a section's `w:pgMar/@w:gutter` (§17.6.11) to the margin it binds. The
 * gutter is extra space for binding, so the text area loses it: it joins the
 * left margin, the right one under `w:rtlGutter` (§17.6.16), or the top one
 * when the document sets `w:gutterAtTop` (§17.15.1.50). A negative top margin
 * is an exact inset measured by its magnitude, which the gutter widens too.
 * Under `w:mirrorMargins` the paginator swaps the side margins of an even
 * page, so a side gutter stays on the inside edge of facing pages.
 */
export const withGutter = <
  T extends Pick<PageMargins, "top" | "left" | "right">,
>(
  margins: T,
  sectionProps:
    | DeepReadonly<Pick<SectionProperties, "gutter" | "rtlGutter">>
    | null
    | undefined,
  settings: GutterSettings | null | undefined,
): T => {
  // ST_TwipsMeasure is unsigned: a negative gutter adds nothing.
  const gutter = Math.max(0, twipsToPixels(sectionProps?.gutter ?? 0));
  if (gutter === 0) {
    return margins;
  }
  if (settings?.gutterAtTop === true) {
    return {
      ...margins,
      top: margins.top < 0 ? margins.top - gutter : margins.top + gutter,
    };
  }
  return sectionProps?.rtlGutter === true
    ? { ...margins, right: margins.right + gutter }
    : { ...margins, left: margins.left + gutter };
};

/** A section's page margins in px, its gutter included (see {@link withGutter}). */
export const getMargins = (
  sectionProps: DeepReadonly<SectionProperties> | null | undefined,
  settings: GutterSettings | null | undefined,
): PageMargins =>
  withGutter(
    {
      top: twipsToPxOr(sectionProps?.marginTop, DEFAULT_MARGINS.top),
      right: twipsToPxOr(sectionProps?.marginRight, DEFAULT_MARGINS.right),
      bottom: twipsToPxOr(sectionProps?.marginBottom, DEFAULT_MARGINS.bottom),
      left: twipsToPxOr(sectionProps?.marginLeft, DEFAULT_MARGINS.left),
      header: twipsToPxOr(
        sectionProps?.headerDistance,
        DEFAULT_HEADER_FOOTER_DISTANCE_PX,
      ),
      footer: twipsToPxOr(
        sectionProps?.footerDistance,
        DEFAULT_HEADER_FOOTER_DISTANCE_PX,
      ),
    },
    sectionProps,
    settings,
  );

export const getPageNumbering = (
  sectionProps: SectionProperties | null | undefined,
): SectionPageNumbering => {
  const pageNumbering = sectionProps?.pageNumbering;
  const format = pageNumbering?.format;
  if (pageNumbering?.start === undefined) {
    return format === undefined
      ? { type: "continue" }
      : { type: "continue", format };
  }
  return format === undefined
    ? { type: "restart", start: pageNumbering.start }
    : { type: "restart", start: pageNumbering.start, format };
};
