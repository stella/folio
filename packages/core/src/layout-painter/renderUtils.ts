/**
 * Shared utilities for layout-painter renderers.
 * Extracted to break import cycles between renderPage, renderParagraph, renderTable, etc.
 */

import type {
  LineFieldText,
  PageFieldContext,
} from "../fields/paintedFieldText";
import type { VisibleBand } from "../layout-engine/measure/tableVisibleBand";
import type { HorizontalClipViewport } from "../utils/paragraphInlineLayout";
import { resolveImageLineAlign } from "../utils/paragraphInlineLayout";

// `isFloatingImageRun` and `isTextWrappingFloatingImageRun` are pure
// predicates over `ImageRun` and now live in `layout-engine/types` so the
// bridge can call them without importing across the layer boundary. They
// are re-exported here for back-compat with existing painter consumers.
export {
  isFloatingImageRun,
  isTextWrappingFloatingImageRun,
} from "../layout-engine/types";

/**
 * Horizontal alignment for an image alone on a line. An anchored image
 * (`wp:positionH`, i.e. `position.horizontal` present) is positioned by its
 * OWN alignment, independent of the paragraph's `jc` — and defaults to LEFT
 * like Word, NOT the paragraph alignment (which would wrongly centre a
 * left-anchored header logo in a centred paragraph). An inline image (no
 * anchor) follows the paragraph alignment. Word's `inside`/`outside` collapse
 * to left/right (eigenpal/docx-editor#787, issue #777).
 */
export { resolveImageLineAlign };

/**
 * Context passed to fragment renderers
 */
export type RenderContext = PageFieldContext & {
  /** Which section is being rendered */
  section: "body" | "header" | "footer";
  /** The line being painted's field runs, as it was measured. */
  lineFields?: LineFieldText;
  /** Content width in pixels (page width minus margins) - used for justify */
  contentWidth?: number;
  /** When true, floating images render in-flow instead of being skipped (for table cells) */
  insideTableCell?: boolean;
  /** @internal Whether plain inline pictures keep their authored extent or fit their text area. */
  inlinePictureSizing?: "authoredExtent" | "textColumnFit";
  /** Horizontal page/cell viewport in page coordinates for inline picture paint. */
  inlinePictureViewport?: HorizontalClipViewport;
  /** Page-coordinate origin for story-local line positions. */
  inlinePictureOriginX?: number;
  /**
   * @internal Where the line beside a changed paragraph stands, in the
   * coordinates of the story's fragments. Without it none is painted.
   */
  reviewBarX?: number | undefined;
  /**
   * @internal Holds the lines beside a table, which cuts what stands outside
   * its box. `left` and `top` are its origin in the fragments' coordinates.
   */
  reviewBarHolder?: { element: HTMLElement; left: number; top: number };
  /** @internal Takes the height a changed paragraph has in a table. */
  onReviewBand?: ((band: VisibleBand) => void) | undefined;
  /**
   * How the renderer should position its outer element. The body lays
   * fragments at absolute (x, y) on the page (`'absolute'`), while
   * headers/footers stack blocks vertically inside their own container
   * (`'absolute'` with caller-supplied top/left). The default is
   * undefined; renderers fall back to `position: relative` and let the
   * caller override styles.
   */
  positioning?: "absolute" | "flow";
};

/**
 * EMU to pixels conversion for floating image positioning
 */
export function emuToPixels(emu: number | undefined): number {
  if (emu === undefined) {
    return 0;
  }
  return Math.round((emu * 96) / 914_400);
}
