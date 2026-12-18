/**
 * Class names the painters give rendered images, so hosts can hit-test them
 * without hard-coding selectors. The `folio-image-classes` lint keeps every
 * other module reading them from here; this module imports nothing, so the
 * lint can load it.
 */

export const LAYOUT_IMAGE_CLASSES: {
  readonly runImage: "layout-run-image";
  readonly blockImage: "layout-block-image";
  readonly pageFloatingImage: "layout-page-floating-image";
  readonly cellFloatingImage: "layout-cell-floating-image";
} = {
  /** Inline image rendered inside `.layout-line`. */
  runImage: "layout-run-image",
  /** Block (centered, topAndBottom) image. */
  blockImage: "layout-block-image",
  /** Anchored image rendered in the page-level floating layer. */
  pageFloatingImage: "layout-page-floating-image",
  /** Anchored image rendered inside a table cell's floating layer. */
  cellFloatingImage: "layout-cell-floating-image",
} as const;

/**
 * CSS class names for image elements
 */
export const IMAGE_CLASS_NAMES = {
  image: "layout-image",
  imageAnchored: "layout-image-anchored",
};
