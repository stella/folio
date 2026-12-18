import {
  IMAGE_CLASS_NAMES,
  LAYOUT_IMAGE_CLASSES,
} from "../../packages/core/src/layout-painter/imageClassNames";

export const runImage = LAYOUT_IMAGE_CLASSES.runImage;
export const selector = `.layout-page-content .${LAYOUT_IMAGE_CLASSES.blockImage}`;
export const layers = [
  "layout-cell-floating-images-layer",
  "layout-image-crop",
  IMAGE_CLASS_NAMES.image,
];
