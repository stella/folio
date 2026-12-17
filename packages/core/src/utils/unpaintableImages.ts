/** Picture formats a document may hold and no browser draws. */

const TIFF_MIME_TYPES: ReadonlySet<string> = new Set([
  "image/tiff",
  "image/tif",
]);

const METAFILE_MIME_TYPES: ReadonlySet<string> = new Set([
  "image/x-emf",
  "image/emf",
  "image/x-wmf",
  "image/wmf",
]);

export const isTiffMimeType = (mimeType: string): boolean =>
  TIFF_MIME_TYPES.has(mimeType.toLowerCase());

export const isMetafileMimeType = (mimeType: string): boolean =>
  METAFILE_MIME_TYPES.has(mimeType.toLowerCase());

/**
 * What such a picture paints as when it could not be converted: a plain box
 * filling its frame, in place of the browser's broken-image icon. Only a
 * painter may use it. The document keeps the picture's own source, which is
 * what saving, pasting and comparing know it by.
 */
export const PICTURE_PLACEHOLDER_SVG =
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100" preserveAspectRatio="none"><rect width="100" height="100" fill="#f1f3f4" stroke="#c4c7c5" stroke-width="2" vector-effect="non-scaling-stroke"/></svg>';
