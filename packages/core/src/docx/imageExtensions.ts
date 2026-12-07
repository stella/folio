/**
 * The package part extension for each image type a picture can carry.
 *
 * A new media part is named from its image type. The name has to be an
 * extension `[Content_Types].xml` can register and the loader maps back to the
 * same type, so it is looked up here rather than cut out of the MIME type:
 * `image/x-wmf` is a `.wmf` part, and `image/svg+xml` an `.svg` one.
 */
const IMAGE_EXTENSIONS = {
  "image/png": "png",
  "image/jpeg": "jpeg",
  "image/gif": "gif",
  "image/bmp": "bmp",
  "image/tiff": "tiff",
  "image/webp": "webp",
  "image/svg+xml": "svg",
  "image/x-wmf": "wmf",
  "image/wmf": "wmf",
  "image/x-emf": "emf",
  "image/emf": "emf",
} as const satisfies Record<`image/${string}`, string>;

export type ImageMimeType = keyof typeof IMAGE_EXTENSIONS;

export const IMAGE_MIME_TYPES: readonly ImageMimeType[] = Object.freeze(
  Object.keys(IMAGE_EXTENSIONS).filter((mimeType): mimeType is ImageMimeType =>
    Object.hasOwn(IMAGE_EXTENSIONS, mimeType),
  ),
);

/** The extension a part of this image type is named with; none for a type no picture part can hold. */
export const imageExtensionOf = (mimeType: string): string | undefined => {
  const normalized = mimeType.toLowerCase();
  const known = IMAGE_MIME_TYPES.find((candidate) => candidate === normalized);
  return known === undefined ? undefined : IMAGE_EXTENSIONS[known];
};
