import type { Image, PreviewDescriptor } from "../../types/document";

/** The chart or diagram an image previews, if that is what its preview is. */
export const describedPreview = (
  image: Image | null | undefined,
): PreviewDescriptor | undefined => {
  const preview = image?.preview;
  return preview?.kind === "line" ? undefined : preview;
};
