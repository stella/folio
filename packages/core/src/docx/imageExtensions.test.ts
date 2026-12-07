import { expect, test } from "bun:test";

import { IMAGE_MIME_TYPES, imageExtensionOf } from "./imageExtensions";
import { getMediaMimeType } from "./unzip";

// A part named with the extension has to save (the save accepts only an
// alphanumeric extension) and load back as an image of the same extension.
test.each(IMAGE_MIME_TYPES)(
  "%s names a part that saves and loads back as its type",
  (mimeType) => {
    const extension = imageExtensionOf(mimeType);
    expect(extension).toMatch(/^[a-z0-9]+$/u);
    const loaded = getMediaMimeType(`word/media/image1.${String(extension)}`);
    expect(imageExtensionOf(loaded)).toBe(extension);
  },
);

test("an image type no picture part holds has no extension", () => {
  expect(imageExtensionOf("image/x-unknown")).toBeUndefined();
  expect(imageExtensionOf("IMAGE/X-WMF")).toBe("wmf");
});
