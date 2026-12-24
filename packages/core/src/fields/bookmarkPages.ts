import type { BookmarkPage } from "./fieldContext";
import { firstPlace, type FlowPlaces } from "./flowPlaces";
import { bookmarkKey } from "./referenceText";

/**
 * Map each bookmark, by `bookmarkKey`, to the page its anchoring paragraph
 * starts on, numbered as its section numbers it, for PAGEREF resolution
 * against a finished layout. The first bookmark of a name holds it.
 */
export function buildBookmarkPageMap(
  places: Pick<FlowPlaces, "of" | "paragraphs">,
): Map<string, BookmarkPage> {
  const pageByBookmark = new Map<string, BookmarkPage>();
  for (const paragraph of places.paragraphs()) {
    const { bookmarks } = paragraph.block;
    if (bookmarks === undefined || bookmarks.length === 0) {
      continue;
    }
    const place = firstPlace(places.of(paragraph));
    if (place === undefined) {
      continue;
    }
    for (const name of bookmarks) {
      const key = bookmarkKey(name);
      if (!pageByBookmark.has(key)) {
        pageByBookmark.set(key, {
          number: place.page,
          ...(place.pageFormat === undefined
            ? {}
            : { format: place.pageFormat }),
        });
      }
    }
  }
  return pageByBookmark;
}
