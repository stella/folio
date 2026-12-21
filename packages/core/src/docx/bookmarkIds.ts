import { createNumericIdAllocator } from "./numericIdAllocator";

/**
 * Bookmark ids for one document: none of `existingIds`, nor one issued
 * before. A bookmark shares its id space with the document's revisions,
 * comments and other annotations, so `existingIds` holds all of theirs.
 */
export const createBookmarkIdAllocator = (
  existingIds: Iterable<number>,
): {
  reserve: (ids: Iterable<number>) => void;
  next: () => number;
} => {
  const scopedAllocator = createNumericIdAllocator({
    space: "bookmark",
    firstId: 0,
  });
  scopedAllocator.reserve(existingIds);
  return scopedAllocator;
};
