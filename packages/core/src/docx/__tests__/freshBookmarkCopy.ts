import { expect } from "bun:test";

/**
 * Require the bookmark `name` in saved `xml` to be one pair whose links follow
 * it, on an id no other `w:id` in `xml` holds: revisions, comments, move
 * ranges and bookmarks draw from one id space. Returns that id.
 */
export const expectFreshBookmarkCopy = (xml: string, name: string): number => {
  const starts = [
    ...xml.matchAll(/<w:bookmarkStart w:id="(\d+)" w:name="([^"]*)"\/>/gu),
  ].filter(([, , startName]) => startName === name);
  expect(starts).toHaveLength(1);
  const id = Number(starts.at(0)?.at(1));
  expect(xml.split(`<w:bookmarkEnd w:id="${String(id)}"/>`)).toHaveLength(2);
  expect(xml).toContain(`w:anchor="${name}"`);
  const holders = [...xml.matchAll(/<(\w+:\w+)\b[^>]*?\sw:id="(\d+)"/gu)]
    .filter(([, , held]) => Number(held) === id)
    .map(([, element]) => element);
  expect(holders.toSorted()).toEqual(["w:bookmarkEnd", "w:bookmarkStart"]);
  return id;
};
