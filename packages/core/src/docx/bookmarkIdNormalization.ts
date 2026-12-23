// PARSE-WARNING-EXEMPT: the imported-id collision census reports every
// duplicate before this lossless, source-span identity repair.

import { panic } from "better-result";

import { sharedIdsInParts } from "./ensureUniqueRevisionIds";
import type { IdentityTag } from "./importedIdCollisions";
import type { PackageXmlScan } from "./packageXmlScan";
import {
  findAttributeByNamespaceUri,
  getLocalName,
  getNamespaceUri,
  WORDPROCESSINGML_NAMESPACE_URIS,
} from "./xmlParser";

const BOOKMARK_MARKER = /bookmark(?:Start|End)/u;

/** One end of a bookmark range, with where its id stands in the part. */
export type BookmarkMarker = {
  readonly type: "bookmarkStart" | "bookmarkEnd";
  readonly id: number;
  readonly start: number;
  readonly end: number;
};

/** Whether a part may hold a bookmark; one that may not needs no reading. */
export const mayHoldBookmarks = (xml: string): boolean =>
  BOOKMARK_MARKER.test(xml);

const isMarkerName = (name: string): name is BookmarkMarker["type"] =>
  name === "bookmarkStart" || name === "bookmarkEnd";

/** Whether {@link bookmarkMarker} reads where this attribute stands. */
export const isBookmarkIdAttribute = ({
  elementLocalName,
  attributeName,
}: {
  elementLocalName: string;
  attributeName: string;
}): boolean =>
  isMarkerName(elementLocalName) && getLocalName(attributeName) === "id";

export const bookmarkMarker = ({
  element,
  localName: type,
  attributeValueSpans,
}: IdentityTag): BookmarkMarker | undefined => {
  if (
    !isMarkerName(type) ||
    !WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(element) ?? "")
  )
    return undefined;
  const attribute = findAttributeByNamespaceUri(
    element,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "id",
  );
  if (!attribute) return undefined;
  const id = Number(attribute.value);
  if (!Number.isSafeInteger(id) || id < 0) return undefined;
  const span = attributeValueSpans.get(attribute.name);
  if (!span) panic("Missing bookmark identity source span");
  return { type, id, start: span.start, end: span.end };
};

const repeatsBookmark = (markers: readonly BookmarkMarker[]): boolean => {
  const starts = new Set<number>();
  for (const { type, id } of markers) {
    if (type !== "bookmarkStart") continue;
    if (starts.has(id)) return true;
    starts.add(id);
  }
  return false;
};

/**
 * Give repeated bookmark ranges independent identities before editor pairing.
 * The first range keeps its id. Ends close starts in encounter order, including
 * overlapping ambiguous ranges. Only colliding ids are repaired: those require
 * unique XML ids for a valid save. Every other source byte stays verbatim.
 * `scan` is what the pass read of `parts`.
 */
export const normalizeBookmarkIds = (
  parts: ReadonlyMap<string, string>,
  scan: Pick<PackageXmlScan, "parts">,
): ReadonlyMap<string, string> => {
  // Unsupported syntax belongs to the regular XML parser's boundary.
  const repeated = [...scan.parts].filter(
    ([, { status, bookmarks }]) =>
      status === "read" && repeatsBookmark(bookmarks),
  );
  if (repeated.length === 0) return parts;
  // A bookmark shares its id space with revisions and every other
  // annotation; a part that does not scan may hold any id, so none is minted.
  const shared = sharedIdsInParts(parts);
  if (shared === undefined) return parts;
  const reserved = new Set(shared);
  for (const { bookmarks } of scan.parts.values())
    for (const { id } of bookmarks) reserved.add(id);
  let next = 0;
  const allocate = () => {
    while (reserved.has(next)) next += 1;
    const id = next++;
    reserved.add(id);
    return id;
  };
  const normalized = new Map(parts);
  for (const [path, { bookmarks }] of repeated) {
    const xml = parts.get(path);
    if (xml === undefined) panic(`Missing repeated bookmark part: ${path}`);
    const seen = new Set<number>();
    const open = new Map<number, { ids: number[]; cursor: number }>();
    const chunks: string[] = [];
    let cursor = 0;
    for (const marker of bookmarks) {
      let id = marker.id;
      if (marker.type === "bookmarkStart") {
        if (seen.has(id)) id = allocate();
        seen.add(marker.id);
        let queue = open.get(marker.id);
        if (!queue) {
          queue = { ids: [], cursor: 0 };
          open.set(marker.id, queue);
        }
        queue.ids.push(id);
      } else {
        const queue = open.get(marker.id);
        const paired = queue?.ids.at(queue.cursor);
        if (paired !== undefined && queue) {
          id = paired;
          queue.cursor += 1;
        }
      }
      if (id === marker.id) continue;
      chunks.push(xml.slice(cursor, marker.start), String(id));
      cursor = marker.end;
    }
    chunks.push(xml.slice(cursor));
    normalized.set(path, chunks.join(""));
  }
  return normalized;
};
