import { expect } from "bun:test";

import type { PackageIdOccupancy } from "../editorIntentCensus";

/** The ids a census read afresh holds, by space. */
export type CensusIds = {
  revisions: ReadonlySet<number>;
  controls: ReadonlySet<number>;
  paragraphs: ReadonlySet<string>;
};

const MARKER_TYPES = new Set([
  "bookmarkStart",
  "bookmarkEnd",
  "commentRangeStart",
  "commentRangeEnd",
  "commentReference",
  "moveFromRangeStart",
  "moveFromRangeEnd",
  "moveToRangeStart",
  "moveToRangeEnd",
]);

/**
 * The ids of every bookmark, comment mark and move range marker in `value`,
 * equations' captured bookmarks included, read by a plain walk: they share
 * the revision id space.
 */
export const annotationMarkerIds = (value: unknown): Set<number> => {
  const ids = new Set<number>();
  const seen = new Set<object>();
  const visit = (node: unknown): void => {
    if (typeof node !== "object" || node === null || seen.has(node)) return;
    seen.add(node);
    if (
      "type" in node &&
      node.type === "mathEquation" &&
      "ommlXml" in node &&
      typeof node.ommlXml === "string"
    )
      for (const [, id] of node.ommlXml.matchAll(
        /<(?:\w+:)?bookmark(?:Start|End)\b[^>]*?\s(?:\w+:)?id="\s*\+?(\d+)\s*"/gu,
      ))
        ids.add(Number(id));
    if (
      "type" in node &&
      typeof node.type === "string" &&
      MARKER_TYPES.has(node.type) &&
      "id" in node &&
      typeof node.id === "number"
    )
      ids.add(node.id);
    const children = node instanceof Map ? node.values() : Object.values(node);
    for (const child of children) visit(child);
  };
  visit(value);
  return ids;
};

/** Ids beside each held one, and the low ids an allocation tries first. */
const probes = (held: ReadonlySet<number>): number[] => [
  ...new Set([
    ...Array.from({ length: 12 }, (_, id) => id),
    ...[...held].flatMap((id) => [id - 1, id, id + 1]),
  ]),
];

/**
 * Require `occupancy` to answer as the census does: every id it holds is
 * taken, and the ids beside them and the lowest ids are taken only when it
 * holds them.
 */
export const expectOccupancyOf = (
  occupancy: PackageIdOccupancy,
  census: CensusIds,
): void => {
  const wrong = [
    ...probes(census.revisions)
      .filter((id) => occupancy.revisions.has(id) !== census.revisions.has(id))
      .map((id) => `revision ${String(id)}`),
    ...probes(census.controls)
      .filter((id) => occupancy.controls.has(id) !== census.controls.has(id))
      .map((id) => `control ${String(id)}`),
    ...[...census.paragraphs, "00000000", "00000001", "7FFFFFFF"]
      .filter(
        (key) => occupancy.paragraphs.has(key) !== census.paragraphs.has(key),
      )
      .map((key) => `paragraph ${key}`),
  ];
  expect(wrong).toEqual([]);
};
