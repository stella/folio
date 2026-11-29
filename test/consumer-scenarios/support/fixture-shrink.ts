/**
 * Shrinking what a flow's steps cannot: its fixture spec (support/
 * fixture-spec.ts) and its pinned operations' payloads. Both are data, so
 * both cut like steps: delta debugging over every list in the spec, top
 * down (sections, blocks, rows, cells, inline content, stories, comments),
 * then dropping optional properties (a tracked mark, a merge, a lock, a
 * landscape page), then cutting text to its first word; in a payload,
 * dropping optional keys, cutting strings and lowering offsets.
 *
 * The renderer is total (support/fixture-render.ts), so every candidate is a
 * package; the caller's predicate decides what is kept. Paragraph ids
 * survive a cut, so a pinned operation keeps naming the same paragraph.
 * Imports nothing from folio.
 */

import type { FixtureSpec } from "./fixture-spec.ts";

/** A predicate run on each candidate; counted against the shrink's budget. */
export type Keeps<T> = (candidate: T) => Promise<boolean>;

/** The shrink's budget, as support/shrink.ts tracks it. */
export type Spend = { spent: () => boolean; count: () => void };

type Path = readonly (string | number)[];
type Json = unknown;

const at = (root: Json, path: Path): Json => {
  let value = root;
  for (const key of path) {
    if (value === null || typeof value !== "object") return undefined;
    value = (value as Record<string | number, Json>)[key];
  }
  return value;
};

/** A copy of `root` with `path` set to `value`, or deleted when `value` is undefined. */
const setAt = <T>(root: T, path: Path, value: Json): T => {
  const copy = structuredClone(root);
  const parent = at(copy, path.slice(0, -1)) as Record<string | number, Json>;
  const key = path.at(-1) as string | number;
  if (value === undefined) Reflect.deleteProperty(parent, key);
  else parent[key] = value;
  return copy;
};

/**
 * Delta debugging over one list: chunks of half its length first, down to
 * single items, until no single item can go (as support/shrink.ts does for
 * steps).
 */
export const shrinkList = async <T>(
  items: readonly T[],
  keeps: Keeps<T[]>,
  spend: Spend,
  min = 0,
): Promise<T[]> => {
  let current = [...items];
  let chunk = Math.max(1, Math.floor(current.length / 2));
  while (!spend.spent() && current.length > min) {
    let removed = false;
    for (let start = 0; start < current.length && !spend.spent();) {
      const candidate = [
        ...current.slice(0, start),
        ...current.slice(start + chunk),
      ];
      if (candidate.length < min) {
        start += chunk;
        continue;
      }
      spend.count();
      if (await keeps(candidate)) {
        current = candidate;
        removed = true;
      } else start += chunk;
    }
    if (chunk === 1 && !removed) break;
    chunk = removed
      ? Math.max(1, Math.min(chunk, Math.floor(current.length / 2)))
      : Math.max(1, Math.floor(chunk / 2));
  }
  return current;
};

/** The lists directly inside `value` (through objects, not through lists), by path. */
const childLists = (value: Json, path: Path): Path[] => {
  if (value === null || typeof value !== "object") return [];
  if (Array.isArray(value)) return [path];
  return Object.entries(value).flatMap(([key, child]) =>
    childLists(child, [...path, key]),
  );
};

/** Properties a spec renders without: dropping one simplifies, never breaks. */
const OPTIONAL_KEYS = [
  "bold",
  "italic",
  "deletedBy",
  "nested",
  "lock",
  "style",
  "mark",
  "pPrChange",
  "span",
  "vMerge",
  "control",
  "tracked",
  "landscape",
  "titlePg",
  "columns",
  "headers",
  "footers",
  "default",
  "first",
  "even",
  "parent",
  "done",
] as const;

/** Every object in `value` with its path, parents first. */
const objects = (value: Json, path: Path = []): [Path, object][] => {
  if (value === null || typeof value !== "object") return [];
  const own: [Path, object][] = Array.isArray(value) ? [] : [[path, value]];
  return [
    ...own,
    ...Object.entries(value).flatMap(([key, child]) =>
      objects(child, [...path, Array.isArray(value) ? Number(key) : key]),
    ),
  ];
};

/** The first word of `text`, with the trailing space a run keeps. */
const firstWord = (text: string): string => {
  const word = text.trim().split(/\s+/u)[0] ?? "";
  return text.endsWith(" ") && word !== "" ? `${word} ` : word;
};

/**
 * `spec` cut to what `keeps` still accepts: its lists (top down, the
 * sections keeping one), then its optional properties, then its text.
 */
export const shrinkFixtureSpec = async (
  spec: FixtureSpec,
  keeps: Keeps<FixtureSpec>,
  spend: Spend,
): Promise<FixtureSpec> => {
  let current = structuredClone(spec);
  const shrinkListAt = async (path: Path): Promise<void> => {
    const list = at(current, path);
    if (!Array.isArray(list) || spend.spent()) return;
    const min = path.length === 1 && path[0] === "sections" ? 1 : 0;
    const kept = await shrinkList(
      list,
      (candidate) => keeps(setAt(current, path, candidate)),
      spend,
      min,
    );
    current = setAt(current, path, kept);
    // Then inside each item that stayed, its index settled.
    for (let index = 0; index < kept.length; index += 1)
      for (const child of childLists(kept[index], [...path, index]))
        await shrinkListAt(child);
  };
  for (const path of childLists(current, [])) await shrinkListAt(path);

  // The spec's own lists (`headers`, `footers`) are required: only nested
  // objects lose properties.
  for (const [path, object] of objects(current).filter(
    ([where]) => where.length > 0,
  )) {
    for (const key of OPTIONAL_KEYS) {
      if (spend.spent()) return current;
      if (!(key in object) || at(current, [...path, key]) === undefined)
        continue;
      const candidate = setAt(current, [...path, key], undefined);
      spend.count();
      if (await keeps(candidate)) current = candidate;
    }
    if (at(current, [...path, "size"]) === "Letter") {
      const candidate = setAt(current, [...path, "size"], "A4");
      spend.count();
      if (await keeps(candidate)) current = candidate;
    }
  }

  for (const [path] of objects(current)) {
    const text = at(current, [...path, "text"]);
    if (typeof text !== "string" || spend.spent()) continue;
    const shorter = firstWord(text);
    if (shorter === text) continue;
    const candidate = setAt(current, [...path, "text"], shorter);
    spend.count();
    if (await keeps(candidate)) current = candidate;
  }
  return current;
};

/** Keys an operation needs to name what it acts on: never dropped. */
const ADDRESS_KEYS: ReadonlySet<string> = new Set([
  "type",
  "id",
  "blockId",
  "endBlockId",
  "commentId",
]);

/** Simpler versions of one payload value: gone, shorter, lower. */
const simpler = (key: string, value: Json, top: boolean): Json[] => {
  const options: Json[] = [];
  if (!(top && ADDRESS_KEYS.has(key))) options.push(undefined);
  if (typeof value === "string") {
    const shorter = firstWord(value);
    if (shorter !== value && shorter !== "") options.push(shorter);
  } else if (
    typeof value === "number" &&
    Number.isInteger(value) &&
    value > 0
  ) {
    options.push(0);
    if (value > 1) options.push(Math.floor(value / 2));
  }
  return options;
};

/**
 * `operations` with their payloads cut to what `keeps` still accepts: each
 * optional key dropped, each string cut to its first word, each offset
 * lowered, one level into nested objects (a range, a property set).
 */
export const shrinkPayloads = async (
  operations: readonly Record<string, unknown>[],
  keeps: Keeps<Record<string, unknown>[]>,
  spend: Spend,
): Promise<Record<string, unknown>[]> => {
  let current = structuredClone([...operations]);
  for (let index = 0; index < current.length; index += 1) {
    const paths: Path[] = [];
    for (const [key, value] of Object.entries(current[index] ?? {})) {
      paths.push([index, key]);
      if (value !== null && typeof value === "object" && !Array.isArray(value))
        for (const inner of Object.keys(value)) paths.push([index, key, inner]);
    }
    for (const path of paths) {
      for (;;) {
        if (spend.spent()) return current;
        const value = at(current, path);
        if (value === undefined) break;
        let changed = false;
        for (const option of simpler(
          String(path.at(-1)),
          value,
          path.length === 2,
        )) {
          const candidate = setAt(current, path, option);
          spend.count();
          if (await keeps(candidate)) {
            current = candidate;
            changed = true;
            break;
          }
        }
        // A lowered offset may lower again; a dropped key is gone.
        if (!changed || typeof at(current, path) !== "number") break;
      }
    }
  }
  return current;
};
