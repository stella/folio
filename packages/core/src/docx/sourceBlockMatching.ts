import type { BlockContent, DocumentBody } from "../types/document";

export type BlockMatch = {
  originalIndex: number | undefined;
  unchanged: boolean;
};
export const isContainerBlock = (block: BlockContent | undefined) =>
  block?.type === "table" ||
  block?.type === "blockSdt" ||
  block?.type === "blockCustomXml";

/** What of a trusted source a save writes although its model is unchanged. */
export type SourceReplayOptions = {
  /**
   * Paragraphs, by `idKey`, whose source may show other text than their model
   * read from it: opening filled a control in them, and an edit reached it.
   * They are written from the model where it does; every other keeps its bytes.
   */
  refilledParagraphs?: ReadonlySet<string> | undefined;
};

type Comparison = "body" | "block" | "paragraphFormatting";

const childMode = (
  mode: Comparison,
  value: object,
  key: string,
): Comparison => {
  if (mode === "body") return mode;
  return key === "formatting" && "type" in value && value.type === "paragraph"
    ? "paragraphFormatting"
    : "block";
};

// Whole-part replay also requires property order. A block ignores computed list markers.
const included = (value: object, key: string, mode: Comparison) =>
  !(mode === "paragraphFormatting" && key === "numPrFromStyle") &&
  Object.hasOwn(value, key) &&
  Reflect.get(value, key) !== undefined &&
  !(
    mode === "block" &&
    key === "listRendering" &&
    "type" in value &&
    value.type === "paragraph"
  );

function* bodyKeys(value: object) {
  for (const key in value) if (included(value, key, "body")) yield key;
}

const sameValue = (
  left: unknown,
  right: unknown,
  mode: Comparison,
): boolean => {
  if (left === right) return true;
  if (
    left === null ||
    right === null ||
    typeof left !== "object" ||
    typeof right !== "object"
  )
    return false;
  if (Array.isArray(left)) {
    if (!Array.isArray(right) || left.length !== right.length) return false;
    for (let i = 0; i < left.length; i++)
      if (!sameValue(left[i], right[i], mode)) return false;
    return true;
  }
  if (Array.isArray(right)) return false;
  const order = mode === "body" ? bodyKeys(right) : undefined;
  let count = 0;
  for (const key in left) {
    if (!included(left, key, mode)) continue;
    if (order ? order.next().value !== key : !Object.hasOwn(right, key))
      return false;
    if (
      !sameValue(
        Reflect.get(left, key),
        Reflect.get(right, key),
        childMode(mode, left, key),
      )
    )
      return false;
    count++;
  }
  if (order) return order.next().done === true;
  for (const key in right) if (included(right, key, mode)) count--;
  return count === 0;
};

export const sameSourceBlock = (left: BlockContent, right: BlockContent) =>
  sameValue(left, right, "block");

export const sameDocumentBody = (
  current: DocumentBody,
  baseline: DocumentBody,
) => sameValue(current, baseline, "body");

const paragraphIdentity = (value: BlockContent | undefined) =>
  value?.type === "paragraph" ? value.paraId?.toUpperCase() : undefined;

/** Whether any of `blocks`, at any depth of the story, is one of `refilled`. */
export const holdsRefilled = (
  blocks: readonly BlockContent[],
  refilled: ReadonlySet<string> | undefined,
): boolean =>
  refilled !== undefined &&
  refilled.size > 0 &&
  blocks.some((block) => {
    if (block.type === "paragraph")
      return refilled.has(paragraphIdentity(block) ?? "");
    if (block.type === "table")
      return block.rows.some(({ cells }) =>
        cells.some(({ content }) => holdsRefilled(content, refilled)),
      );
    return (
      (block.type === "blockSdt" || block.type === "blockCustomXml") &&
      holdsRefilled(block.content, refilled)
    );
  });

// Only necessary facts. Interior text and most formatting need no inspection here.
const bucketKey = (block: BlockContent) => {
  switch (block.type) {
    case "paragraph":
      return "p:" + block.content.length;
    case "table": {
      const first = block.rows.at(0)?.cells,
        last = block.rows.at(-1)?.cells;
      return [
        "t",
        block.rows.length,
        block.columnWidths?.length,
        first?.length,
        last?.length,
        paragraphIdentity(first?.at(0)?.content.at(0)),
        paragraphIdentity(last?.at(-1)?.content.at(-1)),
      ].join(":");
    }
    case "blockSdt":
    case "blockCustomXml":
      return block.type + ":" + block.content.length;
    case "preservedBlock":
      return "xml:" + block.xml.length;
    default:
      return block.type + ":" + block.id;
  }
};

// Refine only crowded buckets. Addition makes object order immaterial. A
// collision still requires equality and never changes the source order.
const createStructuralHash = () => {
  // A fresh odd factor changes bucket placement only, never the winner.
  const factor = (Math.floor(Math.random() * 0x20000000) << 3) | 3;
  const hashText = (text: string, seed: number) => {
    let hash = seed;
    for (let i = 0; i < text.length; i++)
      hash = (Math.imul(hash, factor) + text.charCodeAt(i)) | 0;
    return hash;
  };
  const hashValue = (value: unknown, mode: Comparison = "block"): number => {
    if (typeof value === "number") return hashText(String(value), 7);
    if (typeof value === "boolean") return value ? 1 : 2;
    if (typeof value === "string") return hashText(value, 3);
    if (value === null || typeof value !== "object") return 4;
    if (Array.isArray(value)) {
      let hash = 5;
      for (const child of value)
        hash = (Math.imul(hash, factor) + hashValue(child)) | 0;
      return hash;
    }
    let hash = 6;
    for (const key in value) {
      if (!included(value, key, mode)) continue;
      hash =
        (hash +
          (Math.imul(hashValue(key), factor) ^
            hashValue(Reflect.get(value, key), childMode(mode, value, key)))) |
        0;
    }
    return hash;
  };
  return hashValue;
};

const MAX_LINEAR_CANDIDATES = 4;
type Queue = {
  indices: number[];
  cursor: number;
  refined?: Map<number, Queue>;
};
const queueFor = <K>(map: Map<K, Queue>, key: K): Queue => {
  const present = map.get(key);
  if (present) return present;
  const queue = { indices: [], cursor: 0 };
  map.set(key, queue);
  return queue;
};

export const matchBlocks = (
  baseline: readonly BlockContent[],
  current: readonly BlockContent[],
): BlockMatch[] => {
  const matches: BlockMatch[] = [];
  const identities = new Map<string, Queue>();
  const buckets = new Map<string, Queue>();
  for (const [index, source] of baseline.entries()) {
    if (matches.length === current.length) return matches;
    const id = paragraphIdentity(source);
    const block = current[index];
    if (index === matches.length && block && id === paragraphIdentity(block)) {
      const unchanged = sameValue(block, source, "block");
      if (unchanged || id !== undefined) {
        matches.push({ originalIndex: index, unchanged });
        continue;
      }
    }
    // An identified paragraph can only match by id: its id is part of its value.
    const queue =
      id === undefined
        ? queueFor(buckets, bucketKey(source))
        : queueFor(identities, id);
    queue.indices.push(index);
  }
  const prefix = matches.length;
  const used = new Set<number>();
  let structuralHash: ReturnType<typeof createStructuralHash> | undefined;
  const byValue = (block: BlockContent, index: number) => {
    let queue = buckets.get(bucketKey(block));
    if (!queue) return undefined;
    if (queue.indices.length > MAX_LINEAR_CANDIDATES) {
      structuralHash ??= createStructuralHash();
      if (!queue.refined) {
        queue.refined = new Map();
        for (const i of queue.indices)
          queueFor(queue.refined, structuralHash(baseline[i])).indices.push(i);
      }
      queue = queue.refined.get(structuralHash(block));
      if (!queue) return undefined;
    }
    // Advance only over consumed entries. A miss can still win a later search.
    while (queue.cursor < queue.indices.length) {
      const first = queue.indices[queue.cursor];
      if (first !== undefined && !used.has(first)) break;
      queue.cursor++;
    }
    for (let i = queue.cursor; i < queue.indices.length; i++) {
      const candidate = queue.indices[i];
      if (candidate === undefined || used.has(candidate)) continue;
      if (index === prefix && candidate === prefix) continue; // Already failed the prefix comparison.
      if (sameValue(block, baseline[candidate], "block")) return candidate;
    }
    return undefined;
  };
  for (const [index, block] of current.entries()) {
    if (index < prefix) continue;
    const id = paragraphIdentity(block);
    if (id !== undefined) {
      const queue = identities.get(id);
      const originalIndex = queue?.indices[queue.cursor++];
      matches.push({
        originalIndex,
        unchanged:
          originalIndex !== undefined &&
          sameValue(block, baseline[originalIndex], "block"),
      });
      continue;
    }
    let originalIndex = byValue(block, index);
    const unchanged = originalIndex !== undefined;
    if (
      !unchanged &&
      isContainerBlock(block) &&
      !used.has(index) &&
      baseline[index]?.type === block.type
    )
      originalIndex = index;
    if (originalIndex !== undefined) used.add(originalIndex);
    matches.push({ originalIndex, unchanged });
  }
  return matches;
};
