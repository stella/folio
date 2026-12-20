/** Range endpoints whose deletion would unbalance a previously balanced range. */
import type {
  BlockContent,
  DocumentBody,
  Paragraph,
  TrackedChangeInfo,
} from "../model/document";
import {
  asParagraphContent,
  childNodes,
  compareGaps,
  coversContent,
  type Gap,
  type InlineNode,
  type LeafPlace,
  leafPlaces,
  rebuildNode,
} from "./leaves";
import { rangeBoundaryDefinitions } from "./rangeBoundaries";
import { isOwnRecord } from "./revisionOwner";

const BOUNDARY_SIDES = rangeBoundaryDefinitions();
/** Bookmarks may be unpaired; comment and move ranges must remain balanced. */
const BALANCED_FAMILIES: ReadonlySet<string> = new Set([
  "comment",
  "moveFrom",
  "moveTo",
]);

const hasBoundaryType = (type: string): type is keyof typeof BOUNDARY_SIDES =>
  Object.hasOwn(BOUNDARY_SIDES, type);

const balancedRangeOf = (node: { type: string; id?: unknown }) => {
  if (!hasBoundaryType(node.type)) return undefined;
  const { family, side } = BOUNDARY_SIDES[node.type];
  return BALANCED_FAMILIES.has(family)
    ? { key: `${family}:${String(node.id)}`, side }
    : undefined;
};

type InsertionRun = { start: number; info: TrackedChangeInfo };

const sameEdit = (
  left: TrackedChangeInfo | undefined,
  right: TrackedChangeInfo,
) => left !== undefined && left.date === right.date && isOwnRecord(left, right);

/**
 * One marker of a range: its side, how many leaves with content that stand
 * after the resolution come before it, and whether it stands or goes.
 */
type Occurrence = {
  side: "start" | "end";
  standingBefore: number;
  insertion: InsertionRun | undefined;
} & (
  | { type: "standing" }
  | {
      type: "removed";
      paragraph: Paragraph;
      path: string;
      owner: TrackedChangeInfo | undefined;
    }
);

const wellFormed = (occurrences: readonly Occurrence[]): boolean => {
  let open = 0;
  for (const { side } of occurrences) {
    open += side === "start" ? 1 : -1;
    if (open < 0) return false;
  }
  return open === 0;
};

type KeptDeletionBoundaryPathsOptions = {
  body: Pick<DocumentBody, "content">;
  selected?: ReadonlySet<number>;
  removes: (leaf: LeafPlace, paragraph: Paragraph) => boolean;
};

/**
 * Source paths to retain, per paragraph. Paths identify occurrences even when
 * two positions hold the same immutable marker object. A complete
 * source-ordered group goes only when its standing markers stay balanced and
 * no unrelated content standing after resolution lies between its ends, as when it
 * sits whole in removed content; malformed ranges are not repaired.
 */
export const keptDeletionBoundaryPaths = ({
  body,
  selected,
  removes,
}: KeptDeletionBoundaryPathsOptions): Map<Paragraph, Set<string>> => {
  const ranges = new Map<string, Occurrence[]>();
  const removedReferences = new Map<string, TrackedChangeInfo>();
  const keptReferences = new Set<string>();
  let standingBefore = 0;
  let insertion: InsertionRun | undefined;
  const deletionOf = ({ ancestors }: LeafPlace) => {
    for (const ancestor of ancestors)
      if (ancestor.type === "deletion" && selected?.has(ancestor.info.id))
        return ancestor.info;
    return undefined;
  };
  const record = (
    range: NonNullable<ReturnType<typeof balancedRangeOf>>,
    occurrence: Occurrence,
  ): void => {
    const occurrences = ranges.get(range.key) ?? [];
    occurrences.push(occurrence);
    ranges.set(range.key, occurrences);
  };
  const visit = (blocks: readonly BlockContent[]): void => {
    for (const block of blocks) {
      const range = balancedRangeOf(block);
      if (range !== undefined) {
        record(range, {
          type: "standing",
          side: range.side,
          standingBefore,
          insertion,
        });
        continue;
      }
      switch (block.type) {
        case "paragraph":
          for (const leaf of leafPlaces(block.content)) {
            const boundary = balancedRangeOf(leaf.node);
            if (boundary === undefined) {
              if (leaf.node.type === "commentReference") {
                const key = `comment:${String(leaf.node.id)}`;
                const info = deletionOf(leaf);
                if (info && !removedReferences.has(key))
                  removedReferences.set(key, info);
                else keptReferences.add(key);
              }
              if (coversContent(leaf.node) && !removes(leaf, block)) {
                const added =
                  selected &&
                  leaf.ancestors.find(
                    (node) =>
                      node.type === "insertion" && selected.has(node.info.id),
                  );
                if (added?.type !== "insertion") insertion = undefined;
                else if (!sameEdit(insertion?.info, added.info))
                  insertion = { start: standingBefore, info: added.info };
                standingBefore += 1;
              }
              continue;
            }
            record(
              boundary,
              removes(leaf, block)
                ? {
                    type: "removed",
                    owner: deletionOf(leaf),
                    side: boundary.side,
                    standingBefore,
                    insertion,
                    paragraph: block,
                    path: leaf.path.join("."),
                  }
                : {
                    type: "standing",
                    side: boundary.side,
                    standingBefore,
                    insertion,
                  },
            );
          }
          break;
        case "table":
          for (const row of block.rows)
            for (const cell of row.cells) visit(cell.content);
          break;
        case "blockSdt":
        case "blockCustomXml":
          visit(block.content);
          break;
        case "preservedBlock":
        case "bookmarkStart":
        case "bookmarkEnd":
        case "commentRangeStart":
        case "commentRangeEnd":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          break;
        default: {
          const unreachable: never = block;
          return unreachable;
        }
      }
    }
  };
  visit(body.content);
  const kept = new Map<Paragraph, Set<string>>();
  for (const [key, occurrences] of ranges) {
    if (!wellFormed(occurrences)) continue;
    // A replacement can own the complete thread even when the inserted
    // words stand between its markers. Never infer ownership from a lone
    // endpoint, a reused range id, or a reference that stays in the story.
    const opening = occurrences.at(0);
    const replacement = occurrences.at(1)?.insertion;
    if (
      occurrences.length === 2 &&
      replacement &&
      opening !== undefined &&
      replacement.start <= opening.standingBefore &&
      sameEdit(removedReferences.get(key), replacement.info) &&
      !keptReferences.has(key) &&
      occurrences.every(
        (marker) =>
          marker.type === "removed" && sameEdit(marker.owner, replacement.info),
      )
    )
      continue;
    // Separate source-ordered pairs remain separate ranges even when they
    // share an ID. Nested duplicate endpoints stay one ambiguous group.
    let group: Occurrence[] = [];
    let depth = 0;
    for (const occurrence of occurrences) {
      group.push(occurrence);
      depth += occurrence.side === "start" ? 1 : -1;
      if (depth !== 0) continue;
      const first = group.at(0)?.standingBefore ?? 0;
      const last = group.at(-1)?.standingBefore ?? 0;
      if (
        last > first ||
        !wellFormed(group.filter(({ type }) => type === "standing"))
      )
        for (const removed of group) {
          if (removed.type !== "removed") continue;
          const paths = kept.get(removed.paragraph) ?? new Set<string>();
          paths.add(removed.path);
          kept.set(removed.paragraph, paths);
        }
      group = [];
    }
  }
  return kept;
};

type KeptDeletionBoundariesOptions = {
  body: Pick<DocumentBody, "content">;
  paragraph: Paragraph;
  from: Gap;
  to: Gap;
};

export const keptDeletionBoundaries = ({
  body,
  paragraph,
  from,
  to,
}: KeptDeletionBoundariesOptions): LeafPlace[] => {
  const leaves = leafPlaces(paragraph.content);
  const covered = leaves.filter(
    ({ node, before, after }) =>
      balancedRangeOf(node) !== undefined &&
      compareGaps(from, before) <= 0 &&
      compareGaps(after, to) <= 0,
  );
  if (covered.length === 0) return [];
  const paths = keptDeletionBoundaryPaths({
    body,
    removes: (leaf, owner) =>
      owner === paragraph &&
      compareGaps(from, leaf.before) <= 0 &&
      compareGaps(leaf.after, to) <= 0,
  }).get(paragraph);
  return paths === undefined
    ? []
    : covered.filter(({ path }) => paths.has(path.join(".")));
};

/** Give each retained occurrence its own identity for the revision partitioner. */
export const isolateKeptDeletionBoundaries = (
  paragraph: Paragraph,
  leaves: readonly LeafPlace[],
) => {
  if (leaves.length === 0) return { items: paragraph.content };
  const keptBoundaries = new Set<InlineNode>();
  const paths = new Set<string>();
  const parents = new Set<string>();
  for (const { path } of leaves) {
    paths.add(path.join("."));
    for (let depth = 1; depth < path.length; depth++)
      parents.add(path.slice(0, depth).join("."));
  }
  const isolate = (
    nodes: readonly InlineNode[],
    prefix: string,
  ): InlineNode[] =>
    nodes.map((node, index) => {
      const path = `${prefix}${index}`;
      if (paths.has(path)) {
        const occurrence = { ...node };
        keptBoundaries.add(occurrence);
        return occurrence;
      }
      if (!parents.has(path)) return node;
      const children = childNodes(node);
      return children === undefined
        ? node
        : rebuildNode(node, isolate(children, `${path}.`));
    });
  return {
    items: asParagraphContent(isolate(paragraph.content, "")),
    keptBoundaries,
  };
};
