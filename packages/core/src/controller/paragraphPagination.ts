import type { Node as PMNode } from "prosemirror-model";

import {
  measuredLineAdvance,
  measuredLineBaseline,
} from "../layout-engine/lineFlow";
import { getParagraphFragmentPmRange } from "../layout-engine/paragraphFragmentRange";
import type {
  FlowBlock,
  Layout,
  LayoutOptions,
  ParagraphMeasure,
} from "../layout-engine/types";
import {
  type DirtyRange,
  findDirtyBlockIndexes,
} from "../paged-layout/incrementalMeasure";
import type { LayoutArtifacts } from "./layoutSession";

// Fields, wrapped objects and content controls can change placement or
// carry positions outside a fragment's own range.
function hasLocalPlacement(block: FlowBlock): boolean {
  switch (block.kind) {
    case "sectionBreak":
    case "pageBreak":
      return true;
    case "paragraph":
      return (
        (block.sdtGroups?.length ?? 0) === 0 &&
        block.fixedPosition === undefined &&
        !block.attrs?.runInWithNext &&
        block.runs.every(
          (run) =>
            run.kind !== "field" &&
            (run.kind !== "image" ||
              (!run.position && run.displayMode !== "float")) &&
            !("footnoteRefId" in run) &&
            !("endnoteRefId" in run),
        )
      );
    case "table":
      return (
        !block.floating &&
        (block.sdtGroups?.length ?? 0) === 0 &&
        block.rows.every((row) =>
          row.cells.every((cell) =>
            cell.blocks.every(
              (child) => child.kind === "paragraph" && hasLocalPlacement(child),
            ),
          ),
        )
      );
    default:
      return false;
  }
}

// Called before adding note maps. The remaining page settings are plain
// values, including the resolved space reserved for headers and footers.
export function paginationKey(blocks: FlowBlock[], options: LayoutOptions) {
  return blocks.every(hasLocalPlacement) ? JSON.stringify(options) : undefined;
}

function sameLines(before: ParagraphMeasure, after: ParagraphMeasure) {
  return (
    before.totalHeight === after.totalHeight &&
    before.lines.length === after.lines.length &&
    before.lines.every((line, index) => {
      const next = after.lines[index];
      return (
        next !== undefined &&
        measuredLineAdvance(line) === measuredLineAdvance(next) &&
        measuredLineBaseline(line) === measuredLineBaseline(next) &&
        line.textHeight === next.textHeight &&
        line.renderedPageBreakBefore === next.renderedPageBreakBefore
      );
    })
  );
}

type ReuseOptions = {
  previous: LayoutArtifacts;
  current: LayoutArtifacts;
  before: PMNode;
  after: PMNode;
  dirtyRange: DirtyRange;
  optionsKey: string;
};

export function reuseParagraphPages({
  previous,
  current,
  before,
  after,
  dirtyRange,
  optionsKey,
}: ReuseOptions): Layout | undefined {
  const cached = previous.pagination;
  if (
    !cached ||
    cached.optionsKey !== optionsKey ||
    previous.blocks.length !== current.blocks.length
  )
    return undefined;
  const indexes = findDirtyBlockIndexes(current.blocks, dirtyRange);
  const index = indexes.at(0);
  if (index === undefined || indexes.length !== 1) return undefined;
  const old = previous.blocks[index];
  const block = current.blocks[index];
  const measured = current.measures[index];
  const prior = previous.measures[index];
  const delta = after.content.size - before.content.size;
  const { from, to } = dirtyRange;
  if (
    old?.kind !== "paragraph" ||
    block?.kind !== "paragraph" ||
    old.id !== block.id ||
    old.pmStart === undefined ||
    old.pmEnd === undefined ||
    old.pmStart !== block.pmStart ||
    block.pmEnd !== old.pmEnd + delta ||
    from <= old.pmStart ||
    to >= block.pmEnd ||
    to - delta < from ||
    prior?.kind !== "paragraph" ||
    measured?.kind !== "paragraph" ||
    !sameLines(prior, measured) ||
    !old.runs.every((run) => run.kind === "text") ||
    !block.runs.every((run) => run.kind === "text") ||
    JSON.stringify(old.attrs) !== JSON.stringify(block.attrs)
  )
    return undefined;

  const left = before.resolve(from);
  const right = after.resolve(from);
  if (
    left.depth !== 1 ||
    right.depth !== 1 ||
    !left.parent.sameMarkup(right.parent) ||
    left.start() !== right.start() ||
    to > right.end() ||
    to - delta > left.end() ||
    !left.parent.textContent ||
    !right.parent.textContent
  )
    return undefined;

  for (let i = 0; i < current.blocks.length; i++) {
    const a = previous.blocks[i];
    const b = current.blocks[i];
    if (
      !a ||
      !b ||
      a.id !== b.id ||
      a.kind !== b.kind ||
      previous.blockWidths[i] !== current.blockWidths[i] ||
      (b.kind === "sectionBreak" && JSON.stringify(a) !== JSON.stringify(b))
    )
      return undefined;
  }

  const end = old.pmEnd;
  let found = false;
  const pages: Layout["pages"] = [];
  for (const page of cached.layout.pages) {
    const last = page.fragments.at(-1)?.pmEnd;
    if (last !== undefined && last < from) {
      pages.push(page);
      continue;
    }
    const fragments: typeof page.fragments = [];
    for (const fragment of page.fragments) {
      if (fragment.kind === "paragraph" && fragment.blockId === block.id) {
        found = true;
        fragments.push({
          ...fragment,
          ...getParagraphFragmentPmRange(
            block,
            measured,
            fragment.fromLine,
            fragment.toLine,
          ),
        });
      } else if (
        !delta ||
        fragment.pmStart === undefined ||
        fragment.pmStart < end ||
        fragment.pmEnd === undefined
      ) {
        fragments.push(fragment);
      } else {
        fragments.push({
          ...fragment,
          pmStart: fragment.pmStart + delta,
          pmEnd: fragment.pmEnd + delta,
        });
      }
    }
    pages.push({ ...page, fragments });
  }
  return found ? { ...cached.layout, pages } : undefined;
}
