import type { Node as PMNode } from "prosemirror-model";

import {
  measuredLineAdvance,
  measuredLineBaseline,
} from "../layout-engine/lineFlow";
import { getParagraphFragmentPmRange } from "../layout-engine/paragraphFragmentRange";
import { isFloatingImageRun } from "../layout-engine/types";
import type {
  BlockId,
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

// A page with a field, note or anchor can be replayed unchanged, but
// placement within it needs its original wrap, field and note inputs.
export function placementScope(
  block: FlowBlock,
): "local" | "page" | "unsupported" {
  switch (block.kind) {
    case "sectionBreak":
    case "pageBreak":
      return "local";
    case "paragraph": {
      if (
        (block.sdtGroups?.length ?? 0) > 0 ||
        block.fixedPosition !== undefined ||
        block.attrs?.runInWithNext
      )
        return "unsupported";
      let scope: "local" | "page" = "local";
      for (const run of block.runs) {
        switch (run.kind) {
          case "field":
            scope = "page";
            break;
          case "text":
            if (
              run.footnoteRefId !== undefined ||
              run.endnoteRefId !== undefined
            )
              scope = "page";
            break;
          case "image":
            if (run.position !== undefined || isFloatingImageRun(run))
              scope = "page";
            break;
          case "tab":
          case "lineBreak":
          case "renderedPageBreak":
          case "math":
            break;
          default:
            return "unsupported";
        }
      }
      return scope;
    }
    case "table": {
      if ((block.sdtGroups?.length ?? 0) > 0) return "unsupported";
      let scope: "local" | "page" = block.floating ? "page" : "local";
      for (const row of block.rows)
        for (const cell of row.cells)
          for (const child of cell.blocks) {
            if (child.kind !== "paragraph") return "unsupported";
            const nested = placementScope(child);
            if (nested === "unsupported") return nested;
            if (nested === "page") scope = nested;
          }
      return scope;
    }
    default:
      return "unsupported";
  }
}

// Cache the pages whose placement reads nonlocal data. A split block
// protects every page it reaches, including continuations of a note.
export function dependentPages(blocks: FlowBlock[], layout: Layout) {
  const dependent = new Set<BlockId>();
  for (const block of blocks) {
    const scope = placementScope(block);
    if (scope === "unsupported") return undefined;
    if (scope === "page") dependent.add(block.id);
  }
  const pages = new Set<number>();
  for (const page of layout.pages) {
    if (
      (page.footnoteIds?.length ?? 0) > 0 ||
      (page.footnoteWindows?.length ?? 0) > 0 ||
      page.fragments.some((fragment) => dependent.has(fragment.blockId))
    )
      pages.add(page.number);
  }
  return pages;
}

// Include the height and minimum head of each note, even when the map
// changes without changing the paragraph that references it.
export function paginationKey(options: LayoutOptions) {
  return JSON.stringify(options, (_key, value: unknown) =>
    value instanceof Map ? [...value] : value,
  );
}

const touchesFloat = (line: ParagraphMeasure["lines"][number]) =>
  line.leftOffset !== undefined ||
  line.rightOffset !== undefined ||
  line.floatSkipBefore !== undefined;

function sameLines(before: ParagraphMeasure, after: ParagraphMeasure) {
  return (
    before.totalHeight === after.totalHeight &&
    before.lines.length === after.lines.length &&
    before.lines.every((line, index) => {
      const next = after.lines[index];
      return (
        next !== undefined &&
        !touchesFloat(line) &&
        !touchesFloat(next) &&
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
  const prior = cached.measures[index];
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
    placementScope(old) !== "local" ||
    placementScope(block) !== "local" ||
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

  // The committed document diff proves the other paragraphs unchanged.
  // With identical line advances and spacing, the incoming block, line
  // and note carry at every boundary are unchanged too.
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
    if (
      cached.dependentPages.has(page.number) &&
      page.fragments.some((fragment) => fragment.blockId === block.id)
    )
      return undefined;
    const last = page.fragments.at(-1)?.pmEnd;
    if (last !== undefined && last <= old.pmStart) {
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
