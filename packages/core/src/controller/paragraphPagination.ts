import type { Node as PMNode } from "prosemirror-model";

import { fieldValuesEqual } from "../fields/resolveFieldValues";
import { hasPageBreakBefore } from "../layout-engine/keep-together";
import {
  measuredLineAdvance,
  measuredLineBaseline,
} from "../layout-engine/lineFlow";
import { getParagraphFragmentPmRange } from "../layout-engine/paragraphFragmentRange";
import type {
  FieldTextValues,
  FlowBlock,
  Layout,
  LayoutOptions,
  MeasuredFieldText,
  ParagraphBlock,
  ParagraphMeasure,
} from "../layout-engine/types";
import {
  type DirtyRange,
  findDirtyBlockIndexes,
  type IncrementalMeasureInput,
} from "../paged-layout/incrementalMeasure";
import type { LayoutArtifacts, PaginationPass } from "./layoutSession";

// Only these blocks keep all body positions in the fragment range or
// in the freshly converted flow or in the control stack shifted below.
export function canShiftPlacement(block: FlowBlock): boolean {
  switch (block.kind) {
    case "pageBreak":
    case "sectionBreak":
      return true;
    case "paragraph":
      return block.fixedPosition === undefined && !block.attrs?.runInWithNext;
    case "table":
      return block.rows.every((row) =>
        row.cells.every((cell) =>
          cell.blocks.every(
            (child) => child.kind === "paragraph" && canShiftPlacement(child),
          ),
        ),
      );
    default:
      return false;
  }
}

// A text edit must neither add nor remove an anchor, field or note reference.
export function hasLocalText(block: ParagraphBlock) {
  return (
    canShiftPlacement(block) &&
    (block.sdtGroups?.length ?? 0) === 0 &&
    block.runs.every(
      (run) =>
        run.kind === "text" &&
        run.footnoteRefId === undefined &&
        run.endnoteRefId === undefined,
    )
  );
}

type PlainOption =
  | string
  | number
  | boolean
  | undefined
  | readonly PlainOption[]
  | { readonly [name: string]: PlainOption };

// Name every non-JSON input. A new collection or function in the rest of
// LayoutOptions must acquire a representation before it can enter the key.
export function paginationKey(options: LayoutOptions) {
  const {
    footnoteReservedHeights,
    footnoteCarriedHeights,
    footnoteHeightById,
    footnoteHeadHeightById,
    noteAreas,
    ...plain
  } = options;
  if (noteAreas) return undefined;
  if (
    !footnoteReservedHeights &&
    !footnoteCarriedHeights &&
    !footnoteHeightById &&
    !footnoteHeadHeightById
  )
    return JSON.stringify(options);
  return JSON.stringify({
    ...(plain satisfies Record<string, PlainOption>),
    footnoteReservedHeights: footnoteReservedHeights && [
      ...footnoteReservedHeights,
    ],
    footnoteCarriedHeights: footnoteCarriedHeights && [
      ...footnoteCarriedHeights,
    ],
    footnoteHeightById: footnoteHeightById && [...footnoteHeightById],
    footnoteHeadHeightById: footnoteHeadHeightById && [
      ...footnoteHeadHeightById,
    ],
  });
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

type LocalEditOptions = {
  previous: LayoutArtifacts;
  current: Pick<LayoutArtifacts, "blocks" | "blockWidths">;
  before: PMNode;
  after: PMNode;
  dirtyRange: DirtyRange;
};

type LocalEdit = {
  cached: NonNullable<LayoutArtifacts["pagination"]>;
  prior: ParagraphMeasure;
  block: Extract<LayoutArtifacts["blocks"][number], { kind: "paragraph" }>;
  index: number;
  width: number;
  delta: number;
  start: number;
  end: number;
  previous: LayoutArtifacts;
};

export function localParagraphEdit({
  previous,
  current,
  before,
  after,
  dirtyRange,
}: LocalEditOptions): LocalEdit | undefined {
  const cached = previous.pagination;
  if (
    !cached ||
    previous.measures.length !== current.blocks.length ||
    previous.blocks.length !== current.blocks.length
  )
    return undefined;
  const indexes = findDirtyBlockIndexes(current.blocks, dirtyRange);
  const index = indexes.at(0);
  if (index === undefined || indexes.length !== 1) return undefined;
  const old = previous.blocks[index];
  const block = current.blocks[index];
  const width = current.blockWidths[index];
  const prior = (cached.passes?.at(0)?.measures ?? previous.measures)[index];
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
    width === undefined ||
    !hasLocalText(old) ||
    !hasLocalText(block) ||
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

  return {
    cached,
    prior,
    block,
    index,
    width,
    delta,
    start: old.pmStart,
    end: old.pmEnd,
    previous,
  };
}

// A change in height can change wrap below the edit, even when the edited
// lines themselves were clear. Only hard boundaries reset the wrap cursors.
// The edit proof excludes adding or removing an anchor in either direction.
export function measureLocalParagraph(
  edit: LocalEdit,
  measure: IncrementalMeasureInput["measureBlock"],
) {
  const { previous, index, block, width } = edit;
  let start = index;
  while (start > 0) {
    const current = previous.blocks[start];
    if (!current || current.kind === "pageBreak" || hasPageBreakBefore(current))
      break;
    start--;
  }
  for (let i = start; i < previous.blocks.length; i++) {
    const other = previous.blocks[i];
    if (
      !other ||
      (i > index && (other.kind === "pageBreak" || hasPageBreakBefore(other)))
    )
      break;
    if (
      (other.kind === "table" && other.floating) ||
      (other.kind === "paragraph" &&
        other.runs.some((run) => run.kind === "image"))
    )
      return undefined;
  }
  const measures = (
    edit.cached.passes?.at(0)?.measures ?? previous.measures
  ).slice();
  measures[index] = measure(block, width, index);
  return measures;
}

// A field is addressed by its run position. The edit cannot contain a field.
export function matchingPass(
  edit: LocalEdit | undefined,
  index: number,
  fields: FieldTextValues,
) {
  const pass = edit?.cached.passes?.at(index);
  if (!edit || !pass || !fields.size || !edit.delta)
    return pass && fieldValuesEqual(pass.fields, fields) ? pass : undefined;
  const shifted = new Map<number, MeasuredFieldText>();
  for (const [pos, value] of pass.fields)
    shifted.set(pos >= edit.end ? pos + edit.delta : pos, value);
  return fieldValuesEqual(shifted, fields) ? pass : undefined;
}

type ReuseOptions = {
  edit: LocalEdit;
  measures: LayoutArtifacts["measures"];
  optionsKey: string;
  pass?: PaginationPass | undefined;
};

export function reuseParagraphPages({
  edit,
  measures,
  optionsKey,
  pass,
}: ReuseOptions): Layout | undefined {
  const { block, index, delta, start, end } = edit;
  const cached = pass ?? edit.cached;
  const prior = pass ? pass.measures[index] : edit.prior;
  const measured = measures[index];
  // With identical line advances and spacing, the incoming block, line
  // and note carry at every boundary are unchanged too.
  if (
    cached.optionsKey !== optionsKey ||
    prior?.kind !== "paragraph" ||
    measured?.kind !== "paragraph" ||
    !sameLines(prior, measured)
  )
    return undefined;
  let found = false;
  const pages: Layout["pages"] = [];
  for (const page of cached.layout.pages) {
    const last = page.fragments.at(-1)?.pmEnd;
    if (last !== undefined && last <= start) {
      pages.push(page);
      continue;
    }
    const fragments: typeof page.fragments = [];
    for (const fragment of page.fragments) {
      if (fragment.kind === "paragraph" && fragment.blockId === block.id) {
        found = true;
        const {
          openingFieldText: _opening,
          closingFieldText: _closing,
          ...placed
        } = fragment;
        fragments.push({
          ...placed,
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
          ...(fragment.sdtGroups && {
            sdtGroups: fragment.sdtGroups.map((group) =>
              Object.assign({}, group, { pmPos: group.pmPos + delta }),
            ),
          }),
        });
      }
    }
    pages.push({ ...page, fragments });
  }
  return found ? { ...cached.layout, pages } : undefined;
}
