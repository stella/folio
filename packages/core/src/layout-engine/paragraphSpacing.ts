import { isTextAnchoredTable } from "./measure/floatingTablePosition";
import {
  buildTableCellGrid,
  getSourceCellAt,
  getSourceCellColumn,
  getTableGridColumnCount,
  type TableCellGrid,
} from "./measure/tableCellGrid";
import { noteTableOrigin } from "./measure/tableMeasureMemo";
import { continuesNumberedSequence } from "./paragraphSequence";
import type {
  FlowBlock,
  ParagraphBlock,
  ParagraphSpacing,
  TableBlock,
  TextBoxBlock,
} from "./types";

type EffectiveParagraphSpacing = Readonly<{
  before: number;
  after: number;
}>;

type ParagraphGapOptions = {
  adjacent: ParagraphSpacing["adjacent"];
  before: number;
  after: number;
};

/** Combine the sides remaining after contextual and list spacing suppression. */
export const resolveParagraphGap = ({
  before,
  after,
  adjacent,
}: ParagraphGapOptions): number =>
  adjacent === "add" ? before + after : Math.max(before, after);

/** At the start of a later column, flow omits leading paragraph spacing. */
export const isAtFollowingColumnStart = (
  columnIndex: number,
  isAtRegionStart: boolean,
): boolean => columnIndex > 0 && isAtRegionStart;

/** Whether a paragraph has no visible run content. */
export function isEmptyParagraph(block: ParagraphBlock): boolean {
  if (block.runs.length === 0) {
    return true;
  }
  if (block.runs.length !== 1) {
    return false;
  }
  const run = block.runs.at(0);
  return run?.kind === "text" && run.text === "";
}

/** Whether a visually empty paragraph carries authored formatting semantics. */
export const isAuthoredEmptyParagraph = (block: ParagraphBlock): boolean =>
  isEmptyParagraph(block) &&
  (block.attrs?.styleId !== undefined ||
    block.attrs?.hasDirectParagraphFormatting === true ||
    block.attrs?.hasDirectParagraphMarkFormatting === true);

/**
 * Resolve leading paragraph spacing after applying the empty-paragraph
 * inherited-spacing collapse rule.
 */
export const getParagraphSpacingBefore = (block: ParagraphBlock): number =>
  resolveEffectiveParagraphSpacing(block).before;

/**
 * Resolve trailing paragraph spacing after applying the empty-paragraph
 * inherited-spacing collapse rule.
 */
export const getParagraphSpacingAfter = (block: ParagraphBlock): number =>
  resolveEffectiveParagraphSpacing(block).after;

/** Resolve empty-paragraph spacing without modifying the authored block. */
export const resolveEffectiveParagraphSpacing = (
  block: ParagraphBlock,
): EffectiveParagraphSpacing => {
  const before = block.attrs?.spacing?.before ?? 0;
  const after = block.attrs?.spacing?.after ?? 0;
  if (!isEmptyParagraph(block) || isAuthoredEmptyParagraph(block)) {
    return { before, after };
  }
  return {
    before: block.attrs?.spacingExplicit?.before ? before : 0,
    after: block.attrs?.spacingExplicit?.after ? after : 0,
  };
};

type CellEdgeNeighbors = {
  previous: FlowBlock | undefined;
  next: FlowBlock | undefined;
};

/**
 * Which neighbour suppression a resolved variant of a block carries: a
 * paragraph's side, or a table's first cell after a same-style lead.
 */
type SpacingVariant = "before" | "after" | "lead";

/**
 * Each source block's resolved variants. Resolving a block again in the same
 * context hands out the same object, so measures memoized by identity hold.
 */
const spacingVariants = new WeakMap<
  FlowBlock,
  Map<SpacingVariant, FlowBlock>
>();

const rememberVariant = <T extends FlowBlock>(
  block: FlowBlock,
  variant: SpacingVariant,
  resolved: T,
): T => {
  const variants =
    spacingVariants.get(block) ?? new Map<SpacingVariant, FlowBlock>();
  variants.set(variant, resolved);
  spacingVariants.set(block, variants);
  return resolved;
};

/** `block` with its space on `side` dropped, one object per block and side. */
const suppressedSide = (
  block: ParagraphBlock,
  side: "before" | "after",
): ParagraphBlock => {
  const cached = spacingVariants.get(block)?.get(side);
  if (cached?.kind === "paragraph") {
    return cached;
  }
  return rememberVariant(block, side, {
    ...block,
    attrs: {
      ...block.attrs,
      spacing: { ...block.attrs?.spacing, [side]: 0 },
    },
  });
};

declare const resolvedSpacing: unique symbol;

/**
 * A story block whose paragraph spacing is resolved against its neighbours.
 * Only {@link resolveEffectiveParagraphSpacingTree} makes one, so measuring
 * and layout read the spacing the painters paint. Stories resolved apart may
 * be laid out back to back: spacing never resolves across a story's edge.
 */
export type ResolvedFlowBlock = FlowBlock & {
  readonly [resolvedSpacing]: true;
};

/**
 * Derive sequence-level spacing suppression with structural sharing.
 *
 * Contextual and automatic list spacing affect layout values, not authored
 * OOXML formatting. Only changed branches are cloned; the input tree remains
 * untouched and repeated resolution is idempotent. A block resolved again in
 * the same context resolves to the same object, so measures memoized by
 * identity hold across passes.
 */
export const resolveEffectiveParagraphSpacingTree = (
  blocks: FlowBlock[],
  cellEdges?: CellEdgeNeighbors,
): ResolvedFlowBlock[] => {
  blocks = resolveFloatingTableAnchorContextualSpacing(blocks);
  const resolved: FlowBlock[] = [];
  let changed = false;
  for (const [index, block] of blocks.entries()) {
    const next = resolveBlockSpacing({ blocks, index, cellEdges });
    changed ||= next !== block;
    resolved.push(next);
  }
  // SAFETY: the brand's only producer; every block was resolved above.
  return (changed ? resolved : blocks) as ResolvedFlowBlock[];
};

export const paragraphsShareStyle = (
  previous: ParagraphBlock,
  current: ParagraphBlock,
): boolean => previous.attrs?.styleId === current.attrs?.styleId;

/** Resolve contextual paragraph spacing across text-anchored tables. */
export const resolveFloatingTableAnchorContextualSpacing = (
  blocks: FlowBlock[],
): FlowBlock[] => {
  let result = blocks;
  for (let index = 1; index < blocks.length; index++) {
    if (!isTextAnchoredTable(blocks[index])) {
      continue;
    }
    const leadIndex = index - 1;
    do {
      index += 1;
    } while (isTextAnchoredTable(blocks[index]));

    const lead = result[leadIndex];
    const anchor = result[index];
    if (
      lead?.kind !== "paragraph" ||
      anchor?.kind !== "paragraph" ||
      !paragraphsShareStyle(lead, anchor)
    ) {
      continue;
    }
    if (lead.attrs?.contextualSpacing && lead.attrs.spacing?.after) {
      if (result === blocks) result = blocks.slice();
      result[leadIndex] = suppressedSide(lead, "after");
    }
    if (anchor.attrs?.contextualSpacing && anchor.attrs.spacing?.before) {
      if (result === blocks) result = blocks.slice();
      result[index] = suppressedSide(anchor, "before");
    }
  }
  return result;
};

/**
 * A story table's spacing, with its first cell's contextual space suppressed
 * when the paragraph before the table shares that cell paragraph's style.
 */
const resolveStoryTableSpacing = (
  block: TableBlock,
  lead: FlowBlock | undefined,
): TableBlock => {
  const paragraph = block.rows.at(0)?.cells.at(0)?.blocks.at(0);
  if (
    lead?.kind !== "paragraph" ||
    paragraph?.kind !== "paragraph" ||
    paragraph.attrs?.contextualSpacing !== true ||
    !paragraph.attrs.spacing?.before ||
    !paragraphsShareStyle(lead, paragraph)
  ) {
    return resolveTableSpacing(block);
  }
  // Every matching lead gives the same variant. It has its own measurement
  // identity, since the table can also follow a lead in a different style.
  const cached = spacingVariants.get(block)?.get("lead");
  if (cached?.kind === "table") {
    return cached;
  }
  return rememberVariant(
    block,
    "lead",
    resolveTableSpacing(block, { bodyLead: lead }),
  );
};

type SequenceSpacingContext = {
  blocks: readonly FlowBlock[];
  index: number;
  cellEdges?: CellEdgeNeighbors | undefined;
};

const resolveBlockSpacing = (context: SequenceSpacingContext): FlowBlock => {
  const { blocks, index } = context;
  const block = blocks[index]!; // SAFETY: called from blocks.map with the same index.
  if (block.kind === "paragraph") {
    return resolveParagraphSequenceSpacing(block, context);
  }
  if (block.kind === "table") {
    // Cell edges are given only for a cell's own story: a table there is
    // nested in a cell.
    return context.cellEdges === undefined
      ? resolveStoryTableSpacing(block, blocks[index - 1])
      : resolveTableSpacing(block, { inCell: true });
  }
  if (block.kind === "textBox") {
    return resolveTextBoxSpacing(block);
  }
  return block;
};

// A continuous section marker changes the page geometry but contributes no
// paragraph style. List membership still uses the immediate block neighbors.
const contextualNeighbor = (
  blocks: readonly FlowBlock[],
  index: number,
  direction: -1 | 1,
): FlowBlock | undefined => {
  let neighbor = blocks[index + direction];
  while (neighbor?.kind === "sectionBreak" && neighbor.type === "continuous") {
    index += direction;
    neighbor = blocks[index + direction];
  }
  return neighbor;
};

const resolveParagraphSequenceSpacing = (
  block: ParagraphBlock,
  { blocks, index, cellEdges }: SequenceSpacingContext,
): ParagraphBlock => {
  const spacing = block.attrs?.spacing;
  if (!spacing) {
    return block;
  }

  const previous = blocks[index - 1];
  const next = blocks[index + 1];
  // Contextual spacing crosses a cell edge. Numbering still compares only
  // paragraphs in this cell so the list keeps its outer margins.
  const contextualPrevious =
    index === 0 ? cellEdges?.previous : contextualNeighbor(blocks, index, -1);
  const contextualNext =
    index === blocks.length - 1
      ? cellEdges?.next
      : contextualNeighbor(blocks, index, 1);
  const suppressBefore =
    (contextualPrevious?.kind === "paragraph" &&
      block.attrs?.contextualSpacing === true &&
      paragraphsShareStyle(contextualPrevious, block)) ||
    (block.attrs?.automaticSpacing?.before === true &&
      continuesNumberedSequence(previous, block, "list"));
  const suppressAfter =
    (contextualNext?.kind === "paragraph" &&
      block.attrs?.contextualSpacing === true &&
      paragraphsShareStyle(block, contextualNext)) ||
    (next !== undefined &&
      block.attrs?.automaticSpacing?.after === true &&
      continuesNumberedSequence(block, next, "list"));

  let resolved = block;
  if (suppressBefore && spacing.before !== 0) {
    resolved = suppressedSide(resolved, "before");
  }
  if (suppressAfter && spacing.after !== 0) {
    resolved = suppressedSide(resolved, "after");
  }
  return resolved;
};

const resolveTextBoxContentSpacing = (
  blocks: TextBoxBlock["content"],
): TextBoxBlock["content"] => {
  let changed = false;
  const resolved = blocks.map((block, index) => {
    const next =
      block.kind === "table"
        ? resolveTableSpacing(block)
        : resolveParagraphSequenceSpacing(block, { blocks, index });
    if (next !== block) {
      changed = true;
    }
    return next;
  });
  return changed ? resolved : blocks;
};

/**
 * The end mark of a table row (§17.4.78 `w:tr`). It is a paragraph mark in the
 * default paragraph style, which a flow block names by carrying no `styleId`.
 */
const ROW_END_MARK: ParagraphBlock = {
  kind: "paragraph",
  id: "row-end-mark",
  runs: [],
};

/**
 * Whether no cell sits between `cell` and the given end of its row: a cell
 * merged down from a row above covers no grid column on that side.
 */
const isRowEdgeCell = (
  grid: TableCellGrid,
  rowIndex: number,
  cell: TableBlock["rows"][number]["cells"][number],
  side: "start" | "end",
): boolean => {
  const column = getSourceCellColumn(grid, cell);
  if (column === undefined) {
    return false;
  }
  const end = column + Math.max(1, Math.trunc(cell.colSpan ?? 1));
  for (const covered of grid.occupiedColumnsByRow.get(rowIndex) ?? []) {
    if (side === "start" ? covered < column : covered >= end) {
      return false;
    }
  }
  return true;
};

type ResolveTableSpacingOptions = {
  /** The paragraph before a table in the main document story. */
  bodyLead?: ParagraphBlock;
  /**
   * The table is nested in a table cell. Its first row then opens after a row
   * end mark, as every later row does, instead of after a body lead.
   */
  inCell?: boolean;
  grid?: TableCellGrid;
};

/** Derive the effective paragraph spacing of every cell story in a table. */
export const resolveTableSpacing = (
  block: TableBlock,
  {
    bodyLead,
    inCell = false,
    grid: measuredGrid,
  }: ResolveTableSpacingOptions = {},
): TableBlock => {
  const grid =
    measuredGrid ??
    buildTableCellGrid(block.rows, getTableGridColumnCount(block));
  let changed = false;
  const rows = block.rows.map((row, rowIndex) => {
    let rowChanged = false;
    const cells = row.cells.map((cell, index) => {
      const column = getSourceCellColumn(grid, cell);
      const previous = row.cells[index - 1];
      const next = row.cells[index + 1];
      const previousCell =
        column !== undefined &&
        previous &&
        getSourceCellAt(grid, rowIndex, column - 1) === previous
          ? previous
          : undefined;
      const nextColumn = next && getSourceCellColumn(grid, next);
      const nextCell =
        nextColumn !== undefined &&
        getSourceCellAt(grid, rowIndex, nextColumn - 1) === cell
          ? next
          : undefined;
      // §17.3.1.9 compares neighbours in document order across a cell edge.
      // A row's first and last cells meet a row end mark, except that the
      // first row's first cell of a body table meets the body paragraph
      // before the table, or nothing.
      let previousNeighbour: FlowBlock | undefined =
        previousCell?.blocks.at(-1);
      if (rowIndex === 0 && index === 0 && !inCell) {
        previousNeighbour = bodyLead;
      } else if (index === 0 && isRowEdgeCell(grid, rowIndex, cell, "start")) {
        previousNeighbour = ROW_END_MARK;
      }
      const blocks = resolveEffectiveParagraphSpacingTree(cell.blocks, {
        previous: previousNeighbour,
        next:
          index === row.cells.length - 1 &&
          isRowEdgeCell(grid, rowIndex, cell, "end")
            ? ROW_END_MARK
            : nextCell?.blocks.at(0),
      });
      if (blocks === cell.blocks) {
        return cell;
      }
      rowChanged = true;
      return { ...cell, blocks };
    });
    if (!rowChanged) {
      return row;
    }
    changed = true;
    return { ...row, cells };
  });
  if (!changed) return block;
  const resolved = { ...block, rows };
  if (bodyLead === undefined && !inCell) {
    // Derived from the table alone, so it measures as the table does.
    noteTableOrigin(resolved, block);
  }
  return resolved;
};

const resolveTextBoxSpacing = (block: TextBoxBlock): TextBoxBlock => {
  const content = resolveTextBoxContentSpacing(block.content);
  if (content === block.content) {
    return block;
  }
  return { ...block, content };
};
