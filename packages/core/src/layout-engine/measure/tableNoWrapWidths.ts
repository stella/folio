import { readTableWidthKind } from "../../types/tableWidthKind";
import {
  resolveTableCellPadding,
  resolveTableWidthPx,
  type TableBlock,
  type TableCell,
  tableColumnsArePinned,
} from "../types";
import {
  getSourceCellColumn,
  getTableCellSpacingInsetsX,
  type TableCellGrid,
} from "./tableCellGrid";

const isAutoWidthNoWrapCell = (cell: TableCell): boolean =>
  cell.noWrap === true &&
  readTableWidthKind(cell.preferredWidth?.type) === "automatic";

// A fixed authored cell width takes precedence over noWrap.
export const tableCellKeepsNoWrap = (
  table: TableBlock,
  cell: TableCell,
): boolean =>
  cell.noWrap === true &&
  table.layout !== "fixed" &&
  readTableWidthKind(cell.preferredWidth?.type) !== "twips" &&
  (isAutoWidthNoWrapCell(cell) || !tableColumnsArePinned(table));

type CellWidthConstraint = {
  start: number;
  end: number;
  minimum: number;
  preferred: number;
  insets: number;
};

export type MeasureCellContentWidthOptions = {
  cell: TableCell;
  currentContentWidth: number;
  mode: "unwrapped" | "minimum-content";
};

type ExpandAutoFitColumnsOptions = {
  table: TableBlock;
  grid: TableCellGrid;
  columnWidths: number[];
  availableWidth: number;
  measureContentWidth: (options: MeasureCellContentWidthOptions) => number;
};

const widthOfRange = (columnWidths: number[], start: number, end: number) =>
  columnWidths.slice(start, end).reduce((total, width) => total + width, 0);

const isParagraphOnlyCell = (cell: TableCell): boolean =>
  cell.blocks.every((block) => block.kind === "paragraph");

type DistributeIntrinsicAutoFitOptions = {
  partition: readonly CellWidthConstraint[];
  columnWidths: readonly number[];
  availableWidth: number;
};

const distributeIntrinsicAutoFit = ({
  partition,
  columnWidths,
  availableWidth,
}: DistributeIntrinsicAutoFitOptions): number[] | undefined => {
  if (partition.length === 0) {
    return undefined;
  }

  let totalMin = 0;
  let totalPreferred = 0;
  for (const interval of partition) {
    totalMin += interval.minimum;
    totalPreferred += interval.preferred;
  }

  if (totalPreferred <= availableWidth || totalMin >= availableWidth) {
    return undefined;
  }

  const fraction = (availableWidth - totalMin) / (totalPreferred - totalMin);
  const distributed = Array.from({ length: columnWidths.length }, () => 0);

  for (const { start, end, minimum, preferred } of partition) {
    const targetWidth = minimum + (preferred - minimum) * fraction;
    const group = columnWidths.slice(start, end);
    const groupWidth = group.reduce((sum, width) => sum + width, 0);
    for (const [offset, width] of group.entries()) {
      distributed[start + offset] = targetWidth * (width / groupWidth);
    }
  }

  return distributed;
};

type FitOverfullTextOptions = Pick<
  ExpandAutoFitColumnsOptions,
  "availableWidth" | "table"
> & {
  constraints: ReadonlyMap<number, CellWidthConstraint>;
};

// A word is a soft minimum for a wrapping text column. Only the text can
// give way when those minima exceed the frame: keep padding and spacing
// intact, then let paragraph measurement break words at the fitted edges.
const fitOverfullText = ({
  constraints,
  availableWidth,
  table,
}: FitOverfullTextOptions): number[] | undefined => {
  let totalInsets = 0;
  let totalMinimum = 0;
  for (const { minimum, insets, start, end } of constraints.values()) {
    if (end !== start + 1) return undefined;
    totalMinimum += minimum;
    totalInsets += insets;
  }
  if (totalMinimum <= availableWidth || totalInsets >= availableWidth) {
    return undefined;
  }

  // Check for objects that cannot wrap only after detecting overflow.
  for (const row of table.rows) {
    if (row.hidden) continue;
    for (const cell of row.cells) {
      if (cell.noWrap || cell.fitText) return undefined;
      for (const block of cell.blocks) {
        if (
          block.kind !== "paragraph" ||
          block.runs.some(
            (run) => run.kind !== "text" && run.kind !== "lineBreak",
          )
        ) {
          return undefined;
        }
      }
    }
  }

  const scale = (availableWidth - totalInsets) / (totalMinimum - totalInsets);
  const widths: number[] = [];
  for (const { start, minimum, insets } of constraints.values()) {
    const width = insets + (minimum - insets) * scale;
    if (width < 1) return undefined;
    widths[start] = width;
  }
  return widths;
};

export const expandAutoFitColumns = ({
  table,
  grid,
  columnWidths,
  availableWidth,
  measureContentWidth,
}: ExpandAutoFitColumnsOptions): {
  widths: number[];
  mode: "grid" | "intrinsic";
} => {
  if (table.layout === "fixed" || columnWidths.length === 0) {
    return { widths: columnWidths, mode: "grid" };
  }

  const columnCount = columnWidths.length;
  const prefixWidths = [0];
  for (const width of columnWidths) {
    prefixWidths.push((prefixWidths.at(-1) ?? 0) + width);
  }

  // Constraints are over logical column intervals, including spans and row
  // omissions. Keep one bound per interval even when many rows share it.
  const constraints = new Map<number, CellWidthConstraint>();
  const pinnedColumns = new Set<number>();
  let requiresGrowth = false;
  const widthKind = readTableWidthKind(table.widthType);
  const remainingWidth = availableWidth - (prefixWidths.at(-1) ?? 0);
  // A uniform imported grid can describe the table extent without
  // prescribing the partition. Exclude grids seeded from the frame.
  const fullWidthGrid =
    ((widthKind === "percentage" &&
      resolveTableWidthPx(table.width, table.widthType, 1) === 1) ||
      (widthKind === "automatic" &&
        table.columnWidths?.length === columnCount)) &&
    Math.abs(remainingWidth) <= 1 &&
    columnCount > 1 &&
    columnWidths.every((width) => width === columnWidths[0]);
  let canUseIntrinsicAutoFit =
    (fullWidthGrid || (widthKind === "automatic" && remainingWidth > 1)) &&
    columnWidths.every((width) => width > 0);
  let partition: CellWidthConstraint[] | undefined;

  for (const row of table.rows) {
    if (row.hidden) continue;
    const rowPartition: CellWidthConstraint[] | undefined =
      canUseIntrinsicAutoFit && partition === undefined ? [] : undefined;
    let expectedStart = 0;
    let partitionIndex = 0;

    for (const cell of row.cells) {
      const start = getSourceCellColumn(grid, cell);
      if (start === undefined || start >= columnCount) {
        canUseIntrinsicAutoFit = false;
        continue;
      }
      const span = Math.max(1, Math.trunc(cell.colSpan ?? 1));
      const end = Math.min(start + span, columnCount);
      const currentWidth =
        (prefixWidths[end] ?? 0) - (prefixWidths[start] ?? 0);
      const { start: spacingStart, end: spacingEnd } =
        getTableCellSpacingInsetsX(table.cellSpacing, start, span, columnCount);
      const cellSpacing = spacingStart + spacingEnd;
      const { left, right } = resolveTableCellPadding(cell);
      const insets = cellSpacing + left + right;
      const autoNoWrap = isAutoWidthNoWrapCell(cell);
      const statedWidth = cell.preferredWidth;
      const isAutoCell =
        readTableWidthKind(statedWidth?.type) === "automatic" ||
        (fullWidthGrid && statedWidth === undefined && !cell.noWrap);

      if (canUseIntrinsicAutoFit) {
        const expected = partition?.[partitionIndex];
        const coversNextSlot =
          start + span <= columnCount &&
          (rowPartition !== undefined
            ? start === expectedStart
            : expected !== undefined &&
              expected.start === start &&
              expected.end === end);
        if (
          !coversNextSlot ||
          !isAutoCell ||
          cell.fitText ||
          !isParagraphOnlyCell(cell)
        ) {
          canUseIntrinsicAutoFit = false;
        }
      }

      const pinnedWidth =
        cell.noWrap &&
        statedWidth &&
        readTableWidthKind(statedWidth.type) === "twips"
          ? resolveTableWidthPx(statedWidth.value, statedWidth.type, 0)
          : undefined;
      if (pinnedWidth !== undefined && end === start + 1) {
        pinnedColumns.add(start);
      }
      let minimum;
      let preferred = 0;
      if (pinnedWidth === undefined) {
        const currentContentWidth = Math.max(1, currentWidth - insets);
        const contentWidth =
          measureContentWidth({
            cell,
            currentContentWidth,
            mode: cell.noWrap ? "unwrapped" : "minimum-content",
          }) + insets;
        // An explicit auto cell width lets noWrap grow its grid interval.
        minimum =
          cell.noWrap && !autoNoWrap
            ? Math.min(currentWidth, contentWidth)
            : contentWidth;
        requiresGrowth ||= minimum > currentWidth;
        if (canUseIntrinsicAutoFit) {
          const unwrappedWidth = cell.noWrap
            ? contentWidth
            : measureContentWidth({
                cell,
                currentContentWidth,
                mode: "unwrapped",
              }) + insets;
          preferred = Math.max(unwrappedWidth, minimum);
        }
      } else {
        minimum = pinnedWidth + cellSpacing;
      }
      const key = start * columnCount + end - 1;
      const constraint = constraints.get(key) ?? {
        start,
        end,
        minimum: 0,
        preferred: 0,
        insets: 0,
      };
      constraint.insets = Math.max(constraint.insets, insets);
      constraint.minimum = Math.max(constraint.minimum, minimum);
      if (canUseIntrinsicAutoFit) {
        constraint.preferred = Math.max(constraint.preferred, preferred);
        if (rowPartition !== undefined) {
          rowPartition.push(constraint);
          expectedStart = end;
        } else {
          partitionIndex++;
        }
      }
      constraints.set(key, constraint);
    }

    if (canUseIntrinsicAutoFit) {
      if (rowPartition !== undefined) {
        if (expectedStart !== columnCount) {
          canUseIntrinsicAutoFit = false;
        } else {
          partition = rowPartition;
        }
      } else if (partitionIndex !== partition?.length) {
        canUseIntrinsicAutoFit = false;
      }
    }
  }

  if (canUseIntrinsicAutoFit && partition !== undefined) {
    const distributed = distributeIntrinsicAutoFit({
      partition,
      columnWidths,
      availableWidth,
    });
    if (distributed !== undefined) {
      return { widths: distributed, mode: "intrinsic" };
    }
  }

  if (
    widthKind === "automatic" &&
    constraints.size === columnCount &&
    (requiresGrowth || remainingWidth < 0)
  ) {
    const widths = fitOverfullText({ constraints, availableWidth, table });
    if (widths) return { widths, mode: "intrinsic" };
  }

  if (!requiresGrowth) {
    return { widths: columnWidths, mode: "grid" };
  }
  const bounds = Array.from(constraints.values());
  const expanded = [...columnWidths];
  let addedWidth = 0;
  for (const { start, end, minimum } of bounds) {
    const extra = minimum - widthOfRange(expanded, start, end);
    if (extra <= 0) continue;
    const columns: number[] = [];
    for (let index = start; index < end; index++) {
      if (!pinnedColumns.has(index)) columns.push(index);
    }
    if (columns.length === 0) {
      for (let index = start; index < end; index++) columns.push(index);
    }
    const share = extra / columns.length;
    for (const index of columns) {
      expanded[index] = (expanded[index] ?? 0) + share;
    }
    addedWidth += extra;
  }

  // Reclaim unused room in the original grid before growing the table.
  // Track remaining slack on each interval as columns give room back.
  const intervals = bounds.map(({ start, end, minimum }) => ({
    start,
    end,
    slack: widthOfRange(expanded, start, end) - minimum,
  }));
  for (let index = 0; index < expanded.length && addedWidth > 0; index++) {
    const width = expanded[index] ?? 0;
    let reclaimed = Math.min(addedWidth, width - 1);
    const affected = intervals.filter(
      ({ start, end }) => start <= index && index < end,
    );
    for (const interval of affected) {
      reclaimed = Math.min(reclaimed, interval.slack);
    }
    if (reclaimed <= 0) continue;
    expanded[index] = width - reclaimed;
    addedWidth -= reclaimed;
    for (const interval of affected) {
      interval.slack -= reclaimed;
    }
  }
  return { widths: expanded, mode: "grid" };
};
