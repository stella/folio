/**
 * useTableResize — Vue port of React PagedEditor.tsx's table-resize logic
 * (column / row / right-edge handles).
 *
 * Ports the mouseDown branch, the mouseMove delta tracking, and the mouseUp
 * commit, which runs the shared resize command through `runCommand` in the
 * view the resize started in. Same constants (300 twips column
 * min, 200 twips row min) and the same pixel conversion at the current zoom.
 *
 * Returns:
 *   - tryStartResize(e, view): returns true if the click started a
 *     resize (caller should bail early), false otherwise.
 *   - install(): wires global mousemove/mouseup listeners. Caller
 *     should invoke the returned cleanup on unmount.
 */
import type { Command } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import type { Ref } from "vue";

import {
  clampRowResizeDelta,
  columnResizeCommand,
  MIN_CELL_WIDTH_TWIPS,
  MIN_ROW_HEIGHT_TWIPS,
  readColumnWidthAt,
  readColumnWidths,
  readRowHeight,
  rightEdgeResizeCommand,
  rowResizeCommand,
  screenPixelsToTwips,
  tableDragStep,
} from "@stll/folio-core/prosemirror/tableResize";
import { readPaintedTableStart } from "@stll/folio-core/utils/paintedPositions";
import { twipsToPixels } from "@stll/folio-core/utils/units";

type ColumnResizeState = {
  active: boolean;
  startX: number;
  handle: HTMLElement | null;
  columnIndex: number;
  tablePmStart: number;
  origWidths: { left: number; right: number };
};

type RowResizeState = {
  active: boolean;
  startY: number;
  handle: HTMLElement | null;
  rowIndex: number;
  isEdge: boolean;
  tablePmStart: number;
  origHeight: number;
  minimumHeight: number;
};

type RightEdgeResizeState = {
  active: boolean;
  startX: number;
  handle: HTMLElement | null;
  columnIndex: number;
  tablePmStart: number;
  origWidth: number;
};

export type UseTableResizeReturn = {
  tryStartResize: (e: MouseEvent, view: EditorView) => boolean;
  install: () => () => void;
  isResizing: () => boolean;
};

export type UseTableResizeOptions = {
  /** The scale the pages are painted at: 1 is 100%. */
  zoom: Readonly<Ref<number>>;
  /** Run a resize command in the view the resize started in. */
  runCommand: (view: EditorView, command: Command) => void;
};

export function useTableResize({
  zoom,
  runCommand,
}: UseTableResizeOptions): UseTableResizeReturn {
  const col: ColumnResizeState = {
    active: false,
    startX: 0,
    handle: null,
    columnIndex: 0,
    tablePmStart: 0,
    origWidths: { left: 0, right: 0 },
  };
  const row: RowResizeState = {
    active: false,
    startY: 0,
    handle: null,
    rowIndex: 0,
    isEdge: false,
    tablePmStart: 0,
    origHeight: 0,
    minimumHeight: MIN_ROW_HEIGHT_TWIPS,
  };
  const edge: RightEdgeResizeState = {
    active: false,
    startX: 0,
    handle: null,
    columnIndex: 0,
    tablePmStart: 0,
    origWidth: 0,
  };

  let viewRef: EditorView | null = null;

  function isResizing(): boolean {
    return col.active || row.active || edge.active;
  }

  function tryStartResize(e: MouseEvent, view: EditorView): boolean {
    const target = e.target;
    if (!(target instanceof HTMLElement)) return false;

    if (target.classList.contains("layout-table-resize-handle")) {
      e.preventDefault();
      e.stopPropagation();
      viewRef = view;
      col.active = true;
      col.startX = e.clientX;
      col.handle = target;
      target.classList.add("dragging");
      col.columnIndex = parseInt(target.dataset["columnIndex"] ?? "0", 10);
      col.tablePmStart = readPaintedTableStart(target) ?? 0;
      seedColumnWidths(view, col);
      return true;
    }

    if (
      target.classList.contains("layout-table-row-resize-handle") ||
      target.classList.contains("layout-table-edge-handle-bottom")
    ) {
      e.preventDefault();
      e.stopPropagation();
      viewRef = view;
      row.active = true;
      row.startY = e.clientY;
      row.handle = target;
      row.isEdge = target.dataset["isEdge"] === "bottom";
      target.classList.add("dragging");
      row.rowIndex = parseInt(target.dataset["rowIndex"] ?? "0", 10);
      row.tablePmStart = readPaintedTableStart(target) ?? 0;
      seedRowHeight({ view, row, target, zoom: zoom.value });
      return true;
    }

    if (target.classList.contains("layout-table-edge-handle-right")) {
      e.preventDefault();
      e.stopPropagation();
      viewRef = view;
      edge.active = true;
      edge.startX = e.clientX;
      edge.handle = target;
      target.classList.add("dragging");
      edge.columnIndex = parseInt(target.dataset["columnIndex"] ?? "0", 10);
      edge.tablePmStart = readPaintedTableStart(target) ?? 0;
      seedRightEdgeWidth(view, edge);
      return true;
    }

    return false;
  }

  function handleMove(e: MouseEvent) {
    if (col.active && col.handle) {
      e.preventDefault();
      const { twips, offset, nextAnchor } = tableDragStep({
        anchor: col.startX,
        pointer: e.clientX,
        zoom: zoom.value,
      });
      const origLeft = parseFloat(col.handle.style.left);
      col.handle.style.left = `${origLeft + offset}px`;
      col.startX = nextAnchor;
      const newLeft = col.origWidths.left + twips;
      const newRight = col.origWidths.right - twips;
      if (newLeft >= MIN_CELL_WIDTH_TWIPS && newRight >= MIN_CELL_WIDTH_TWIPS) {
        col.origWidths = { left: newLeft, right: newRight };
      }
      return;
    }

    if (row.active && row.handle) {
      e.preventDefault();
      const { twips, nextAnchor } = tableDragStep({
        anchor: row.startY,
        pointer: e.clientY,
        zoom: zoom.value,
      });
      const origTop = parseFloat(row.handle.style.top);
      row.startY = nextAnchor;
      const clampedDelta = clampRowResizeDelta({
        currentHeight: row.origHeight,
        delta: twips,
        minimumHeight: row.minimumHeight,
      });
      row.handle.style.top = `${origTop + twipsToPixels(clampedDelta)}px`;
      row.origHeight += clampedDelta;
      return;
    }

    if (edge.active && edge.handle) {
      e.preventDefault();
      const { twips, offset, nextAnchor } = tableDragStep({
        anchor: edge.startX,
        pointer: e.clientX,
        zoom: zoom.value,
      });
      const origLeft = parseFloat(edge.handle.style.left);
      edge.handle.style.left = `${origLeft + offset}px`;
      edge.startX = nextAnchor;
      const newWidth = edge.origWidth + twips;
      if (newWidth >= MIN_CELL_WIDTH_TWIPS) {
        edge.origWidth = newWidth;
      }
    }
  }

  function handleUp(_e: MouseEvent) {
    if (col.active) {
      col.active = false;
      col.handle?.classList.remove("dragging");
      if (viewRef)
        runCommand(
          viewRef,
          columnResizeCommand({
            pmStart: col.tablePmStart,
            colIdx: col.columnIndex,
            newLeft: col.origWidths.left,
            newRight: col.origWidths.right,
          }),
        );
      col.handle = null;
      return;
    }
    if (row.active) {
      row.active = false;
      row.handle?.classList.remove("dragging");
      if (viewRef)
        runCommand(
          viewRef,
          rowResizeCommand({
            pmStart: row.tablePmStart,
            rowIdx: row.rowIndex,
            newHeight: row.origHeight,
          }),
        );
      row.handle = null;
      return;
    }
    if (edge.active) {
      edge.active = false;
      edge.handle?.classList.remove("dragging");
      if (viewRef)
        runCommand(
          viewRef,
          rightEdgeResizeCommand({
            pmStart: edge.tablePmStart,
            colIdx: edge.columnIndex,
            newWidth: edge.origWidth,
          }),
        );
      edge.handle = null;
    }
  }

  function install(): () => void {
    document.addEventListener("mousemove", handleMove);
    document.addEventListener("mouseup", handleUp);
    return () => {
      document.removeEventListener("mousemove", handleMove);
      document.removeEventListener("mouseup", handleUp);
    };
  }

  return { tryStartResize, install, isResizing };
}

// ─── FSM-state ⇆ core adapters ─────────────────────────────────────────────
// The pure PM readers/commits live in core (shared with React). These thin
// wrappers translate between Vue's FSM-state objects and core's explicit
// param shape, and own the DOM row-height estimate when the row has no
// stored height (matching React's FSM).

function seedColumnWidths(view: EditorView, col: ColumnResizeState) {
  const w = readColumnWidths(view, col.tablePmStart, col.columnIndex);
  if (w) col.origWidths = w;
}

type SeedRowHeightOptions = {
  view: EditorView;
  row: RowResizeState;
  target: HTMLElement;
  zoom: number;
};

function seedRowHeight({ view, row, target, zoom }: SeedRowHeightOptions) {
  const stored = readRowHeight(view, row.tablePmStart, row.rowIndex);
  if (stored != null) {
    row.origHeight = stored;
  } else {
    // Estimate from rendered height when the row has no explicit height.
    const tableEl = target.closest(".layout-table");
    const rowEl = tableEl?.querySelector(`[data-row-index="${row.rowIndex}"]`);
    const renderedHeight = rowEl
      ? rowEl.getBoundingClientRect().height
      : 30 * zoom;
    row.origHeight = screenPixelsToTwips(renderedHeight, zoom);
  }
  row.minimumHeight = Math.min(MIN_ROW_HEIGHT_TWIPS, row.origHeight);
}

function seedRightEdgeWidth(view: EditorView, edge: RightEdgeResizeState) {
  const w = readColumnWidthAt(view, edge.tablePmStart, edge.columnIndex);
  if (w != null) edge.origWidth = w;
}
