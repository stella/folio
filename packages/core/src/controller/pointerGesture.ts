/**
 * The one pointer gesture running on the pages: a text or cell drag, or a
 * column, row or right-edge resize of a table. At most one runs at a time, and
 * it holds only its own data. The adapters translate DOM events, find the
 * surface under the pointer and apply what a step returns.
 */
import type { Node as PMNode } from "prosemirror-model";
import type { Command } from "prosemirror-state";

import type { TABLE_CLASS_NAMES } from "../layout-painter/renderTable";
import { columnDragStep } from "../paged-layout/tableColumnResize";
import {
  beginCellDrag,
  type CellDrag,
  type CellDragStart,
  continueCellDrag,
} from "../prosemirror/cellDragSelection";
import {
  columnResizeCommand,
  extentDragStep,
  findTableAt,
  followTable,
  type FoundTable,
  MIN_CELL_WIDTH_TWIPS,
  MIN_ROW_HEIGHT_TWIPS,
  readColumnWidthAt,
  readColumnWidths,
  readRowHeight,
  rightEdgeResizeCommand,
  rowResizeCommand,
  screenPixelsToTwips,
} from "../prosemirror/tableResize";
import { readPaintedTableStart } from "../utils/paintedPositions";
import { paintedPageScale } from "../utils/paintedScale";

/** The story a gesture started in, whose view takes its result. */
export type GestureSurface =
  | { type: "body" }
  | { type: "headerFooter"; kind: "header" | "footer"; rId: string };

export const BODY_SURFACE: Extract<GestureSurface, { type: "body" }> = {
  type: "body",
};

type TableResize = {
  surface: GestureSurface;
  handle: HTMLElement;
  /** The table as the press found it, or null when the handle has none. */
  table: FoundTable | null;
  /** The scale the handle's page was last seen painted at. */
  zoom: number;
  /** The document of the press. */
  doc: PMNode;
};

export type PointerGesture =
  | { type: "idle" }
  | { type: "textDrag"; surface: GestureSurface; cell: CellDrag | null }
  | { type: "cellDrag"; surface: GestureSurface; cell: CellDrag }
  | (TableResize & {
      type: "columnResize";
      startX: number;
      colIdx: number;
      /** The table's columns run right to left. */
      bidi: boolean;
      /** Null in a table without a grid, which has no widths to change. */
      widths: { left: number; right: number } | null;
    })
  | (TableResize & {
      type: "rowResize";
      startY: number;
      rowIdx: number;
      height: number;
      minimumHeight: number;
    })
  | (TableResize & {
      type: "rightEdgeResize";
      startX: number;
      colIdx: number;
      width: number | null;
    });

type TableResizeGesture = Extract<PointerGesture, TableResize>;

const IDLE = { type: "idle" } as const satisfies PointerGesture;

const DRAGGING_CLASS = "dragging";
/** The primary button in `MouseEvent.buttons`. */
const PRIMARY_BUTTON = 1;
const holdsPrimary = (buttons: number): boolean =>
  (buttons & PRIMARY_BUTTON) !== 0;
/** The height a row without one is taken to have when it is not painted. */
const UNPAINTED_ROW_HEIGHT_PX = 30;

/** The painter's handles, by the resize each starts. */
const RESIZE_HANDLES = {
  "layout-table-resize-handle": "columnResize",
  "layout-table-row-resize-handle": "rowResize",
  "layout-table-edge-handle-bottom": "rowResize",
  "layout-table-edge-handle-right": "rightEdgeResize",
} as const satisfies Record<
  (typeof TABLE_CLASS_NAMES)[
    | "resizeHandle"
    | "rowResizeHandle"
    | "tableEdgeHandleBottom"
    | "tableEdgeHandleRight"],
  PointerGesture["type"]
>;

const resizeOfHandle = (target: HTMLElement) => {
  for (const [className, resize] of Object.entries(RESIZE_HANDLES))
    if (target.classList.contains(className)) return resize;
  return null;
};

export const isTableResizeHandle = (target: HTMLElement): boolean =>
  resizeOfHandle(target) !== null;

const indexOf = (handle: HTMLElement, key: "columnIndex" | "rowIndex") =>
  Number.parseInt(handle.dataset[key] ?? "0", 10);

/**
 * The scale on screen now, which a zoom still animating has not reached. A
 * repaint during a drag can take the handle's page away; the last scale then
 * stands.
 */
const paintedZoom = ({
  handle,
  zoom,
}: {
  handle: HTMLElement;
  zoom: number;
}): number => (handle.isConnected ? (paintedPageScale(handle) ?? zoom) : zoom);

const paintedRowHeight = (
  handle: HTMLElement,
  rowIdx: number,
  zoom: number,
): number => {
  const row = handle
    .closest(".layout-table")
    ?.querySelector(`[data-row-index="${String(rowIdx)}"]`);
  const painted = row?.getBoundingClientRect().height ?? 0;
  return screenPixelsToTwips(
    painted > 0 ? painted : UNPAINTED_ROW_HEIGHT_PX * zoom,
    zoom,
  );
};

const shiftHandle = (
  { style }: HTMLElement,
  side: "left" | "top",
  pixels: number,
): void => {
  style[side] = `${String(Number.parseFloat(style[side]) + pixels)}px`;
};

type PointerPoint = { clientX: number; clientY: number };

type BeginDragOptions = {
  surface: GestureSurface;
  /** Where the text selection starts; a shift-click keeps the earlier one. */
  anchor: number;
  /** Where the press landed, or null when it landed on no position. */
  press: { doc: PMNode; pmPos: number } | null;
  cells: CellDragStart;
  /** `MouseEvent.buttons` of the press. */
  buttons: number;
};

type DragToOptions = { doc: PMNode; pmPos: number; clientX: number };

/** What a drag step selects, in the document positions of its surface. */
export type DragSelection =
  | { type: "text"; anchor: number; head: number }
  | { type: "cells"; anchorCellPos: number; headCellPos: number };

type BeginResizeOptions = {
  handle: HTMLElement;
  point: PointerPoint;
  /** The host's zoom, for a page that has no box to read a scale from. */
  zoom: number;
  /** `MouseEvent.buttons` of the press. */
  buttons: number;
  surface: GestureSurface;
  /** The surface's document. */
  doc: PMNode;
};

/** The resize a gesture ends in, to run in the view of its surface. */
export type TableResizeCommit = { surface: GestureSurface; command: Command };

export type PointerGestureController = {
  readonly current: PointerGesture;
  /**
   * Where the last drag started. It outlives the drag, so a shift-click can
   * extend from it.
   */
  readonly textAnchor: number | null;
  clearTextAnchor: () => void;
  /** The surface a text or cell drag extends in, or null when none does. */
  dragSurface: () => GestureSurface | null;
  beginDrag: (options: BeginDragOptions) => void;
  dragTo: (options: DragToOptions) => DragSelection | null;
  /** Take a press on a resize handle; false when the target is none. */
  beginResize: (options: BeginResizeOptions) => boolean;
  /**
   * Whether a gesture still runs in a pointer move with the primary button up:
   * its release went to another window or an embedded page. The host then ends
   * it as it does on a release, and a resize commits. The user did let go, and
   * the resize is the one the last move showed; dropping it would undo what is
   * on the page. A scripted press that reports no held button never ends so.
   */
  missedRelease: (move: { buttons: number }) => boolean;
  /** Move the resize that runs; false when none does. */
  resizeTo: (point: PointerPoint) => boolean;
  /**
   * End the gesture, with the resize it commits. The document can change under
   * a resize: it follows its table to where `readDoc` now has it, and commits
   * nothing once that table changed or is gone.
   */
  end: (
    readDoc: (surface: GestureSurface) => PMNode | null | undefined,
  ) => TableResizeCommit | null;
};

export const createPointerGesture = (): PointerGestureController => {
  let gesture: PointerGesture = IDLE;
  let textAnchor: number | null = null;
  /** The press said its button was held, so a move can say it no longer is. */
  let heldAtPress = false;

  const replace = (next: PointerGesture): void => {
    if ("handle" in gesture) gesture.handle.classList.remove(DRAGGING_CLASS);
    gesture = next;
    if ("handle" in gesture) gesture.handle.classList.add(DRAGGING_CLASS);
  };

  const resizeAt = ({
    handle,
    point,
    zoom,
    surface,
    doc,
  }: BeginResizeOptions): PointerGesture | null => {
    const resize = resizeOfHandle(handle);
    if (resize === null) return null;
    const pmStart = readPaintedTableStart(handle) ?? 0;
    const table = {
      surface,
      handle,
      table: findTableAt(doc, pmStart),
      doc,
      zoom: paintedZoom({ handle, zoom }),
    };
    switch (resize) {
      case "columnResize": {
        const colIdx = indexOf(handle, "columnIndex");
        return {
          ...table,
          type: resize,
          startX: point.clientX,
          colIdx,
          bidi: handle.dataset["bidi"] === "true",
          widths: readColumnWidths(doc, pmStart, colIdx),
        };
      }
      case "rowResize": {
        const rowIdx = indexOf(handle, "rowIndex");
        const height =
          readRowHeight(doc, pmStart, rowIdx) ??
          paintedRowHeight(handle, rowIdx, table.zoom);
        return {
          ...table,
          type: resize,
          startY: point.clientY,
          rowIdx,
          height,
          minimumHeight: Math.min(MIN_ROW_HEIGHT_TWIPS, height),
        };
      }
      case "rightEdgeResize": {
        const colIdx = indexOf(handle, "columnIndex");
        return {
          ...table,
          type: resize,
          startX: point.clientX,
          colIdx,
          width: readColumnWidthAt(doc, pmStart, colIdx),
        };
      }
      default:
        return resize satisfies never;
    }
  };

  const commandOf = (ended: TableResizeGesture, pmStart: number) => {
    switch (ended.type) {
      case "columnResize": {
        const { colIdx, widths } = ended;
        if (widths === null) return null;
        return columnResizeCommand({
          pmStart,
          colIdx,
          newLeft: widths.left,
          newRight: widths.right,
        });
      }
      case "rowResize": {
        const { rowIdx, height } = ended;
        return rowResizeCommand({ pmStart, rowIdx, newHeight: height });
      }
      case "rightEdgeResize": {
        const { colIdx, width } = ended;
        if (width === null) return null;
        return rightEdgeResizeCommand({ pmStart, colIdx, newWidth: width });
      }
      default:
        return ended satisfies never;
    }
  };

  return {
    get current() {
      return gesture;
    },
    get textAnchor() {
      return textAnchor;
    },
    clearTextAnchor: () => {
      textAnchor = null;
    },
    dragSurface: () =>
      textAnchor !== null &&
      (gesture.type === "textDrag" || gesture.type === "cellDrag")
        ? gesture.surface
        : null,
    beginDrag: ({ surface, anchor, press, cells, buttons }) => {
      heldAtPress = holdsPrimary(buttons);
      textAnchor = anchor;
      replace({
        type: "textDrag",
        surface,
        cell: press === null ? null : beginCellDrag({ ...press, start: cells }),
      });
    },
    dragTo: ({ doc, pmPos, clientX }) => {
      if (
        textAnchor === null ||
        (gesture.type !== "textDrag" && gesture.type !== "cellDrag")
      )
        return null;
      const text = { type: "text", anchor: textAnchor, head: pmPos } as const;
      if (gesture.cell === null) return text;
      const { surface } = gesture;
      const { drag, headCellPos } = continueCellDrag(gesture.cell, {
        doc,
        pmPos,
        clientX,
        selecting: gesture.type === "cellDrag" ? "cells" : "text",
      });
      if (headCellPos === null) {
        // A cell drag that leaves the table selects text until it is back.
        gesture = { type: gesture.type, surface, cell: drag };
        return text;
      }
      gesture = { type: "cellDrag", surface, cell: drag };
      return {
        type: "cells",
        anchorCellPos: drag.anchorCellPos,
        headCellPos,
      };
    },
    beginResize: (options) => {
      const resize = resizeAt(options);
      if (resize === null) return false;
      heldAtPress = holdsPrimary(options.buttons);
      replace(resize);
      return true;
    },
    missedRelease: ({ buttons }) =>
      gesture.type !== "idle" && heldAtPress && !holdsPrimary(buttons),
    resizeTo: ({ clientX, clientY }) => {
      switch (gesture.type) {
        case "idle":
        case "textDrag":
        case "cellDrag":
          return false;
        case "columnResize": {
          // A table without a grid has no border to move.
          if (gesture.widths === null) return true;
          const zoom = paintedZoom(gesture);
          const { widths, offset, nextAnchor } = columnDragStep({
            anchor: gesture.startX,
            pointer: clientX,
            zoom,
            widths: gesture.widths,
            bidi: gesture.bidi,
          });
          shiftHandle(gesture.handle, "left", offset);
          gesture = { ...gesture, zoom, startX: nextAnchor, widths };
          return true;
        }
        case "rowResize": {
          const zoom = paintedZoom(gesture);
          const { extent, offset, nextAnchor } = extentDragStep({
            anchor: gesture.startY,
            pointer: clientY,
            zoom,
            extent: gesture.height,
            minimum: gesture.minimumHeight,
          });
          shiftHandle(gesture.handle, "top", offset);
          gesture = { ...gesture, zoom, startY: nextAnchor, height: extent };
          return true;
        }
        case "rightEdgeResize": {
          if (gesture.width === null) return true;
          const zoom = paintedZoom(gesture);
          const { extent, offset, nextAnchor } = extentDragStep({
            anchor: gesture.startX,
            pointer: clientX,
            zoom,
            extent: gesture.width,
            minimum: MIN_CELL_WIDTH_TWIPS,
          });
          shiftHandle(gesture.handle, "left", offset);
          gesture = { ...gesture, zoom, startX: nextAnchor, width: extent };
          return true;
        }
        default:
          return gesture satisfies never;
      }
    },
    end: (readDoc) => {
      const ended = gesture;
      replace(IDLE);
      if (!("table" in ended) || ended.table === null) return null;
      const { table, doc: from } = ended;
      const to = readDoc(ended.surface);
      const pmStart = to ? followTable({ table, from, to }) : null;
      if (pmStart === null) return null;
      const command = commandOf(ended, pmStart);
      return command === null ? null : { surface: ended.surface, command };
    },
  };
};
