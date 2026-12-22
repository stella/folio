/**
 * Table Extension — 4 node specs + plugins + commands
 *
 * Uses separate NodeExtension instances for each table node type,
 * plus an Extension for plugins and commands.
 */

import { panic } from "better-result";
import type { Node as PMNode, NodeSpec, Schema } from "prosemirror-model";
import { Plugin, Selection, TextSelection } from "prosemirror-state";
import type { Command, EditorState, Transaction } from "prosemirror-state";
import {
  CellSelection,
  mergeCells as pmMergeCells,
  selectedRect,
  splitCell as pmSplitCell,
  TableMap,
  tableNodeTypes,
} from "prosemirror-tables";

import {
  statesNoBorder,
  tableFormattingForNewRecord,
} from "@stll/docx-core/model";

import {
  applyTableColumnDeletion,
  applyTableColumnInsertion,
  applyTableRowDeletion,
} from "../../../ai-edits/table-row-column-mutations";
import type { TableStructureRevision } from "../../../ai-edits/table-template";
import { decodeTableCellParagraphSourcePayload } from "../../../docx/paragraphPropertySource";
import { setTableLookFlags } from "../../../docx/tableLook";
import type {
  BorderSpec,
  BorderStyleValue,
  ColorValue,
} from "../../../types/colors";
import {
  TABLE_JUSTIFICATION_VALUES,
  TABLE_WIDTH_TYPE_VALUES,
  TEXT_DIRECTION_VALUES,
} from "../../../types/documentEnumValues";
import type { DeepReadonly, OwnRecord } from "../../../types/documentModel";
import type {
  TableBorders,
  TableWidthType,
  TextDirection,
} from "../../../types/formatting";
import { cssBorderStyle } from "../../../utils/borderCss";
import { isValidHexColor, resolveColor } from "../../../utils/colorResolver";
import { itemBefore } from "../../../utils/listItems";
import { resolveTablePlacementAlignment } from "../../../utils/tablePlacement";
import { textFlowCss } from "../../../utils/textDirectionFlow";
import {
  expectTableAttrs,
  expectTableCellAttrs,
  expectTableRowAttrs,
  mergeTableAttrs,
  mergeTableCellAttrs,
  mergeTableRowAttrs,
} from "../../attrs";
import {
  withCanonicalCellMerge,
  withCanonicalCellSplit,
  withCanonicalColumnDeletion,
  withCanonicalColumnInsertion,
  withCanonicalRowDeletion,
  withCanonicalRowInsertion,
  withCanonicalSelectionCommand,
  withCanonicalTableAttributeCommand,
  withCanonicalTableDeletion,
  withCanonicalTableInsertion,
} from "../../canonicalTableCommands";
import { getDocumentStyleResolver } from "../../plugins/documentStyleState";
import type { TableAttrs, TableCellAttrs } from "../../schema/nodes";
import {
  isSuggestionModeActive,
  makeMarkAttrs,
  makeRevisionInfo,
  suggestionModeKey,
} from "../../suggestionCommands";
import {
  pastedSliceWithNewTableCells,
  pasteTableCells,
} from "../../tableCellPaste";
import {
  insertTableColumn,
  removeTableColumns,
  removeTableRow,
} from "../../tableGridMutation";
import { createExtension, createNodeExtension } from "../create";
import type {
  AnyExtension,
  Extension,
  ExtensionContext,
  ExtensionRuntime,
  NodeExtension,
  TableBorderCommandSpec,
  TableCellBorderCommandSpec,
  TableCellMarginsCommand,
  TablePropertiesCommand,
  TableStyleCommand,
} from "../types";

/** A cell's borders as a command builds them: its own record of shared border specs. */
type TableCellBorders = OwnRecord<NonNullable<TableCellAttrs["borders"]>>;
type TableCellBorderSide = "top" | "bottom" | "left" | "right";
type OmittedGridSlot = NonNullable<TableCellAttrs["_omittedGridSlot"]>;

const isOmittedGridSlot = (value: unknown): value is OmittedGridSlot =>
  value === "before" || value === "after";

const isEmptyOmittedGridSlotNode = (node: PMNode): boolean => {
  if (node.childCount !== 1) {
    return false;
  }
  const paragraph = node.child(0);
  return paragraph.type.name === "paragraph" && paragraph.content.size === 0;
};

const hasOmittedGridSlots = (table: PMNode): boolean => {
  let found = false;
  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
  table.forEach((row) => {
    if (row.type.name !== "tableRow") {
      return;
    }
    // Inspect only direct row cells; nested tables must not affect commands
    // operating on this table.
    // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
    row.forEach((cell) => {
      if (
        (cell.type.name === "tableCell" || cell.type.name === "tableHeader") &&
        isOmittedGridSlot(expectTableCellAttrs(cell)._omittedGridSlot)
      ) {
        found = true;
      }
    });
  });
  return found;
};

/**
 * With Track Changes on, a revision for a structural table edit touching `count`
 * cells or rows. Each takes the next id of a run reserved here, as the document
 * operations do.
 */
const trackedTableRevision = (
  state: EditorState,
  count: number,
): TableStructureRevision | null => {
  const mode = suggestionModeKey.getState(state);
  if (!mode?.active) return null;
  const revision = makeMarkAttrs(mode);
  for (let reserved = 1; reserved < count; reserved += 1) mode.nextRevisionId();
  return revision;
};

/**
 * A merged cell cannot run through a position a row omits, nor is that position
 * a cell to split: the file has nothing there to hold either.
 */
const preserveOmittedGridSlots =
  (command: Command): Command =>
  (state, dispatch, view) => {
    const { table } = getTableContext(state);
    if (table && hasOmittedGridSlots(table)) {
      const rect = selectedRect(state);
      const touched = rect.map.cellsInRect(rect);
      if (
        touched.some((position) =>
          isOmittedGridSlot(
            expectTableCellAttrs(rect.table.nodeAt(position) ?? table)
              ._omittedGridSlot,
          ),
        )
      ) {
        return false;
      }
    }
    return command(state, dispatch, view);
  };

const preserveSourceCellIdentity =
  (command: Command): Command =>
  (state, dispatch, view) => {
    if (!command(state, undefined, view)) {
      return false;
    }
    if (!dispatch) {
      return true;
    }

    const rect = selectedRect(state);
    const sourceRelativePosition = rect.map.map.at(
      rect.top * rect.map.width + rect.left,
    );
    if (sourceRelativePosition === undefined) {
      return panic("The selected table cell is absent from its table map");
    }
    const sourceCell = rect.table.nodeAt(sourceRelativePosition);
    if (!sourceCell) {
      return panic("The selected table cell is absent from its table map");
    }
    const source = expectTableCellAttrs(sourceCell);
    const payload = source._docxVMergeContinuationCells;
    const continuations =
      payload == null
        ? []
        : decodeTableCellParagraphSourcePayload(payload).cells;

    return command(
      state,
      (tr) => {
        const mappedTablePosition = tr.mapping.map(rect.tableStart - 1, -1);
        const table = tr.doc.nodeAt(mappedTablePosition);
        if (!table) {
          panic("The split-cell transaction lost its table");
        }
        const tableStart = mappedTablePosition + 1;
        const map = TableMap.get(table);
        const cleared = new Set<number>();

        for (let row = rect.top; row < rect.bottom; row++) {
          for (let column = rect.left; column < rect.right; column++) {
            const relativePosition = map.map.at(row * map.width + column);
            if (relativePosition === undefined) {
              panic("A split table cell is absent from its table map");
            }
            if (cleared.has(relativePosition)) continue;
            cleared.add(relativePosition);
            const cell = table.nodeAt(relativePosition);
            if (!cell) {
              panic("A split table cell is absent from its table map");
            }
            // The first cell in each row survives, including collapsed continuations.
            if (row === rect.top && column === rect.left) {
              if (payload != null)
                tr.setNodeAttribute(
                  tableStart + relativePosition,
                  "_docxVMergeContinuationCells",
                  null,
                );
              continue;
            }
            const prior =
              column === rect.left
                ? itemBefore(continuations, row - rect.top)
                : undefined;
            const formatting = tableFormattingForNewRecord(
              source._originalFormatting ?? {},
            );
            const kept = prior?.formatting?.preservedAttributes;
            tr.setNodeMarkup(tableStart + relativePosition, null, {
              ...cell.attrs,
              _docxCellId: null,
              _docxVMergeContinuationCells: null,
              _originalFormatting: kept
                ? { ...formatting, preservedAttributes: kept }
                : formatting,
              // Only the canonical split can allocate a fresh revision id.
              // A direct split must not reuse the source change on a new cell.
              tcPrChange: prior?.propertyChanges ?? null,
            });
          }
        }
        dispatch(tr);
      },
      view,
    );
  };

// ============================================================================
// CSS PASTE HELPERS — Extract formatting from inline styles (Google Docs, etc.)
// ============================================================================

const isOneOf = <T extends string>(
  value: string | null | undefined,
  values: readonly T[],
): value is T =>
  value !== null &&
  value !== undefined &&
  values.some((allowed) => allowed === value);

/** Map CSS border-style to OOXML border style. */
function cssBorderStyleToOoxml(cssStyle: string): BorderSpec["style"] {
  switch (cssStyle.toLowerCase()) {
    case "solid":
      return "single";
    case "double":
      return "double";
    case "dotted":
      return "dotted";
    case "dashed":
      return "dashed";
    case "groove":
      return "threeDEngrave";
    case "ridge":
      return "threeDEmboss";
    case "inset":
      return "inset";
    case "outset":
      return "outset";
    default:
      return "single";
  }
}

/** Convert CSS border width to OOXML eighths-of-a-point. 1pt = 8 eighths. */
function cssBorderWidthToEighths(cssWidth: string): number {
  if (!cssWidth) {
    return 8;
  }
  const trimmed = cssWidth.trim().toLowerCase();
  if (trimmed === "thin") {
    return 4;
  }
  if (trimmed === "medium") {
    return 8;
  }
  if (trimmed === "thick") {
    return 16;
  }
  const num = Number.parseFloat(trimmed);
  if (Number.isNaN(num)) {
    return 8;
  }
  if (trimmed.endsWith("pt")) {
    return Math.round(num * 8);
  }
  if (trimmed.endsWith("px")) {
    return Math.round(num * 6);
  }
  return Math.round(num * 6); // bare number = px
}

/** Parse CSS color (hex, rgb()) to ColorValue { rgb: 'RRGGBB' }. */
function parseCssColorToColorValue(cssColor: string): ColorValue | null {
  if (!cssColor || cssColor === "transparent" || cssColor === "inherit") {
    return null;
  }
  const hexMatch = /#(?<hex>[0-9a-fA-F]{6})/u.exec(cssColor);
  if (hexMatch) {
    // SAFETY: capture group exists when match succeeds
    return { rgb: (hexMatch.groups?.["hex"] ?? "").toUpperCase() };
  }
  const shortHex = /#(?<hex>[0-9a-fA-F]{3})$/u.exec(cssColor);
  if (shortHex) {
    // SAFETY: capture group exists when match succeeds
    const hex3 = shortHex.groups?.["hex"] ?? "";
    // SAFETY: regex guarantees exactly 3 hex chars
    const r = hex3[0] ?? "";
    const g = hex3[1] ?? "";
    const b = hex3[2] ?? "";
    return { rgb: (r + r + g + g + b + b).toUpperCase() };
  }
  const rgbMatch =
    /rgb\(\s*(?<r>\d+)\s*,\s*(?<g>\d+)\s*,\s*(?<b>\d+)\s*\)/u.exec(cssColor);
  if (rgbMatch) {
    // SAFETY: capture groups exist when the rgb() regex matches
    const hex = [
      rgbMatch.groups?.["r"] ?? "0",
      rgbMatch.groups?.["g"] ?? "0",
      rgbMatch.groups?.["b"] ?? "0",
    ]
      .map((v) => Number.parseInt(v, 10).toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase();
    return { rgb: hex };
  }
  return null;
}

/** Extract cell borders from inline CSS (Google Docs: "border-left:solid #000000 1pt"). */
function extractCellBordersFromCSS(
  style: CSSStyleDeclaration,
): TableCellAttrs["borders"] | null {
  const parseSide = (
    cssStyle: string,
    cssColor: string,
    cssWidth: string,
  ): BorderSpec | undefined => {
    if (!cssStyle || cssStyle === "none" || cssStyle === "hidden") {
      return undefined;
    }
    const color = parseCssColorToColorValue(cssColor);
    return {
      style: cssBorderStyleToOoxml(cssStyle),
      ...(color ? { color } : {}),
      size: cssBorderWidthToEighths(cssWidth),
    };
  };
  const top = parseSide(
    style.borderTopStyle,
    style.borderTopColor,
    style.borderTopWidth,
  );
  const bottom = parseSide(
    style.borderBottomStyle,
    style.borderBottomColor,
    style.borderBottomWidth,
  );
  const left = parseSide(
    style.borderLeftStyle,
    style.borderLeftColor,
    style.borderLeftWidth,
  );
  const right = parseSide(
    style.borderRightStyle,
    style.borderRightColor,
    style.borderRightWidth,
  );
  if (!top && !bottom && !left && !right) {
    return null;
  }
  return {
    ...(top !== undefined ? { top } : {}),
    ...(bottom !== undefined ? { bottom } : {}),
    ...(left !== undefined ? { left } : {}),
    ...(right !== undefined ? { right } : {}),
  };
}

/** Extract cell padding from inline CSS and convert to twips. */
function extractCellMarginsFromCSS(
  style: CSSStyleDeclaration,
): TableCellAttrs["margins"] | null {
  const toTwips = (cssValue: string): number | undefined => {
    if (!cssValue || cssValue === "0px") {
      return undefined;
    }
    const num = Number.parseFloat(cssValue);
    if (Number.isNaN(num) || num === 0) {
      return undefined;
    }
    if (cssValue.endsWith("pt")) {
      return Math.round(num * 20);
    }
    return Math.round(num * 15); // px
  };
  const top = toTwips(style.paddingTop);
  const right = toTwips(style.paddingRight);
  const bottom = toTwips(style.paddingBottom);
  const left = toTwips(style.paddingLeft);
  if (
    top === undefined &&
    right === undefined &&
    bottom === undefined &&
    left === undefined
  ) {
    return null;
  }
  return {
    ...(top !== undefined ? { top } : {}),
    ...(right !== undefined ? { right } : {}),
    ...(bottom !== undefined ? { bottom } : {}),
    ...(left !== undefined ? { left } : {}),
  };
}

/** Map CSS vertical-align to editor's verticalAlign attr. */
function mapCssVerticalAlign(
  cssValue: string,
): "top" | "center" | "bottom" | undefined {
  if (!cssValue) {
    return undefined;
  }
  switch (cssValue.toLowerCase()) {
    case "top":
      return "top";
    case "middle":
      return "center";
    case "bottom":
      return "bottom";
    default:
      return undefined;
  }
}

/** Parse CSS color to hex string (without '#' prefix) for backgroundColor attr. */
function parseCssColorToHex(cssColor: string): string | undefined {
  return parseCssColorToColorValue(cssColor)?.rgb;
}

const isEmptyOmittedGridSlotDOM = (element: HTMLElement): boolean => {
  if (!element.children || element.children.length !== 1) {
    return false;
  }
  const paragraph = element.children[0];
  if (paragraph?.localName !== "p" || paragraph.textContent !== "") {
    return false;
  }
  return Array.from(paragraph.children).every(
    (child) => child.localName === "br",
  );
};

/** Shared parseDOM getAttrs for td/th — extracts borders, padding, alignment from CSS. */
function parseCellAttrsFromDOM(element: HTMLElement): TableCellAttrs {
  const style = element.style;
  const borders = extractCellBordersFromCSS(style);
  const margins = extractCellMarginsFromCSS(style);
  const rawValign = element.dataset["valign"];
  const valignFromData: TableCellAttrs["verticalAlign"] =
    rawValign === "top" || rawValign === "center" || rawValign === "bottom"
      ? rawValign
      : undefined;
  const verticalAlign =
    valignFromData ?? mapCssVerticalAlign(style.verticalAlign) ?? undefined;
  // `dataset["bgcolor"]` is our own round-trip marker (see toDOM below), but
  // it is read back from arbitrary pasted HTML — unlike `style.backgroundColor`,
  // which the browser's CSSOM already normalizes to a real color, a raw
  // dataset value could carry a crafted CSS payload (e.g. `url(...)`).
  // Validate it as a hex color before trusting it; `toDOM` builds
  // `background-color: #${backgroundColor}` directly from this attr.
  const rawBgColor = element.dataset["bgcolor"];
  const backgroundColor =
    (isValidHexColor(rawBgColor) ? rawBgColor : undefined) ||
    parseCssColorToHex(style.backgroundColor) ||
    undefined;
  const rawOmittedGridSlot = element.dataset["omittedGridSlot"];
  const omittedGridSlot =
    isEmptyOmittedGridSlotDOM(element) && isOmittedGridSlot(rawOmittedGridSlot)
      ? rawOmittedGridSlot
      : undefined;
  // getAttribute returns string|null; colSpan/rowSpan default to 1 per HTML spec
  const colspan = Number(element.getAttribute("colspan") ?? "1") || 1;
  const rowspan = Number(element.getAttribute("rowspan") ?? "1") || 1;
  return {
    colspan,
    rowspan,
    ...(verticalAlign !== undefined ? { verticalAlign } : {}),
    ...(backgroundColor !== undefined ? { backgroundColor } : {}),
    ...(borders ? { borders } : {}),
    ...(margins ? { margins } : {}),
    ...(omittedGridSlot !== undefined
      ? { _omittedGridSlot: omittedGridSlot }
      : {}),
  };
}

// ============================================================================
// TABLE NODE SPECS
// ============================================================================

const tableSpec: NodeSpec = {
  content: "tableRow+",
  group: "block",
  tableRole: "table",
  isolating: true,
  attrs: {
    styleId: { default: null },
    width: { default: null },
    widthType: { default: null },
    justification: { default: null },
    columnWidths: { default: null },
    _omittedColumnWidths: { default: undefined },
    floating: { default: null },
    cellMargins: { default: null },
    _resolvedCellMargins: { default: null },
    look: { default: null },
    borders: { default: null },
    _resolvedIndent: { default: null },
    _resolvedJustification: { default: null },
    _resolvedBidi: { default: null },
    _originalFormatting: { default: null },
    tblPrChange: { default: null },
    _bookmarks: { default: null },
    _preserved: { default: null },
    carrierStack: { default: null },
    _suggestedInsert: { default: null },
  },
  parseDOM: [
    {
      tag: "table",
      getAttrs(dom): TableAttrs {
        const styleId = dom.dataset["styleId"];
        const rawJustification = dom.dataset["justification"];
        const justification: TableAttrs["justification"] =
          rawJustification !== undefined &&
          isOneOf(rawJustification, TABLE_JUSTIFICATION_VALUES)
            ? rawJustification
            : undefined;
        return {
          ...(styleId ? { styleId } : {}),
          ...(justification !== undefined ? { justification } : {}),
        };
      },
    },
  ],
  toDOM(node) {
    const attrs = expectTableAttrs(node);
    const domAttrs: Record<string, string> = { class: "docx-table" };

    if (attrs.styleId) {
      domAttrs["data-style-id"] = attrs.styleId;
    }

    const styles: string[] = ["border-collapse: collapse"];

    if (attrs.width !== undefined && attrs.widthType === "pct") {
      styles.push(`width: ${attrs.width / 50}%`);
    } else if (attrs.width !== undefined && attrs.widthType === "dxa") {
      const widthPx = Math.round((attrs.width / 20) * 1.333);
      styles.push(`width: ${widthPx}px`);
    } else {
      // Default: fill available width so tables aren't collapsed to content
      styles.push("width: 100%");
    }
    styles.push("table-layout: fixed");

    styles.push(...tablePlacementStyles(attrs));
    domAttrs["style"] = styles.join("; ");

    return ["table", domAttrs, ["tbody", 0]];
  },
};

const tableRowSpec: NodeSpec = {
  content: "(tableCell | tableHeader)*",
  tableRole: "row",
  attrs: {
    height: { default: null },
    heightRule: { default: null },
    isHeader: { default: false },
    _resolvedHeader: { default: null },
    _resolvedHeight: { default: null },
    _resolvedHeightRule: { default: null },
    // Tri-state, as `heightRule` is: absent, an explicit on, an explicit off.
    // A `false` default would read `<w:hidden w:val="0"/>` as an absent
    // element and delete it on the next save.
    hidden: { default: null },
    // Transaction-local cleanup state; never rendered or serialized.
    _batchRowCleanup: { default: null },
    _resolvedJustification: { default: null },
    _originalFormatting: { default: null },
    _tablePropertyExceptions: { default: null },
    trPrChange: { default: null },
    tblPrExChange: { default: null },
    _preservedAttributes: { default: null },
    _bookmarks: { default: null },
    _moveRangeMarkers: { default: undefined },
    contentControls: { default: null },
    carrierStack: { default: null },
    _preserved: { default: null },
    trIns: { default: null },
    trDel: { default: null },
  },
  parseDOM: [{ tag: "tr" }],
  toDOM(node) {
    const attrs = expectTableRowAttrs(node);
    const domAttrs: Record<string, string> = {};

    const height = attrs.height ?? attrs._resolvedHeight;
    if (typeof height === "number") {
      const heightPx = Math.round((height / 20) * 1.333);
      domAttrs["style"] = `height: ${heightPx}px`;
    }
    if (attrs.hidden) {
      domAttrs["style"] =
        `${domAttrs["style"] ? `${domAttrs["style"]}; ` : ""}display: none`;
    }

    return ["tr", domAttrs, 0];
  },
};

// Helper for cell border rendering — works with full BorderSpec objects
function buildCellBorderStyles(attrs: TableCellAttrs): string[] {
  const styles: string[] = [];
  const borders = attrs.borders;

  if (!borders) {
    return styles;
  }

  const borderToCss = (
    border?: DeepReadonly<{
      style?: BorderStyleValue;
      size?: number;
      color?: ColorValue;
    }>,
  ): string => {
    if (!border || border.style === undefined || statesNoBorder(border.style)) {
      return "none";
    }
    const widthPx =
      border.size !== undefined && border.size > 0
        ? Math.max(1, Math.round((border.size / 8) * 1.333))
        : 1;
    const color = resolveColor(border.color, undefined);
    return `${widthPx}px ${cssBorderStyle(border.style)} ${color}`;
  };

  styles.push(`border-top: ${borderToCss(borders.top)}`);
  styles.push(`border-bottom: ${borderToCss(borders.bottom)}`);
  styles.push(`border-left: ${borderToCss(borders.left)}`);
  styles.push(`border-right: ${borderToCss(borders.right)}`);

  return styles;
}

// Convert cell margins (twips) to CSS padding
function buildCellPaddingStyles(attrs: TableCellAttrs): string[] {
  const margins = attrs.margins;
  // Word default cell margins: 108 twips (top/bottom), 108 twips (left/right)
  if (!margins) {
    const px = Math.round((108 / 20) * 1.333);
    return [`padding: ${px}px ${px}px`];
  }

  const toPixels = (twips?: number) =>
    twips !== undefined && twips > 0 ? Math.round((twips / 20) * 1.333) : 0;
  const top = toPixels(margins.top);
  const right = toPixels(margins.right);
  const bottom = toPixels(margins.bottom);
  const left = toPixels(margins.left);

  return [`padding: ${top}px ${right}px ${bottom}px ${left}px`];
}

const tablePlacementStyles = (attrs: TableAttrs): string[] => {
  if (attrs.justification === undefined) {
    return [];
  }
  const alignment = resolveTablePlacementAlignment(
    attrs.justification,
    attrs._resolvedBidi === true,
  );
  if (alignment === "center") {
    return ["margin-left: auto", "margin-right: auto"];
  }
  return alignment === "right" ? ["margin-left: auto"] : [];
};

function buildTextDirectionStyles(
  textDirection?: TextDirection | null,
): string[] {
  if (!textDirection) {
    return [];
  }
  const flow = textFlowCss(textDirection);
  const styles: string[] = [];
  if (flow.writingMode !== "horizontal-tb") {
    styles.push(`writing-mode: ${flow.writingMode}`);
  }
  if (flow.rotateDegrees !== undefined) {
    styles.push(`transform: rotate(${String(flow.rotateDegrees)}deg)`);
  }
  return styles;
}

function buildCellWidthStyles(attrs: TableCellAttrs): string[] {
  const styles: string[] = [];

  if (attrs.colwidth && attrs.colwidth.length > 0) {
    const totalWidth = attrs.colwidth.reduce((sum, w) => sum + w, 0);
    styles.push(`width: ${totalWidth}px`);
  } else if (attrs.width !== undefined && attrs.widthType === "pct") {
    styles.push(`width: ${attrs.width}%`);
  } else if (attrs.width !== undefined) {
    const widthPx = Math.round((attrs.width / 20) * 1.333);
    styles.push(`width: ${widthPx}px`);
  }

  return styles;
}

/**
 * The width attrs of a cell that states `value`.
 *
 * `mergeTableCellAttrs` derives `_authoredWidth` for a command that patches an
 * existing cell; a command that builds a cell's attr record from scratch has no
 * node to merge against and states them here.
 */
const statedCellWidth = (value: number, type: TableWidthType) => ({
  width: value,
  widthType: type,
  _authoredWidth: { value, type },
});

const tableCellSpec: NodeSpec = {
  content:
    "(paragraph | table | textBox | blockSdt | blockCustomXml | preservedBlock | blockBookmarkBoundary | blockMoveRangeBoundary | blockCommentRangeBoundary)+",
  tableRole: "cell",
  isolating: true,
  attrs: {
    _docxCellId: { default: null },
    colspan: { default: 1 },
    rowspan: { default: 1 },
    _omittedGridSlot: { default: null },
    colwidth: { default: null },
    width: { default: null },
    widthType: { default: null },
    _authoredWidth: { default: null },
    verticalAlign: { default: null },
    _resolvedVerticalAlign: { default: null },
    backgroundColor: { default: null },
    _resolvedBackgroundColor: { default: null },
    borders: { default: null },
    _resolvedBorders: { default: null },
    margins: { default: null },
    _resolvedMargins: { default: null },
    textDirection: { default: null },
    noWrap: { default: false },
    hideMark: { default: false },
    _originalFormatting: { default: null },
    tcPrChange: { default: null },
    cellMarker: { default: null },
    contentControls: { default: null },
    carrierStack: { default: null },
    _preserveVMergeRestart: { default: null },
    _docxVMergeContinuationCells: { default: null },
  },
  parseDOM: [
    {
      tag: "td",
      getAttrs: (dom) => parseCellAttrsFromDOM(dom),
    },
  ],
  toDOM(node) {
    const attrs = expectTableCellAttrs(node);
    const domAttrs: Record<string, string> = { class: "docx-table-cell" };
    const omittedGridSlot =
      isEmptyOmittedGridSlotNode(node) &&
      isOmittedGridSlot(attrs._omittedGridSlot)
        ? attrs._omittedGridSlot
        : undefined;

    if (attrs.colspan > 1) {
      domAttrs["colspan"] = String(attrs.colspan);
    }
    if (attrs.rowspan > 1) {
      domAttrs["rowspan"] = String(attrs.rowspan);
    }

    const styles: string[] = [];
    if (omittedGridSlot !== undefined) {
      domAttrs["aria-hidden"] = "true";
      domAttrs["class"] = "docx-table-omitted-grid-slot";
      domAttrs["contenteditable"] = "false";
      domAttrs["data-omitted-grid-slot"] = omittedGridSlot;
      // Keep the slot in the browser table grid while suppressing its visual
      // box. `display: none` would collapse the grid and reintroduce the
      // non-rectangular DOM that prosemirror-tables repairs with a real cell.
      styles.push(
        "visibility: hidden",
        "pointer-events: none",
        "padding: 0",
        "border: none",
      );
    } else {
      styles.push(...buildCellPaddingStyles(attrs));
    }

    if (attrs.noWrap) {
      styles.push("white-space: nowrap");
    } else {
      styles.push(
        "word-wrap: break-word",
        "overflow-wrap: break-word",
        "overflow: hidden",
      );
    }

    styles.push(...buildCellWidthStyles(attrs));
    styles.push(...buildCellBorderStyles(attrs));
    styles.push(...buildTextDirectionStyles(attrs.textDirection));

    if (attrs.verticalAlign) {
      domAttrs["data-valign"] = attrs.verticalAlign;
      styles.push(`vertical-align: ${attrs.verticalAlign}`);
    }
    if (attrs.backgroundColor) {
      domAttrs["data-bgcolor"] = attrs.backgroundColor;
      styles.push(`background-color: #${attrs.backgroundColor}`);
    }
    domAttrs["style"] = styles.join("; ");

    return ["td", domAttrs, 0];
  },
};

const tableHeaderSpec: NodeSpec = {
  content:
    "(paragraph | table | textBox | blockSdt | blockCustomXml | preservedBlock | blockBookmarkBoundary | blockMoveRangeBoundary | blockCommentRangeBoundary)+",
  tableRole: "header_cell",
  isolating: true,
  attrs: {
    _docxCellId: { default: null },
    colspan: { default: 1 },
    rowspan: { default: 1 },
    _omittedGridSlot: { default: null },
    colwidth: { default: null },
    width: { default: null },
    widthType: { default: null },
    _authoredWidth: { default: null },
    verticalAlign: { default: null },
    _resolvedVerticalAlign: { default: null },
    backgroundColor: { default: null },
    _resolvedBackgroundColor: { default: null },
    borders: { default: null },
    _resolvedBorders: { default: null },
    margins: { default: null },
    _resolvedMargins: { default: null },
    textDirection: { default: null },
    noWrap: { default: false },
    hideMark: { default: false },
    _originalFormatting: { default: null },
    tcPrChange: { default: null },
    cellMarker: { default: null },
    contentControls: { default: null },
    carrierStack: { default: null },
    _preserveVMergeRestart: { default: null },
    _docxVMergeContinuationCells: { default: null },
  },
  parseDOM: [
    {
      tag: "th",
      getAttrs: (dom) => parseCellAttrsFromDOM(dom),
    },
  ],
  toDOM(node) {
    const attrs = expectTableCellAttrs(node);
    const domAttrs: Record<string, string> = { class: "docx-table-header" };
    const omittedGridSlot =
      isEmptyOmittedGridSlotNode(node) &&
      isOmittedGridSlot(attrs._omittedGridSlot)
        ? attrs._omittedGridSlot
        : undefined;

    if (attrs.colspan > 1) {
      domAttrs["colspan"] = String(attrs.colspan);
    }
    if (attrs.rowspan > 1) {
      domAttrs["rowspan"] = String(attrs.rowspan);
    }

    const styles: string[] = ["font-weight: bold"];
    if (omittedGridSlot !== undefined) {
      domAttrs["aria-hidden"] = "true";
      domAttrs["class"] = "docx-table-omitted-grid-slot";
      domAttrs["contenteditable"] = "false";
      domAttrs["data-omitted-grid-slot"] = omittedGridSlot;
      styles.push(
        "visibility: hidden",
        "pointer-events: none",
        "padding: 0",
        "border: none",
      );
    } else {
      styles.push(...buildCellPaddingStyles(attrs));
    }

    if (attrs.noWrap) {
      styles.push("white-space: nowrap");
    } else {
      styles.push(
        "word-wrap: break-word",
        "overflow-wrap: break-word",
        "overflow: hidden",
      );
    }

    styles.push(...buildCellWidthStyles(attrs));
    styles.push(...buildCellBorderStyles(attrs));
    styles.push(...buildTextDirectionStyles(attrs.textDirection));

    if (attrs.verticalAlign) {
      domAttrs["data-valign"] = attrs.verticalAlign;
      styles.push(`vertical-align: ${attrs.verticalAlign}`);
    }

    if (attrs.backgroundColor) {
      domAttrs["data-bgcolor"] = attrs.backgroundColor;
      styles.push(`background-color: #${attrs.backgroundColor}`);
    }

    domAttrs["style"] = styles.join("; ");

    return ["th", domAttrs, 0];
  },
};

// ============================================================================
// TABLE CONTEXT HELPERS
// ============================================================================

export type TableContextInfo = {
  isInTable: boolean;
  table?: PMNode;
  tablePos?: number;
  rowIndex?: number;
  columnIndex?: number;
  rowCount?: number;
  columnCount?: number;
  hasMultiCellSelection?: boolean;
  canSplitCell?: boolean;
  /** Current cell's dominant border color, if any */
  cellBorderColor?: DeepReadonly<ColorValue>;
  /** Current cell's background/fill color (RGB hex without #), if any */
  cellBackgroundColor?: string;
};

function getTableContext(state: EditorState): TableContextInfo {
  const { selection } = state;
  const { $from } = selection;

  // Detect CellSelection (multi-cell selection from prosemirror-tables)
  const isCellSel = selection instanceof CellSelection;

  let table: PMNode | undefined;
  let tablePos: number | undefined;
  let rowIndex: number | undefined;
  let columnIndex: number | undefined;
  let cellNode: PMNode | undefined;
  let cellPos: number | undefined;

  for (let d = $from.depth; d > 0; d--) {
    const node = $from.node(d);

    if (node.type.name === "tableCell" || node.type.name === "tableHeader") {
      cellNode = node;
      cellPos = $from.before(d);
    } else if (node.type.name === "tableRow") {
      const tableNode = $from.node(d - 1);
      if (tableNode.type.name === "table") {
        rowIndex = $from.index(d - 1);
      }
    } else if (node.type.name === "table") {
      table = node;
      tablePos = $from.before(d);
      break;
    }
  }

  if (!table) {
    return { isInTable: false };
  }

  // Columns are grid columns, read from the table map: a row's cells do not
  // say which columns they sit in when a merge from a row above reaches
  // down through the row.
  const map = TableMap.get(table);
  const rowCount = table.childCount;
  const columnCount = map.width;
  if (cellPos !== undefined && tablePos !== undefined) {
    columnIndex = map.findCell(cellPos - tablePos - 1).left;
  }

  const canSplitCell =
    cellNode !== undefined &&
    ((Number(cellNode.attrs["colspan"]) || 1) > 1 ||
      (Number(cellNode.attrs["rowspan"]) || 1) > 1);

  // Extract border color and background color from current cell
  let cellBorderColor: TableContextInfo["cellBorderColor"];
  let cellBackgroundColor: string | undefined;
  if (cellNode) {
    const attrs = cellNode.attrs as Record<string, unknown>;
    if (
      typeof attrs["backgroundColor"] === "string" &&
      attrs["backgroundColor"]
    ) {
      cellBackgroundColor = attrs["backgroundColor"];
    }
    const { borders } = expectTableCellAttrs(cellNode);
    if (borders) {
      // Pick the first non-none border's color (prefer top → right → bottom → left)
      for (const side of ["top", "right", "bottom", "left"] as const) {
        const border = borders[side];
        if (
          border?.color &&
          border.style !== undefined &&
          !statesNoBorder(border.style)
        ) {
          cellBorderColor = border.color;
          break;
        }
      }
    }
  }

  return {
    isInTable: true,
    table,
    ...(tablePos !== undefined ? { tablePos } : {}),
    ...(rowIndex !== undefined ? { rowIndex } : {}),
    ...(columnIndex !== undefined ? { columnIndex } : {}),
    rowCount,
    columnCount,
    hasMultiCellSelection: isCellSel,
    canSplitCell,
    ...(cellBorderColor !== undefined ? { cellBorderColor } : {}),
    ...(cellBackgroundColor !== undefined ? { cellBackgroundColor } : {}),
  };
}

// ============================================================================
// TABLE NAVIGATION
// ============================================================================

function isInTableCell(state: EditorState): boolean {
  const { $from } = state.selection;
  for (let d = $from.depth; d > 0; d--) {
    const node = $from.node(d);
    if (node.type.name === "tableCell" || node.type.name === "tableHeader") {
      return true;
    }
  }
  return false;
}

function findCellInfo(state: EditorState): {
  cellDepth: number;
  cellPos: number;
  rowDepth: number;
  tableDepth: number;
} | null {
  const { $from } = state.selection;
  let cellDepth = -1;
  let rowDepth = -1;
  let tableDepth = -1;

  for (let d = $from.depth; d > 0; d--) {
    const node = $from.node(d);
    if (node.type.name === "tableCell" || node.type.name === "tableHeader") {
      cellDepth = d;
    } else if (node.type.name === "tableRow") {
      rowDepth = d;
    } else if (node.type.name === "table") {
      tableDepth = d;
      break;
    }
  }

  if (cellDepth === -1 || rowDepth === -1 || tableDepth === -1) {
    return null;
  }

  return { cellDepth, cellPos: $from.before(cellDepth), rowDepth, tableDepth };
}

type AuthoredCell = { node: PMNode; pos: number };

const authoredCells = (table: PMNode, tablePos: number): AuthoredCell[] => {
  const cells: AuthoredCell[] = [];
  // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
  table.forEach((row, rowOffset) => {
    const rowPos = tablePos + 1 + rowOffset;
    // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
    row.forEach((cell, cellOffset) => {
      const omittedGridSlot = expectTableCellAttrs(cell)._omittedGridSlot;
      if (omittedGridSlot === undefined || omittedGridSlot === null) {
        cells.push({ node: cell, pos: rowPos + 1 + cellOffset });
      }
    });
  });
  return cells;
};

const goToAdjacentAuthoredCell = (direction: 1 | -1): Command => {
  return (state, dispatch) => {
    if (!isInTableCell(state)) {
      return false;
    }

    const info = findCellInfo(state);
    if (!info) {
      return false;
    }

    const { $from } = state.selection;
    const table = $from.node(info.tableDepth);
    const cells = authoredCells(table, $from.before(info.tableDepth));
    const currentIndex = cells.findIndex(({ pos }) => pos === info.cellPos);
    const targetIndex = currentIndex + direction;
    const target =
      currentIndex === -1 || targetIndex < 0 || targetIndex >= cells.length
        ? undefined
        : cells[targetIndex];
    if (!target) return false;
    if (dispatch) {
      const textPos =
        direction === 1
          ? target.pos + 2
          : target.pos + target.node.nodeSize - 2;
      const tr = state.tr.setSelection(
        Selection.near(state.doc.resolve(textPos), direction),
      );
      dispatch(tr.scrollIntoView());
    }
    return true;
  };
};

function goToNextCell(): Command {
  return goToAdjacentAuthoredCell(1);
}

function goToPrevCell(): Command {
  return goToAdjacentAuthoredCell(-1);
}

// ============================================================================
// NODE EXTENSIONS (4 separate ones for schema contribution)
// ============================================================================

export const TableNodeExtension: (
  options?: Partial<Record<string, unknown>> | undefined,
) => NodeExtension = createNodeExtension({
  name: "table",
  schemaNodeName: "table",
  nodeSpec: tableSpec,
});

export const TableRowExtension: (
  options?: Partial<Record<string, unknown>> | undefined,
) => NodeExtension = createNodeExtension({
  name: "tableRow",
  schemaNodeName: "tableRow",
  nodeSpec: tableRowSpec,
});

export const TableCellExtension: (
  options?: Partial<Record<string, unknown>> | undefined,
) => NodeExtension = createNodeExtension({
  name: "tableCell",
  schemaNodeName: "tableCell",
  nodeSpec: tableCellSpec,
});

export const TableHeaderExtension: (
  options?: Partial<Record<string, unknown>> | undefined,
) => NodeExtension = createNodeExtension({
  name: "tableHeader",
  schemaNodeName: "tableHeader",
  nodeSpec: tableHeaderSpec,
});

// ============================================================================
// TABLE PLUGIN/COMMANDS EXTENSION
// ============================================================================

export type BorderPreset = "all" | "outside" | "inside" | "none";

/** Whole-table border presets (Word's "All Borders" / "No Border"). */
export type TableBorderPreset = "all" | "none";

export const TablePluginExtension: (
  options?: Partial<Record<string, unknown>> | undefined,
) => Extension = createExtension({
  name: "tablePlugin",
  onSchemaReady(ctx: ExtensionContext): ExtensionRuntime {
    const { schema } = ctx;

    // SAFETY: these node types are registered by this extension at schema
    // creation time. Missing any one of them is a programmer error.
    // Non-null assertions after throw guards; TypeScript does not narrow through
    // nested function boundaries so we assert here.
    if (!schema.nodes["paragraph"]) {
      panic("Missing node type: paragraph");
    }
    if (!schema.nodes["tableCell"]) {
      panic("Missing node type: tableCell");
    }
    if (!schema.nodes["tableRow"]) {
      panic("Missing node type: tableRow");
    }
    if (!schema.nodes["table"]) {
      panic("Missing node type: table");
    }
    // Commands build from the document's own node types, resolved per call:
    // the document may be of another schema instance than this runtime's.
    const documentTableTypes = (documentSchema: Schema) => ({
      paragraph:
        documentSchema.nodes["paragraph"] ??
        panic("Missing node type: paragraph"),
      tableCell:
        documentSchema.nodes["tableCell"] ??
        panic("Missing node type: tableCell"),
      tableRow:
        documentSchema.nodes["tableRow"] ??
        panic("Missing node type: tableRow"),
      table: documentSchema.nodes["table"] ?? panic("Missing node type: table"),
    });

    // ---- Commands ----

    function chainCommands(...commands: Command[]): Command {
      return (state, dispatch, view) => {
        for (const cmd of commands) {
          if (cmd(state, dispatch, view)) {
            return true;
          }
        }
        return false;
      };
    }

    function buildCellAttrsFromTemplate(
      templateCell: PMNode | null,
      overrides: Record<string, unknown> = {},
    ): Record<string, unknown> {
      const baseAttrs = templateCell?.attrs ?? {};
      return {
        colspan: Number(baseAttrs["colspan"]) || 1,
        rowspan: 1,
        colwidth: baseAttrs["colwidth"],
        width: baseAttrs["width"],
        widthType: baseAttrs["widthType"],
        _authoredWidth: baseAttrs["_authoredWidth"],
        verticalAlign: baseAttrs["verticalAlign"],
        backgroundColor: baseAttrs["backgroundColor"],
        borders: baseAttrs["borders"],
        margins: baseAttrs["margins"],
        textDirection: baseAttrs["textDirection"],
        noWrap: baseAttrs["noWrap"],
        ...overrides,
      };
    }

    function createTable(
      documentSchema: Schema,
      rows: number,
      cols: number,
      borderColor: string = "000000",
      contentWidthTwips: number = 9360,
    ): PMNode {
      const types = documentTableTypes(documentSchema);
      const tableRows: PMNode[] = [];
      const colWidthTwips = Math.floor(contentWidthTwips / cols);
      const defaultRowHeightTwips = 360; // 0.25in ≈ 24px at 96 DPI
      const defaultRowHeightRule = "atLeast";

      const defaultBorder = {
        style: "single",
        size: 4,
        color: { rgb: borderColor },
      };
      const defaultBorders = {
        top: defaultBorder,
        bottom: defaultBorder,
        left: defaultBorder,
        right: defaultBorder,
      };

      // SAFETY: schema.nodes.* lookups below are guaranteed to exist because
      // these node types are registered by this extension at schema creation.
      for (let r = 0; r < rows; r++) {
        const cells: PMNode[] = [];
        for (let c = 0; c < cols; c++) {
          const paragraph = types.paragraph.create();
          const cellAttrs: Record<string, unknown> = {
            colspan: 1,
            rowspan: 1,
            borders: defaultBorders,
            ...statedCellWidth(colWidthTwips, "dxa"),
          };
          cells.push(types.tableCell.create(cellAttrs, paragraph));
        }
        tableRows.push(
          types.tableRow.create(
            { height: defaultRowHeightTwips, heightRule: defaultRowHeightRule },
            cells,
          ),
        );
      }

      const columnWidths = Array.from({ length: cols }, () => colWidthTwips);
      return types.table.create(
        {
          columnWidths,
          width: contentWidthTwips,
          widthType: "dxa",
        },
        tableRows,
      );
    }

    function insertTable(rows: number, cols: number): Command {
      return (state, dispatch) => {
        const { $from } = state.selection;

        let borderColor = "000000";
        const marks = state.storedMarks ?? $from.marks();
        for (const mark of marks) {
          if (
            mark.type.name === "textColor" &&
            typeof mark.attrs["rgb"] === "string"
          ) {
            borderColor = mark.attrs["rgb"];
            break;
          }
        }

        let insertPos = $from.pos;

        // Find the right insertion point: after the current block-level node.
        // When inside a table cell, we insert within the cell (enabling nested tables)
        // rather than after the parent table.
        for (let d = $from.depth; d > 0; d--) {
          const node = $from.node(d);
          if (node.type.name === "paragraph" || node.type.name === "table") {
            insertPos = $from.after(d);
            break;
          }
        }

        if (dispatch) {
          // When inserting inside a table cell, size the new table to fit the cell
          let contentWidthTwips = 9360; // default: full page width
          for (let d = $from.depth; d > 0; d--) {
            const node = $from.node(d);
            if (
              node.type.name === "tableCell" ||
              node.type.name === "tableHeader"
            ) {
              const cellWidth = Number(node.attrs["width"]);
              if (cellWidth > 0) {
                // Subtract cell padding (~216 twips = 108 left + 108 right)
                contentWidthTwips = Math.max(cellWidth - 216, 360);
              }
              break;
            }
          }
          let table = createTable(
            state.schema,
            rows,
            cols,
            borderColor,
            contentWidthTwips,
          );
          let emptyParagraph = documentTableTypes(
            state.schema,
          ).paragraph.create();
          // Suggesting, the table's rows and the paragraphs it brings are
          // tracked insertions, so rejecting them leaves the document as it was.
          const revision = makeRevisionInfo(state);
          if (revision) {
            const rowRevision = {
              revisionId: revision.id,
              author: revision.author,
              date: revision.date,
            };
            const rowsWithRevision: PMNode[] = [];
            // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
            table.forEach((row) => {
              rowsWithRevision.push(
                row.type.create(
                  { ...row.attrs, trIns: rowRevision },
                  row.content,
                ),
              );
            });
            table = table.type.create(table.attrs, rowsWithRevision);
            emptyParagraph = emptyParagraph.type.create({
              ...emptyParagraph.attrs,
              pPrMark: { kind: "ins", info: revision },
            });
          }

          const $insert = state.doc.resolve(insertPos);
          const needsLeadingParagraph =
            $insert.nodeBefore?.type.name === "table";
          const insertContent = needsLeadingParagraph
            ? [emptyParagraph, table, emptyParagraph]
            : [table, emptyParagraph];

          const tr = state.tr.insert(insertPos, insertContent);

          let tableStartPos = insertPos + 1;
          if (needsLeadingParagraph) {
            tableStartPos += emptyParagraph.nodeSize;
          }

          const firstCellPos = tableStartPos + 1;
          const firstCellContentPos = firstCellPos + 1;
          tr.setSelection(TextSelection.create(tr.doc, firstCellContentPos));
          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    /**
     * Insert an empty row so that it lands ABOVE grid row `boundaryRow`.
     *
     * A vertically merged cell that covers both sides of the boundary is
     * EXTENDED, not duplicated: Word grows the merge through the inserted row
     * (`w:vMerge="continue"` gains one row) rather than splitting it. Cloning
     * the caret row cell-for-cell instead emitted a cell for a column the merge
     * already occupies, which widens the grid and desynchronises every later
     * row — the opposite of `deleteRow`, which is merge-correct because it
     * delegates to prosemirror-tables.
     *
     * Only the columns the boundary actually opens get a new cell, and each is
     * shaped from the cell covering that column so widths, borders, margins and
     * text direction survive.
     */
    function insertTableRow(
      state: EditorState,
      dispatch: ((tr: Transaction) => void) | undefined,
      boundaryOffset: 0 | 1,
    ): boolean {
      const context = getTableContext(state);
      if (
        !context.isInTable ||
        context.rowIndex === undefined ||
        !context.table ||
        context.tablePos === undefined
      ) {
        return false;
      }
      if (!dispatch) {
        return true;
      }

      const { table, tablePos } = context;
      // Above the first row the selected cells cover, or below the last: a
      // merged cell covers every row it spans.
      const rect = selectedRect(state);
      const boundaryRow = boundaryOffset === 0 ? rect.top : rect.bottom;
      const { map } = rect;
      const tableStart = tablePos + 1;
      const tr = state.tr;
      // The document's own node types: a command bound to another editor's
      // schema would build nodes this document cannot hold.
      const paragraphType = state.schema.nodes["paragraph"];

      const cells: PMNode[] = [];
      const extended = new Set<number>();
      let lastTemplatePos = -1;
      for (let column = 0; column < map.width; column += 1) {
        const below =
          boundaryRow < map.height
            ? map.map[boundaryRow * map.width + column]
            : undefined;
        const above =
          boundaryRow > 0
            ? map.map[(boundaryRow - 1) * map.width + column]
            : undefined;
        if (below !== undefined && below === above) {
          // One cell covers both sides of the boundary: grow it by a row.
          if (!extended.has(below)) {
            extended.add(below);
            const merged = table.nodeAt(below);
            if (merged) {
              tr.setNodeMarkup(tableStart + below, undefined, {
                ...merged.attrs,
                rowspan: (Number(merged.attrs["rowspan"]) || 1) + 1,
              });
            }
          }
          continue;
        }
        const templatePos = below ?? above;
        // A colspan cell reports the same position for every column it covers.
        const templateCell =
          templatePos === undefined ? null : table.nodeAt(templatePos);
        // A new row has a cell in every column, a row's omissions being its own.
        const omitted = templateCell?.attrs["_omittedGridSlot"] != null;
        if (
          templatePos === undefined ||
          (!omitted && templatePos === lastTemplatePos)
        ) {
          continue;
        }
        lastTemplatePos = templatePos;
        const template = omitted ? null : templateCell;
        cells.push(
          (template?.type ?? tableNodeTypes(state.schema).cell).create(
            buildCellAttrsFromTemplate(template),
            paragraphType?.create() ?? null,
          ),
        );
      }

      const rowNode = table.child(
        boundaryOffset === 0 ? rect.top : rect.bottom - 1,
      );
      const attrs = expectTableRowAttrs(rowNode);
      const newRow = rowNode.type.create(
        attrs.height == null
          ? {
              _resolvedHeight: attrs._resolvedHeight,
              _resolvedHeightRule: attrs._resolvedHeightRule,
            }
          : {
              height: attrs.height,
              heightRule: attrs.heightRule ?? "atLeast",
            },
        cells,
      );

      let rowPos = tableStart;
      for (let i = 0; i < boundaryRow; i += 1) {
        rowPos += table.child(i).nodeSize;
      }

      tr.insert(rowPos, newRow);
      dispatch(tr.scrollIntoView());
      return true;
    }

    function addRowAbove(
      state: EditorState,
      dispatch?: (tr: Transaction) => void,
    ): boolean {
      return insertTableRow(state, dispatch, 0);
    }

    function addRowBelow(
      state: EditorState,
      dispatch?: (tr: Transaction) => void,
    ): boolean {
      return insertTableRow(state, dispatch, 1);
    }

    function deleteRow(
      state: EditorState,
      dispatch?: (tr: Transaction) => void,
    ): boolean {
      const context = getTableContext(state);
      if (
        !context.isInTable ||
        context.rowIndex === undefined ||
        !context.table ||
        context.tablePos === undefined
      ) {
        return false;
      }
      const tablePos = context.tablePos;
      const table = context.table;
      const rowCount = context.rowCount ?? 0;
      if (rowCount <= 0) {
        return false;
      }

      // A CellSelection deletes every row it covers; a plain caret deletes only
      // its own row — even inside a vertically merged cell, whose rowspan would
      // otherwise make `selectedRect` cover the whole merged span
      // (eigenpal/docx-editor#783).
      let firstRow: number;
      let lastRow: number;
      if (state.selection instanceof CellSelection) {
        const rect = selectedRect(state);
        firstRow = Math.max(0, Math.min(rect.top, rowCount - 1));
        lastRow = Math.min(Math.max(rect.bottom - 1, firstRow), rowCount - 1);
      } else {
        firstRow = context.rowIndex;
        lastRow = context.rowIndex;
      }
      const coversAllRows = firstRow === 0 && lastRow >= rowCount - 1;

      if (dispatch) {
        const tr = state.tr;
        const revision = trackedTableRevision(state, lastRow - firstRow + 1);
        if (revision) {
          const rows: { rowIndex: number; rowPosition: number }[] = [];
          table.forEach((_row, offset, rowIndex) => {
            if (rowIndex >= firstRow && rowIndex <= lastRow) {
              rows.push({ rowIndex, rowPosition: tablePos + 1 + offset });
            }
          });
          for (const [index, row] of rows.entries()) {
            applyTableRowDeletion({
              tr,
              deletion: {
                ...row,
                tablePosition: tablePos,
                tableStart: tablePos + 1,
              },
              revision: {
                ...revision,
                revisionId: revision.revisionId + index,
              },
            });
          }
          dispatch(tr.scrollIntoView());
          return true;
        }
        if (coversAllRows) {
          // Deleting every row deletes the table (Word drops an emptied table).
          // If the table is its parent's only child, a bare delete would leave
          // an empty doc/cell, which the schema forbids — replace it with an
          // empty paragraph in that case so the parent keeps a valid block.
          const tableEnd = tablePos + table.nodeSize;
          const parent = state.doc.resolve(tablePos).parent;
          const emptyParagraph =
            parent.childCount === 1
              ? state.schema.nodes["paragraph"]?.createAndFill()
              : null;
          if (emptyParagraph) {
            tr.replaceWith(tablePos, tableEnd, emptyParagraph);
            tr.setSelection(TextSelection.near(tr.doc.resolve(tablePos + 1)));
          } else {
            tr.delete(tablePos, tableEnd);
          }
          dispatch(tr.scrollIntoView());
          return true;
        }
        // Remove rows bottom-up so cells that span into a deleted row have
        // their rowspan adjusted (and their content preserved) instead of
        // being orphaned. The row removal is the operation layer's, not
        // prosemirror-tables' `removeRow`, which loses its column after a
        // wide merged cell and leaves a merge further right a row too long.
        // Each removal mutates the table, so the map is re-read after it.
        const rect = selectedRect(state);
        for (let row = lastRow; row >= firstRow; row--) {
          removeTableRow(tr, rect, row);
          if (row > firstRow) {
            const updated = tr.doc.nodeAt(rect.tableStart - 1);
            if (updated) {
              rect.table = updated;
              rect.map = TableMap.get(updated);
            }
          }
        }
        dispatch(tr.scrollIntoView());
      }
      return true;
    }

    /**
     * Insert a column beside the selected cells: left of the first column
     * they cover, or right of the last. The table map places the new cells,
     * so a row whose cell in that column is held by a merge from a row above
     * still gains its cell at the right grid column, and `w:tblGrid` gains
     * one column the width of its neighbour instead of being rebuilt.
     */
    function insertColumnBeside(
      state: EditorState,
      dispatch: ((tr: Transaction) => void) | undefined,
      side: "left" | "right",
    ): boolean {
      const context = getTableContext(state);
      if (
        !context.isInTable ||
        context.columnIndex === undefined ||
        !context.table ||
        context.tablePos === undefined
      ) {
        return false;
      }
      if (isSuggestionModeActive(state)) {
        const rect = selectedRect(state);
        const tr = state.tr;
        const inserted = applyTableColumnInsertion({
          tr,
          insertion: {
            tablePosition: rect.tableStart - 1,
            columnIndex: side === "left" ? rect.left : rect.right,
          },
          cellTexts: undefined,
          revision: trackedTableRevision(state, rect.map.height),
        });
        if (inserted.type !== "applied") return false;
        if (dispatch) dispatch(tr.scrollIntoView());
        return true;
      }
      if (dispatch) {
        const rect = selectedRect(state);
        const tr = state.tr;
        const paragraphType = state.schema.nodes["paragraph"];
        insertTableColumn({
          tr,
          tablePosition: rect.tableStart - 1,
          column: side === "left" ? rect.left : rect.right,
          templateColumn: side === "left" ? rect.left : rect.right - 1,
          createCell: (template) => {
            const cellType =
              template?.type ?? tableNodeTypes(state.schema).cell;
            // A merged template states the width of all its columns.
            const attrs = buildCellAttrsFromTemplate(
              template && (Number(template.attrs["colspan"]) || 1) === 1
                ? template
                : null,
              { colspan: 1, rowspan: 1 },
            );
            return cellType.create(attrs, paragraphType?.create() ?? null);
          },
        });
        dispatch(tr.scrollIntoView());
      }
      return true;
    }

    function addColumnLeft(
      state: EditorState,
      dispatch?: (tr: Transaction) => void,
    ): boolean {
      return insertColumnBeside(state, dispatch, "left");
    }

    function addColumnRight(
      state: EditorState,
      dispatch?: (tr: Transaction) => void,
    ): boolean {
      return insertColumnBeside(state, dispatch, "right");
    }

    /**
     * Delete the columns the selected cells cover. The table map finds each
     * row's cell in them, a merged cell reaching past them narrows, a row
     * left with no cell of its own goes, and `w:tblGrid` loses exactly those
     * columns.
     */
    function deleteColumn(
      state: EditorState,
      dispatch?: (tr: Transaction) => void,
    ): boolean {
      const context = getTableContext(state);
      if (
        !context.isInTable ||
        context.columnIndex === undefined ||
        !context.table ||
        context.tablePos === undefined ||
        (context.columnCount ?? 0) <= 1
      ) {
        return false;
      }
      const rect = selectedRect(state);
      if (rect.right - rect.left >= rect.map.width) {
        return false;
      }
      if (isSuggestionModeActive(state)) {
        const tr = state.tr;
        for (let column = rect.left; column < rect.right; column += 1) {
          const deleted = applyTableColumnDeletion({
            tr,
            deletion: {
              tablePosition: rect.tableStart - 1,
              columnIndex: column,
            },
            insertedColumnCount: 0,
            revision: trackedTableRevision(state, rect.map.height),
          });
          if (deleted.type !== "applied") return false;
        }
        if (dispatch) dispatch(tr.scrollIntoView());
        return true;
      }
      if (dispatch) {
        const tr = state.tr;
        removeTableColumns(tr, rect.tableStart - 1, rect.left, rect.right);
        dispatch(tr.scrollIntoView());
      }
      return true;
    }

    function deleteTable(
      state: EditorState,
      dispatch?: (tr: Transaction) => void,
    ): boolean {
      const context = getTableContext(state);
      if (
        !context.isInTable ||
        context.tablePos === undefined ||
        !context.table
      ) {
        return false;
      }

      if (dispatch) {
        const tr = state.tr;
        tr.delete(context.tablePos, context.tablePos + context.table.nodeSize);
        dispatch(tr.scrollIntoView());
      }
      return true;
    }

    function selectTable(
      state: EditorState,
      dispatch?: (tr: Transaction) => void,
    ): boolean {
      const context = getTableContext(state);
      if (
        !context.isInTable ||
        context.tablePos === undefined ||
        !context.table
      ) {
        return false;
      }

      if (dispatch) {
        // A cell selection is addressed by the positions of cells, which the
        // table map gives relative to the table's content start.
        const tableStart = context.tablePos + 1;
        const { map } = TableMap.get(context.table);
        const first = map.at(0);
        const last = map.at(-1);
        if (first === undefined || last === undefined) {
          return false;
        }
        dispatch(
          state.tr.setSelection(
            CellSelection.create(
              state.doc,
              tableStart + first,
              tableStart + last,
            ),
          ),
        );
      }
      return true;
    }

    function selectRow(
      state: EditorState,
      dispatch?: (tr: Transaction) => void,
    ): boolean {
      const context = getTableContext(state);
      if (
        !context.isInTable ||
        context.tablePos === undefined ||
        !context.table ||
        context.rowIndex === undefined
      ) {
        return false;
      }

      if (dispatch) {
        // The table map names the cell covering each slot of the row, which
        // is also right for a row whose first slot a merge from above covers.
        const tableStart = context.tablePos + 1;
        const tableMap = TableMap.get(context.table);
        const firstCell = tableMap.map[context.rowIndex * tableMap.width];
        if (firstCell === undefined) {
          return false;
        }
        dispatch(
          state.tr.setSelection(
            CellSelection.rowSelection(
              state.doc.resolve(tableStart + firstCell),
            ),
          ),
        );
      }
      return true;
    }

    function selectColumn(
      state: EditorState,
      dispatch?: (tr: Transaction) => void,
    ): boolean {
      const context = getTableContext(state);
      if (
        !context.isInTable ||
        context.tablePos === undefined ||
        !context.table ||
        context.columnIndex === undefined
      ) {
        return false;
      }

      if (dispatch) {
        // The table map names the cell covering the column in each row, which
        // is also right for a row whose cells a merge from above displaces.
        const tableStart = context.tablePos + 1;
        const tableMap = TableMap.get(context.table);
        const firstCell = tableMap.map[context.columnIndex];
        if (firstCell === undefined) {
          return false;
        }
        dispatch(
          state.tr.setSelection(
            CellSelection.colSelection(
              state.doc.resolve(tableStart + firstCell),
            ),
          ),
        );
      }
      return true;
    }

    /**
     * Get cell positions to operate on: all cells from CellSelection, or
     * all cells in the table if a single cursor is inside a cell.
     */
    function getTargetCellPositions(
      state: EditorState,
    ): { pos: number; node: PMNode }[] {
      const sel = state.selection;
      const cells: { pos: number; node: PMNode }[] = [];

      // If we have a CellSelection, use its cells
      if (sel instanceof CellSelection) {
        sel.forEachCell((node, pos) => {
          cells.push({ pos, node });
        });
        return cells;
      }

      // Otherwise fall back to single cell at cursor
      const { $from } = sel;
      for (let d = $from.depth; d > 0; d--) {
        const node = $from.node(d);
        if (
          node.type.name === "tableCell" ||
          node.type.name === "tableHeader"
        ) {
          cells.push({ pos: $from.before(d), node });
          break;
        }
      }
      return cells;
    }

    /**
     * Build a full grid map of all cells in the table: pos → grid info.
     * Also builds a reverse lookup by (rowIdx, colIdx).
     */
    function buildTableGrid(table: PMNode, tableStart: number) {
      const cellByPos = new Map<
        number,
        {
          rowIdx: number;
          colIdx: number;
          colspan: number;
          pos: number;
          node: PMNode;
        }
      >();
      const cellByRC = new Map<string, number>(); // "row,col" → pos
      const totalRows = table.childCount;
      let totalCols = 0;

      // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
      table.forEach((row, rowOffset, rowIdx) => {
        if (row.type.name !== "tableRow") {
          return;
        }
        let colIdx = 0;
        // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
        row.forEach((cell, cellOffset) => {
          const pos = tableStart + rowOffset + cellOffset + 2;
          const colspan = expectTableCellAttrs(cell).colspan || 1;
          cellByPos.set(pos, { rowIdx, colIdx, colspan, pos, node: cell });
          cellByRC.set(`${rowIdx},${colIdx}`, pos);
          colIdx += colspan;
        });
        totalCols = Math.max(totalCols, colIdx);
      });

      return { cellByPos, cellByRC, totalRows, totalCols };
    }

    function setTableBorders(
      preset: BorderPreset,
      borderSpec?: TableBorderCommandSpec,
    ): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr;
          const table = context.table;
          const tableStart = context.tablePos;

          // Use provided spec or default to thin black border
          const solidBorder: BorderSpec = borderSpec ?? {
            style: "single",
            size: 4,
            color: { rgb: "000000" },
          };
          const noBorder: BorderSpec = { style: "none" };

          const { cellByPos, cellByRC } = buildTableGrid(table, tableStart);

          // Get target cells — selection or cursor cell
          const targetCells = getTargetCellPositions(state);

          // Determine grid bounds of the target cells for outside/inside presets
          let maxCol = -1,
            maxRow = -1,
            minCol = Infinity,
            minRow = Infinity;
          for (const { pos } of targetCells) {
            const info = cellByPos.get(pos);
            if (info) {
              minRow = Math.min(minRow, info.rowIdx);
              maxRow = Math.max(maxRow, info.rowIdx);
              minCol = Math.min(minCol, info.colIdx);
              maxCol = Math.max(maxCol, info.colIdx + info.colspan - 1);
            }
          }

          // Track which cells we've already modified (avoid double-modify)
          const modified = new Map<number, TableCellAttrs>();
          const getAttrs = (pos: number, node: PMNode) =>
            modified.get(pos) ?? expectTableCellAttrs(node);
          const setAttrs = (pos: number, attrs: TableCellAttrs) => {
            modified.set(pos, attrs);
          };

          // Apply borders to each target cell + update adjacent cells on shared edges
          for (const { pos } of targetCells) {
            const info = cellByPos.get(pos);
            if (!info) {
              continue;
            }

            const isTopEdge = info.rowIdx === minRow;
            const isBottomEdge = info.rowIdx === maxRow;
            const isLeftEdge = info.colIdx === minCol;
            const isRightEdge = info.colIdx + info.colspan - 1 === maxCol;

            // Determine which borders to set on this cell
            let cellBorders: TableCellBorders = {};
            switch (preset) {
              case "all":
                cellBorders = {
                  top: solidBorder,
                  bottom: solidBorder,
                  left: solidBorder,
                  right: solidBorder,
                };
                break;
              case "outside":
                cellBorders = {
                  top: isTopEdge ? solidBorder : noBorder,
                  bottom: isBottomEdge ? solidBorder : noBorder,
                  left: isLeftEdge ? solidBorder : noBorder,
                  right: isRightEdge ? solidBorder : noBorder,
                };
                break;
              case "inside":
                cellBorders = {
                  top: isTopEdge ? noBorder : solidBorder,
                  bottom: isBottomEdge ? noBorder : solidBorder,
                  left: isLeftEdge ? noBorder : solidBorder,
                  right: isRightEdge ? noBorder : solidBorder,
                };
                break;
              case "none":
                cellBorders = {
                  top: noBorder,
                  bottom: noBorder,
                  left: noBorder,
                  right: noBorder,
                };
                break;
              default:
                break;
            }

            // Update target cell
            const attrs = getAttrs(pos, info.node);
            const existingBorders = attrs.borders ?? {};
            setAttrs(pos, {
              ...attrs,
              borders: { ...existingBorders, ...cellBorders },
            });

            // Update adjacent cells' matching edges (edge-based borders like Google Docs)
            // Top edge → adjacent cell above needs matching bottom
            if (cellBorders.top) {
              const adjPos = cellByRC.get(`${info.rowIdx - 1},${info.colIdx}`);
              if (adjPos !== undefined) {
                const adj = cellByPos.get(adjPos);
                if (!adj) {
                  continue;
                }
                const adjAttrs = getAttrs(adjPos, adj.node);
                const adjBorders = adjAttrs.borders ?? {};
                setAttrs(adjPos, {
                  ...adjAttrs,
                  borders: { ...adjBorders, bottom: cellBorders.top },
                });
              }
            }
            // Bottom edge → adjacent cell below needs matching top
            if (cellBorders.bottom) {
              const adjPos = cellByRC.get(`${info.rowIdx + 1},${info.colIdx}`);
              if (adjPos !== undefined) {
                const adj = cellByPos.get(adjPos);
                if (!adj) {
                  continue;
                }
                const adjAttrs = getAttrs(adjPos, adj.node);
                const adjBorders = adjAttrs.borders ?? {};
                setAttrs(adjPos, {
                  ...adjAttrs,
                  borders: { ...adjBorders, top: cellBorders.bottom },
                });
              }
            }
            // Left edge → adjacent cell to the left needs matching right
            if (cellBorders.left) {
              const adjPos = cellByRC.get(`${info.rowIdx},${info.colIdx - 1}`);
              if (adjPos !== undefined) {
                const adj = cellByPos.get(adjPos);
                if (!adj) {
                  continue;
                }
                const adjAttrs = getAttrs(adjPos, adj.node);
                const adjBorders = adjAttrs.borders ?? {};
                setAttrs(adjPos, {
                  ...adjAttrs,
                  borders: { ...adjBorders, right: cellBorders.left },
                });
              }
            }
            // Right edge → adjacent cell to the right needs matching left
            if (cellBorders.right) {
              const adjPos = cellByRC.get(
                `${info.rowIdx},${info.colIdx + info.colspan}`,
              );
              if (adjPos !== undefined) {
                const adj = cellByPos.get(adjPos);
                if (!adj) {
                  continue;
                }
                const adjAttrs = getAttrs(adjPos, adj.node);
                const adjBorders = adjAttrs.borders ?? {};
                setAttrs(adjPos, {
                  ...adjAttrs,
                  borders: { ...adjBorders, left: cellBorders.right },
                });
              }
            }
          }

          // Apply all accumulated changes to the transaction
          for (const [pos, attrs] of modified) {
            tr.setNodeMarkup(tr.mapping.map(pos), undefined, attrs);
          }
          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    /**
     * Apply a whole-table border preset (Word's "All Borders" / "No Border")
     * to the table containing the caret. Updates the table node's `borders`
     * attr (serialized as w:tblBorders) and bakes the same spec into every
     * cell's `borders` attr so the paged painter reflects the change live.
     */
    function setTableBorderPreset(preset: TableBorderPreset): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr;
          const table = context.table;
          const tableStart = context.tablePos;

          // Word's default table border: single, sz 4 (0.5pt), auto color.
          const spec: BorderSpec =
            preset === "all"
              ? { style: "single", size: 4, space: 0, color: { auto: true } }
              : { style: "none" };
          const tableBorders: TableBorders = {
            top: spec,
            bottom: spec,
            left: spec,
            right: spec,
            insideH: spec,
            insideV: spec,
          };

          tr.setNodeMarkup(tableStart, undefined, {
            ...expectTableAttrs(table),
            borders: tableBorders,
          });

          // Both presets use one uniform spec for every edge, so each cell
          // gets the same four sides; positions are stable because the
          // transaction only changes attrs.
          // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
          table.forEach((row, rowOffset) => {
            if (row.type.name !== "tableRow") {
              return;
            }
            // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
            row.forEach((cell, cellOffset) => {
              const pos = tableStart + rowOffset + cellOffset + 2;
              tr.setNodeMarkup(pos, undefined, {
                ...expectTableCellAttrs(cell),
                borders: { top: spec, bottom: spec, left: spec, right: spec },
              });
            });
          });

          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    function setCellFillColor(color: string | null): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr;
          const cells = getTargetCellPositions(state);
          const bgColor = color ? color.replace(/^#/u, "") : undefined;

          for (const { pos, node } of cells) {
            tr.setNodeMarkup(
              tr.mapping.map(pos),
              undefined,
              mergeTableCellAttrs(node, { backgroundColor: bgColor }),
            );
          }
          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    function setCellBorder(
      side: "top" | "bottom" | "left" | "right" | "all",
      spec: TableCellBorderCommandSpec | null,
      clearOthers?: boolean,
    ): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr;
          const cells = getTargetCellPositions(state);
          const borderValue: BorderSpec = spec ?? { style: "none" };
          const noBorder: BorderSpec = { style: "none" };
          const allSides = ["top", "bottom", "left", "right"] as const;
          const { cellByPos, cellByRC } = buildTableGrid(
            context.table,
            context.tablePos,
          );

          const modified = new Map<number, TableCellAttrs>();
          const getAttrs = (p: number, n: PMNode) =>
            modified.get(p) ?? expectTableCellAttrs(n);
          const setAttrs = (p: number, a: TableCellAttrs) => modified.set(p, a);

          // Map of side → adjacent side + row/col offset
          const adjacentMap: Record<
            TableCellBorderSide,
            { adjSide: TableCellBorderSide; dRow: number; dCol: number }
          > = {
            top: { adjSide: "bottom", dRow: -1, dCol: 0 },
            bottom: { adjSide: "top", dRow: 1, dCol: 0 },
            left: { adjSide: "right", dRow: 0, dCol: -1 },
            right: { adjSide: "left", dRow: 0, dCol: 1 },
          };

          for (const { pos, node } of cells) {
            const info = cellByPos.get(pos);
            const attrs = getAttrs(pos, node);
            const currentBorders = attrs.borders ?? {};

            const sides: readonly TableCellBorderSide[] =
              side === "all" ? allSides : [side];
            // When clearOthers is true, start with all sides cleared (preset behavior)
            const newBorders: TableCellBorders = clearOthers
              ? {
                  top: noBorder,
                  bottom: noBorder,
                  left: noBorder,
                  right: noBorder,
                }
              : { ...currentBorders };
            for (const s of sides) {
              newBorders[s] = borderValue;
            }

            // Sync adjacent cells — for all sides that changed
            if (info) {
              const sidesToSync = clearOthers ? allSides : sides;
              for (const s of sidesToSync) {
                const syncValue = newBorders[s];
                const adj = adjacentMap[s];
                const adjColIdx =
                  s === "right"
                    ? info.colIdx + info.colspan
                    : info.colIdx + adj.dCol;
                const adjPos = cellByRC.get(
                  `${info.rowIdx + adj.dRow},${adjColIdx}`,
                );
                if (adjPos !== undefined) {
                  const adjInfo = cellByPos.get(adjPos);
                  if (!adjInfo) {
                    continue;
                  }
                  const adjAttrs = getAttrs(adjPos, adjInfo.node);
                  const adjBorders = adjAttrs.borders ?? {};
                  setAttrs(adjPos, {
                    ...adjAttrs,
                    borders: { ...adjBorders, [adj.adjSide]: syncValue },
                  });
                }
              }
            }
            setAttrs(pos, { ...attrs, borders: newBorders });
          }

          for (const [p, a] of modified) {
            tr.setNodeMarkup(tr.mapping.map(p), undefined, a);
          }
          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    function setCellVerticalAlign(align: "top" | "center" | "bottom"): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr;
          const cells = getTargetCellPositions(state);
          for (const { pos, node } of cells) {
            tr.setNodeMarkup(
              tr.mapping.map(pos),
              undefined,
              mergeTableCellAttrs(node, { verticalAlign: align }),
            );
          }
          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    function setCellMargins(margins: {
      top?: number;
      bottom?: number;
      left?: number;
      right?: number;
    }): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr;
          const cells = getTargetCellPositions(state);
          for (const { pos, node } of cells) {
            const currentMargins = expectTableCellAttrs(node).margins ?? {};
            const newMargins = { ...currentMargins, ...margins };
            tr.setNodeMarkup(
              tr.mapping.map(pos),
              undefined,
              mergeTableCellAttrs(node, { margins: newMargins }),
            );
          }
          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    function setCellTextDirection(direction: string | null): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          if (
            direction !== null &&
            !isOneOf(direction, TEXT_DIRECTION_VALUES)
          ) {
            return false;
          }

          const tr = state.tr;
          const cells = getTargetCellPositions(state);
          for (const { pos, node } of cells) {
            tr.setNodeMarkup(
              tr.mapping.map(pos),
              undefined,
              mergeTableCellAttrs(node, {
                textDirection: direction ?? undefined,
              }),
            );
          }
          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    function toggleNoWrap(): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr;
          const cells = getTargetCellPositions(state);
          for (const { pos, node } of cells) {
            const attrs = expectTableCellAttrs(node);
            tr.setNodeMarkup(
              tr.mapping.map(pos),
              undefined,
              mergeTableCellAttrs(node, { noWrap: attrs.noWrap !== true }),
            );
          }
          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    function setRowHeight(
      height: number | null,
      rule?: "auto" | "atLeast" | "exact",
    ): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr;
          const { $from } = state.selection;

          for (let d = $from.depth; d > 0; d--) {
            const node = $from.node(d);
            if (node.type.name === "tableRow") {
              const pos = $from.before(d);
              tr.setNodeMarkup(
                pos,
                undefined,
                mergeTableRowAttrs(node, {
                  height: height ?? undefined,
                  heightRule: height !== null ? (rule ?? "atLeast") : undefined,
                }),
              );
              dispatch(tr.scrollIntoView());
              return true;
            }
          }
        }

        return true;
      };
    }

    function distributeColumns(): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table ||
          context.columnCount === undefined ||
          context.columnCount === 0
        ) {
          return false;
        }

        if (dispatch) {
          let tr = state.tr;
          const table = context.table;
          const colCount = context.columnCount;

          // Calculate total table width from existing column widths or use default
          const existingWidths = expectTableAttrs(table).columnWidths;
          const totalWidthTwips = existingWidths
            ? existingWidths.reduce((sum: number, w: number) => sum + w, 0)
            : 9360; // Default content width in twips
          const equalWidth = Math.floor(totalWidthTwips / colCount);

          // Update each cell in every row
          let rowPos = context.tablePos + 1;
          // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
          table.forEach((row) => {
            if (row.type.name === "tableRow") {
              let cellPos = rowPos + 1;
              // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
              row.forEach((cell) => {
                if (
                  cell.type.name === "tableCell" ||
                  cell.type.name === "tableHeader"
                ) {
                  tr = tr.setNodeMarkup(
                    cellPos,
                    undefined,
                    mergeTableCellAttrs(cell, {
                      width: equalWidth,
                      widthType: "dxa",
                      colwidth: null,
                    }),
                  );
                }
                cellPos += cell.nodeSize;
              });
            }
            rowPos += row.nodeSize;
          });

          // Update table-level column widths
          const newColumnWidths = Array.from(
            { length: colCount },
            () => equalWidth,
          );
          tr = tr.setNodeMarkup(
            context.tablePos,
            undefined,
            mergeTableAttrs(table, { columnWidths: newColumnWidths }),
          );

          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    function autoFitContents(): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          let tr = state.tr;
          const table = context.table;

          // Remove explicit widths from all cells
          let rowPos = context.tablePos + 1;
          // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
          table.forEach((row) => {
            if (row.type.name === "tableRow") {
              let cellPos = rowPos + 1;
              // oxlint-disable-next-line unicorn/no-array-for-each -- ProseMirror Node.forEach
              row.forEach((cell) => {
                if (
                  cell.type.name === "tableCell" ||
                  cell.type.name === "tableHeader"
                ) {
                  tr = tr.setNodeMarkup(
                    cellPos,
                    undefined,
                    mergeTableCellAttrs(cell, {
                      width: undefined,
                      widthType: undefined,
                      colwidth: null,
                    }),
                  );
                }
                cellPos += cell.nodeSize;
              });
            }
            rowPos += row.nodeSize;
          });

          // Remove table-level column widths and set auto width
          tr = tr.setNodeMarkup(
            context.tablePos,
            undefined,
            mergeTableAttrs(table, {
              columnWidths: undefined,
              width: undefined,
              widthType: "auto",
            }),
          );

          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    /**
     * Apply a table style to the current table.
     * Accepts pre-resolved style data (borders, shading per conditional type).
     */
    function applyTableStyle(styleData: TableStyleCommand): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          let tr = state.tr;
          const table = context.table;
          const tablePos = context.tablePos;
          const totalRows = table.childCount;
          const look = styleData.look ?? {
            firstRow: true,
            lastRow: false,
            noHBand: false,
            noVBand: true,
          };
          const conditionals = styleData.conditionals ?? {};
          const tableBorders = styleData.tableBorders;

          // Update table node attrs with the styleId and the `w:tblLook` the
          // style asks for. The style selects those regions, so
          // leaving the look unstated would save a document whose conditional
          // formatting Word then resolves differently from what was on screen.
          // Each region is stated explicitly, including the ones this style
          // turns off; `w:val` stays as the author wrote it, because the
          // attribute form is what a reader resolves first and re-encoding the
          // bitmask would rewrite bits folio does not model.
          tr = tr.setNodeMarkup(
            tablePos,
            undefined,
            mergeTableAttrs(table, {
              styleId: styleData.styleId,
              look: setTableLookFlags({
                look: expectTableAttrs(table).look,
                flags: {
                  firstRow: look.firstRow === true,
                  lastRow: look.lastRow === true,
                  firstColumn: look.firstCol === true,
                  lastColumn: look.lastCol === true,
                  noHBand: look.noHBand === true,
                  noVBand: look.noVBand === true,
                },
              }),
            }),
          );

          // The canonical projection resolves document styles after the edit.
          // Painting the preview here would turn it into direct cell formatting.
          if (
            getDocumentStyleResolver(state)?.getStyle(styleData.styleId)
              ?.type === "table"
          ) {
            dispatch(tr.scrollIntoView());
            return true;
          }

          // Presets without a document style carry their own cell formatting.
          let dataRowIndex = 0;
          let rowOffset = tablePos + 1; // Skip table open tag

          for (let rowIdx = 0; rowIdx < totalRows; rowIdx++) {
            const row = table.child(rowIdx);
            const isFirstRow = rowIdx === 0 && !!look.firstRow;
            const isLastRow = rowIdx === totalRows - 1 && !!look.lastRow;
            const bandingEnabled = look.noHBand !== true;
            const totalCols = row.childCount;

            // Determine row-level conditional type
            let condType: string | undefined;
            if (isFirstRow) {
              condType = "firstRow";
            } else if (isLastRow) {
              condType = "lastRow";
            } else if (bandingEnabled) {
              condType = dataRowIndex % 2 === 0 ? "band1Horz" : "band2Horz";
              dataRowIndex++;
            } else {
              dataRowIndex++;
            }

            let cellOffset = rowOffset + 1; // Skip row open tag

            for (let colIdx = 0; colIdx < totalCols; colIdx++) {
              const cell = row.child(colIdx);
              const cellPos = tr.mapping.map(cellOffset);

              // Determine cell-level conditional (column overrides can apply)
              let cellCondType = condType;
              const isFirstCol = colIdx === 0 && !!look.firstCol;
              const isLastCol = colIdx === totalCols - 1 && !!look.lastCol;

              // Corner cells take highest priority
              if (isFirstRow && isFirstCol && conditionals["nwCell"]) {
                cellCondType = "nwCell";
              } else if (isFirstRow && isLastCol && conditionals["neCell"]) {
                cellCondType = "neCell";
              } else if (isLastRow && isFirstCol && conditionals["swCell"]) {
                cellCondType = "swCell";
              } else if (isLastRow && isLastCol && conditionals["seCell"]) {
                cellCondType = "seCell";
              } else if (isFirstCol) {
                cellCondType = "firstCol";
              } else if (isLastCol) {
                cellCondType = "lastCol";
              }

              // Resolve conditional style for this cell
              const cond = cellCondType
                ? conditionals[cellCondType]
                : undefined;

              // Apply borders: conditional borders override table borders
              const cellBorders: TableCellBorders = {};
              const sides = ["top", "bottom", "left", "right"] as const;
              for (const side of sides) {
                if (cond?.borders && cond.borders[side] !== undefined) {
                  const border = cond.borders[side];
                  if (border) {
                    cellBorders[side] = border;
                  }
                } else if (tableBorders) {
                  // Map table-level border to cell: insideH for top/bottom between rows, insideV for left/right between cols
                  let border: BorderSpec | undefined;
                  if (
                    (side === "top" && rowIdx > 0) ||
                    (side === "bottom" && rowIdx < totalRows - 1)
                  ) {
                    border = tableBorders.insideH ?? tableBorders[side];
                  } else if (
                    (side === "left" && colIdx > 0) ||
                    (side === "right" && colIdx < totalCols - 1)
                  ) {
                    border = tableBorders.insideV ?? tableBorders[side];
                  } else {
                    border = tableBorders[side];
                  }
                  if (border) {
                    cellBorders[side] = border;
                  }
                }
              }

              tr = tr.setNodeMarkup(
                cellPos,
                undefined,
                mergeTableCellAttrs(cell, {
                  backgroundColor: cond?.backgroundColor,
                  borders:
                    Object.keys(cellBorders).length > 0
                      ? cellBorders
                      : undefined,
                }),
              );
              cellOffset += cell.nodeSize;
            }

            rowOffset += row.nodeSize;
          }

          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    function setTableProperties(props: TablePropertiesCommand): Command {
      return (state, dispatch) => {
        if (
          props.widthType !== undefined &&
          props.widthType !== null &&
          !isOneOf(props.widthType, TABLE_WIDTH_TYPE_VALUES)
        ) {
          return false;
        }

        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr;
          tr.setNodeMarkup(
            context.tablePos,
            undefined,
            mergeTableAttrs(context.table, {
              ...("width" in props ? { width: props.width ?? undefined } : {}),
              ...("widthType" in props
                ? { widthType: props.widthType ?? undefined }
                : {}),
              ...("justification" in props
                ? { justification: props.justification ?? undefined }
                : {}),
            }),
          );
          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    function toggleHeaderRow(): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr;
          const { $from } = state.selection;

          for (let d = $from.depth; d > 0; d--) {
            const node = $from.node(d);
            if (node.type.name === "tableRow") {
              const pos = $from.before(d);
              const attrs = expectTableRowAttrs(node);
              tr.setNodeMarkup(
                pos,
                undefined,
                mergeTableRowAttrs(node, { isHeader: attrs.isHeader !== true }),
              );
              dispatch(tr.scrollIntoView());
              return true;
            }
          }
        }

        return true;
      };
    }

    function setTableBorderColor(color: string): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr;
          const cells = getTargetCellPositions(state);
          const rgb = color.replace(/^#/u, "");
          const defaultBorder: BorderSpec = { style: "single", size: 4 };
          const { cellByPos, cellByRC } = buildTableGrid(
            context.table,
            context.tablePos,
          );

          const modified = new Map<number, TableCellAttrs>();
          const getAttrs = (p: number, n: PMNode) =>
            modified.get(p) ?? expectTableCellAttrs(n);
          const setAttrs = (p: number, a: TableCellAttrs) => modified.set(p, a);

          const adjacentMap: Record<
            TableCellBorderSide,
            { adjSide: TableCellBorderSide; dRow: number; dCol: number }
          > = {
            top: { adjSide: "bottom", dRow: -1, dCol: 0 },
            bottom: { adjSide: "top", dRow: 1, dCol: 0 },
            left: { adjSide: "right", dRow: 0, dCol: -1 },
            right: { adjSide: "left", dRow: 0, dCol: 1 },
          };

          for (const { pos, node } of cells) {
            const info = cellByPos.get(pos);
            const attrs = getAttrs(pos, node);
            const currentBorders = attrs.borders ?? {};
            const newBorders: TableCellBorders = {};

            for (const side of ["top", "bottom", "left", "right"] as const) {
              const borderVal: DeepReadonly<BorderSpec> = {
                ...defaultBorder,
                ...currentBorders[side],
                color: { rgb },
              };
              newBorders[side] = borderVal;

              // Sync adjacent cell's matching edge
              if (info) {
                const adj = adjacentMap[side];
                const adjColIdx =
                  side === "right"
                    ? info.colIdx + info.colspan
                    : info.colIdx + adj.dCol;
                const adjPos = cellByRC.get(
                  `${info.rowIdx + adj.dRow},${adjColIdx}`,
                );
                if (adjPos !== undefined) {
                  const adjInfo = cellByPos.get(adjPos);
                  if (!adjInfo) {
                    continue;
                  }
                  const adjAttrs = getAttrs(adjPos, adjInfo.node);
                  const adjBorders = adjAttrs.borders ?? {};
                  setAttrs(adjPos, {
                    ...adjAttrs,
                    borders: { ...adjBorders, [adj.adjSide]: borderVal },
                  });
                }
              }
            }
            setAttrs(pos, {
              ...attrs,
              borders: { ...currentBorders, ...newBorders },
            });
          }

          for (const [p, a] of modified) {
            tr.setNodeMarkup(tr.mapping.map(p), undefined, a);
          }
          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    function setTableBorderWidth(size: number): Command {
      return (state, dispatch) => {
        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr;
          const cells = getTargetCellPositions(state);
          const defaultBorder: BorderSpec = {
            style: "single",
            color: { rgb: "000000" },
          };
          const { cellByPos, cellByRC } = buildTableGrid(
            context.table,
            context.tablePos,
          );

          const modified = new Map<number, TableCellAttrs>();
          const getAttrs = (p: number, n: PMNode) =>
            modified.get(p) ?? expectTableCellAttrs(n);
          const setAttrs = (p: number, a: TableCellAttrs) => modified.set(p, a);

          const adjacentMap: Record<
            TableCellBorderSide,
            { adjSide: TableCellBorderSide; dRow: number; dCol: number }
          > = {
            top: { adjSide: "bottom", dRow: -1, dCol: 0 },
            bottom: { adjSide: "top", dRow: 1, dCol: 0 },
            left: { adjSide: "right", dRow: 0, dCol: -1 },
            right: { adjSide: "left", dRow: 0, dCol: 1 },
          };

          for (const { pos, node } of cells) {
            const info = cellByPos.get(pos);
            const attrs = getAttrs(pos, node);
            const currentBorders = attrs.borders ?? {};
            const newBorders: TableCellBorders = {};

            for (const side of ["top", "bottom", "left", "right"] as const) {
              const borderVal: DeepReadonly<BorderSpec> = {
                ...defaultBorder,
                ...currentBorders[side],
                size,
              };
              newBorders[side] = borderVal;

              // Sync adjacent cell's matching edge
              if (info) {
                const adj = adjacentMap[side];
                const adjColIdx =
                  side === "right"
                    ? info.colIdx + info.colspan
                    : info.colIdx + adj.dCol;
                const adjPos = cellByRC.get(
                  `${info.rowIdx + adj.dRow},${adjColIdx}`,
                );
                if (adjPos !== undefined) {
                  const adjInfo = cellByPos.get(adjPos);
                  if (!adjInfo) {
                    continue;
                  }
                  const adjAttrs = getAttrs(adjPos, adjInfo.node);
                  const adjBorders = adjAttrs.borders ?? {};
                  setAttrs(adjPos, {
                    ...adjAttrs,
                    borders: { ...adjBorders, [adj.adjSide]: borderVal },
                  });
                }
              }
            }
            setAttrs(pos, {
              ...attrs,
              borders: { ...currentBorders, ...newBorders },
            });
          }

          for (const [p, a] of modified) {
            tr.setNodeMarkup(tr.mapping.map(p), undefined, a);
          }
          dispatch(tr.scrollIntoView());
        }

        return true;
      };
    }

    function deleteTableIfSelected(): Command {
      return (state, dispatch) => {
        const selection = state.selection as CellSelection;
        const isCellSel =
          "$anchorCell" in selection &&
          typeof selection.forEachCell === "function";
        if (!isCellSel) {
          return false;
        }

        const context = getTableContext(state);
        if (
          !context.isInTable ||
          context.tablePos === undefined ||
          !context.table
        ) {
          return false;
        }

        let totalCells = 0;
        context.table.descendants((node) => {
          if (
            node.type.name === "tableCell" ||
            node.type.name === "tableHeader"
          ) {
            totalCells += 1;
          }
        });

        let selectedCells = 0;
        selection.forEachCell(() => {
          selectedCells += 1;
        });

        const isFullTable = totalCells > 0 && selectedCells >= totalCells;

        if (!isFullTable) {
          return false;
        }

        if (dispatch) {
          const tr = state.tr.delete(
            context.tablePos,
            context.tablePos + context.table.nodeSize,
          );
          dispatch(tr.scrollIntoView());
        }
        return true;
      };
    }

    function preventTableMergeAtGap(): Command {
      return (state) => {
        const { $from, empty } = state.selection;
        if (!empty) {
          return false;
        }

        const parent = $from.parent;
        if (parent.type.name !== "paragraph") {
          return false;
        }
        if (parent.textContent.length > 0) {
          return false;
        }

        const depth = $from.depth;
        if (depth < 1) {
          return false;
        }
        const container = $from.node(depth - 1);
        const index = $from.index(depth - 1);
        const before = index > 0 ? container.child(index - 1) : null;
        const after =
          index + 1 < container.childCount ? container.child(index + 1) : null;
        const beforeIsTable = before?.type.name === "table";
        const afterIsTable = after?.type.name === "table";
        if (beforeIsTable || afterIsTable) {
          // Keep the spacer paragraph adjacent to tables so they can't visually merge.
          return true;
        }

        return false;
      };
    }

    return {
      plugins: [
        new Plugin({
          props: {
            transformPasted: pastedSliceWithNewTableCells,
            handlePaste: (view, _event, slice) =>
              pasteTableCells(view.state, slice, view.dispatch),
          },
        }),
      ],
      keyboardShortcuts: {
        Backspace: chainCommands(
          deleteTableIfSelected(),
          preventTableMergeAtGap(),
        ),
        Delete: chainCommands(
          deleteTableIfSelected(),
          preventTableMergeAtGap(),
        ),
      },
      commands: {
        insertTable: (rows: number, cols: number) =>
          withCanonicalTableInsertion(insertTable(rows, cols)),
        addRowAbove: () => withCanonicalRowInsertion(addRowAbove, "above"),
        addRowBelow: () => withCanonicalRowInsertion(addRowBelow, "below"),
        deleteRow: () => withCanonicalRowDeletion(deleteRow),
        addColumnLeft: () =>
          withCanonicalColumnInsertion(addColumnLeft, "left"),
        addColumnRight: () =>
          withCanonicalColumnInsertion(addColumnRight, "right"),
        deleteColumn: () => withCanonicalColumnDeletion(deleteColumn),
        deleteTable: () => withCanonicalTableDeletion(deleteTable),
        selectTable: () => withCanonicalSelectionCommand(selectTable),
        selectRow: () => withCanonicalSelectionCommand(selectRow),
        selectColumn: () => withCanonicalSelectionCommand(selectColumn),
        mergeCells: () =>
          withCanonicalCellMerge(preserveOmittedGridSlots(pmMergeCells)),
        splitCell: () =>
          withCanonicalCellSplit(
            preserveOmittedGridSlots(preserveSourceCellIdentity(pmSplitCell)),
          ),
        setCellBorder: (
          side: "top" | "bottom" | "left" | "right" | "all",
          spec: TableCellBorderCommandSpec | null,
          clearOthers?: boolean,
        ) =>
          withCanonicalTableAttributeCommand(
            setCellBorder(side, spec, clearOthers),
          ),
        setTableBorders: (
          preset: BorderPreset,
          borderSpec?: TableBorderCommandSpec,
        ) =>
          withCanonicalTableAttributeCommand(
            setTableBorders(preset, borderSpec),
          ),
        setTableBorderPreset: (preset: TableBorderPreset) =>
          withCanonicalTableAttributeCommand(setTableBorderPreset(preset)),
        setCellVerticalAlign: (align: "top" | "center" | "bottom") =>
          withCanonicalTableAttributeCommand(setCellVerticalAlign(align)),
        setCellMargins: (margins: TableCellMarginsCommand) =>
          withCanonicalTableAttributeCommand(setCellMargins(margins)),
        setCellTextDirection: (direction: string | null) =>
          withCanonicalTableAttributeCommand(setCellTextDirection(direction)),
        toggleNoWrap: () => withCanonicalTableAttributeCommand(toggleNoWrap()),
        setRowHeight: (
          height: number | null,
          rule?: "auto" | "atLeast" | "exact",
        ) => withCanonicalTableAttributeCommand(setRowHeight(height, rule)),
        toggleHeaderRow: () =>
          withCanonicalTableAttributeCommand(toggleHeaderRow()),
        distributeColumns: () =>
          withCanonicalTableAttributeCommand(distributeColumns()),
        autoFitContents: () =>
          withCanonicalTableAttributeCommand(autoFitContents()),
        setTableProperties: (props: TablePropertiesCommand) =>
          withCanonicalTableAttributeCommand(setTableProperties(props)),
        applyTableStyle: (styleData: TableStyleCommand) =>
          withCanonicalTableAttributeCommand(applyTableStyle(styleData)),
        setCellFillColor: (color: string | null) =>
          withCanonicalTableAttributeCommand(setCellFillColor(color)),
        setTableBorderColor: (color: string) =>
          withCanonicalTableAttributeCommand(setTableBorderColor(color)),
        setTableBorderWidth: (size: number) =>
          withCanonicalTableAttributeCommand(setTableBorderWidth(size)),
        removeTableBorders: () =>
          withCanonicalTableAttributeCommand(setTableBorders("none")),
        setAllTableBorders: (borderSpec?: TableBorderCommandSpec) =>
          withCanonicalTableAttributeCommand(
            setTableBorders("all", borderSpec),
          ),
        setOutsideTableBorders: (borderSpec?: TableBorderCommandSpec) =>
          withCanonicalTableAttributeCommand(
            setTableBorders("outside", borderSpec),
          ),
        setInsideTableBorders: (borderSpec?: TableBorderCommandSpec) =>
          withCanonicalTableAttributeCommand(
            setTableBorders("inside", borderSpec),
          ),
      },
    };
  },
});

// ============================================================================
// CONVENIENCE: all table extensions grouped
// ============================================================================

export function createTableExtensions(): AnyExtension[] {
  return [
    TableNodeExtension(),
    TableRowExtension(),
    TableCellExtension(),
    TableHeaderExtension(),
    TablePluginExtension(),
  ];
}

// Re-export for backward compat
export {
  getTableContext,
  isInTableCell as isInTable,
  goToNextCell,
  goToPrevCell,
};
