import { TaggedError, type TaggedErrorClass } from "better-result";

import {
  activeNestedTableRevisionHandoffs,
  gridColumnOf,
  gridSpanInColumns,
  MAX_TABLE_GRID_COLUMNS,
  MAX_WIDE_TABLE_GRID_SLOTS,
  PARSE_WARNING_CODES,
  tableColumnWidthFields,
  tableGridIsOversized,
  WORD_MAX_TABLE_COLUMNS,
} from "@stll/docx-core/model";

import type {
  BlockContent,
  BlockCustomXml,
  CellMargins,
  ConditionalFormatStyle,
  FloatingTableProperties,
  MediaFile,
  Paragraph,
  PositionedBookmarkMarker,
  PositionedMoveRangeMarker,
  PreservedBlock,
  PreservedChild,
  RelationshipMap,
  SdtProperties,
  Table,
  TableBorders,
  TableCell,
  TableCellBlock,
  TableCellBorders,
  TableCellFormatting,
  TableCellPropertyChange,
  TableCellStructuralChange,
  TableContentCarrier,
  TableCustomXmlWrapper,
  TableFormatting,
  TableGridChange,
  TableLook,
  TableMeasurement,
  TablePreservedMarkup,
  TablePropertyChange,
  TablePropertyExceptionChange,
  TablePropertyExceptionFormatting,
  TableRow,
  TableRowFormatting,
  TableRowPropertyChange,
  TableRowStructuralChange,
  TableWidthType,
  Theme,
} from "../types/document";
/**
 * Table Parser - Parse tables with full OOXML structure
 *
 * OOXML tables consist of:
 * - w:tbl - Table element
 * - w:tblPr - Table properties (width, borders, style)
 * - w:tblGrid - Column width definitions
 * - w:tr - Table rows
 * - w:trPr - Row properties (height, header)
 * - w:tc - Table cells
 * - w:tcPr - Cell properties (width, borders, merge)
 *
 * Cell merging:
 * - Horizontal: w:gridSpan (how many grid columns this cell spans)
 * - Vertical: w:vMerge (restart = start of merge, continue = continuation)
 *
 * OOXML Reference:
 * - w:tbl contains w:tblPr, w:tblGrid, and w:tr elements
 * - w:tr contains w:trPr and w:tc elements
 * - w:tc contains w:tcPr and content (paragraphs, tables)
 */
import type { DeepReadonly } from "../types/documentModel";
import {
  attributeRemainder,
  NO_MODELLED_ATTRIBUTES,
} from "./attributeRemainder";
import { blockCustomXmlShell } from "./blockCustomXmlShell";
import { parseBookmarkEnd, parseBookmarkStart } from "./bookmarkParser";
import { parseBorderSpec } from "./borderParser";
import {
  CAPTURE,
  capturesDeclaredChild,
  type ChildHandlers,
  type ChildReader,
  dispatchChildrenWithContext,
  keptUnless,
  type OwnedElsewhere,
  ownedElsewhere,
  sequencePositions,
  withPreservedChildren,
} from "./containerChildren";
import { withCustomXmlMarkupRevisions } from "./customXmlMarkupRevisions";
import {
  BLOCK_COMMENT_RANGE_MARKER_HANDLERS,
  BLOCK_MOVE_RANGE_MARKER_HANDLERS,
  parseNativeMoveRange,
} from "./markupRangeMarker";
import type { NumberingMap } from "./numberingParser";
import { parseParagraph } from "./paragraphParser";
import { enrichParagraphTextBoxes } from "./paragraphTextBoxEnrichment";
import type { ParseContext } from "./parseContext";
import {
  FloatingTableXSpecSchema,
  FloatingTableYSpecSchema,
  narrowEnum,
  TableAlignmentSchema,
  TableRowHeightRuleSchema,
  TextDirectionSchema,
} from "./parserEnums";
import { type PreviewLedger, standalonePreviewLedger } from "./previewBudget";
import { parseTableGeometryChange } from "./reviewResolutionProvenance";
import { captureSdtSiblingMarkers, parseSdtProperties } from "./sdtProperties";
import { parseShading } from "./shadingParser";
import { findChildAnySpelling } from "./strictNames";
import type { StyleMap } from "./styleParser";
import { liveGridColumnCount, modelTableGrid } from "./tableGridXml";
import { TABLE_LOOK_FLAGS } from "./tableLook";
import {
  isEmptyRowPropertiesAttribute,
  retainsEmptyRowProperties,
} from "./tableRowPropertyPresence";
import {
  parsePropertyChangeInfo,
  parseTrackedChangeInfo,
} from "./trackedChangeInfo";
import {
  percentageSpelling,
  transitionalSlotEncoding,
} from "./transitionalSpelling";
import { readUnnamedParagraphId } from "./unnamedParagraphIds";
import { captureVerbatimXml } from "./verbatimCapture";
import {
  cloneElement,
  findChild,
  findChildren,
  findWordprocessingChild,
  getAttribute,
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  mergeXmlnsDeclarations,
  parseBooleanElement,
  parseNumericAttribute,
  parseOnOffAttribute,
  parseTableMeasurementValue,
  selectAlternateContentBranch,
  WORDPROCESSINGML_NAMESPACE_URIS,
} from "./xmlParser";
import type { XmlElement } from "./xmlParser";

// ============================================================================
// TABLE MEASUREMENT PARSING
// ============================================================================

/**
 * Parse a table measurement (width, height, etc.)
 *
 * @param element - Element with w:w and w:type attributes
 * @returns Parsed measurement or undefined
 */
export function parseTableMeasurement(
  element: XmlElement | null,
): TableMeasurement | undefined {
  if (!element) {
    return undefined;
  }

  const declared = getAttribute(element, "w", "type");
  const declaredType: TableWidthType | undefined =
    declared === "auto" ||
    declared === "dxa" ||
    declared === "nil" ||
    declared === "pct"
      ? declared
      : undefined;

  const type = tableWidthType(element, declaredType);

  return { value: parseTableMeasurementValue(element, type) ?? 0, type };
}

/**
 * What unit `w:w` counts in.
 *
 * `w:type` is optional on `CT_TblWidth` and the schema gives it no default, so
 * reading an absent one as `dxa` turned `w:w="50%"` into 50 twips: a
 * full-width table became a hairline. `w:w` is `ST_MeasurementOrPercent`, so a
 * value spelled with a `%` is a percentage whatever `w:type` says — the
 * spelling carries its own unit, and no number of twips is ever written that
 * way. `auto` and `nil` are left alone: neither reads `w:w` as a width at all.
 */
const tableWidthType = (
  element: XmlElement,
  declared: TableWidthType | undefined,
): TableWidthType => {
  if (declared === "auto" || declared === "nil") {
    return declared;
  }
  const raw = getAttribute(element, "w", "w");
  const spelledAsPercent =
    raw !== null && percentageSpelling(raw) !== undefined;
  const slotTakesPercent =
    transitionalSlotEncoding(
      element.namespaceUri,
      getLocalName(element.name),
      "w",
    )?.percent !== undefined;
  if (spelledAsPercent && slotTakesPercent) {
    return "pct";
  }
  return declared ?? "dxa";
};

/**
 * Parse width from an element (shorthand for common case)
 */
function parseWidth(element: XmlElement | null): TableMeasurement | undefined {
  return parseTableMeasurement(element);
}

// ============================================================================
// BORDER PARSING
// ============================================================================

/**
 * Parse a single border specification
 *
 * @param element - Border element (w:top, w:bottom, etc.)
 * @returns Parsed border or undefined
 */

/**
 * Parse table borders (w:tblBorders or w:tcBorders)
 *
 * @param bordersElement - The borders container element
 * @returns Parsed borders or undefined
 */
export function parseTableBorders(
  bordersElement: XmlElement | null,
): TableBorders | undefined {
  if (!bordersElement) {
    return undefined;
  }

  const borders: TableBorders = {};

  const top = parseBorderSpec(findChild(bordersElement, "w", "top"));
  if (top) {
    borders.top = top;
  }

  const bottom = parseBorderSpec(findChild(bordersElement, "w", "bottom"));
  if (bottom) {
    borders.bottom = bottom;
  }

  const left = parseBorderSpec(
    findChildAnySpelling(bordersElement, "CT_Border left"),
  );
  if (left) {
    borders.left = left;
  }

  const right = parseBorderSpec(
    findChildAnySpelling(bordersElement, "CT_Border right"),
  );
  if (right) {
    borders.right = right;
  }

  const insideH = parseBorderSpec(findChild(bordersElement, "w", "insideH"));
  if (insideH) {
    borders.insideH = insideH;
  }

  const insideV = parseBorderSpec(findChild(bordersElement, "w", "insideV"));
  if (insideV) {
    borders.insideV = insideV;
  }

  // Return undefined if no borders were parsed
  if (Object.keys(borders).length === 0) {
    return undefined;
  }

  return borders;
}

/** Parse cell-only diagonal borders in addition to the shared table sides. */
function parseTableCellBorders(
  bordersElement: XmlElement | null,
): TableCellBorders | undefined {
  if (!bordersElement) {
    return undefined;
  }

  const borders: TableCellBorders = { ...parseTableBorders(bordersElement) };
  const topLeftToBottomRight = parseBorderSpec(
    findChild(bordersElement, "w", "tl2br"),
  );
  if (topLeftToBottomRight) {
    borders.topLeftToBottomRight = topLeftToBottomRight;
  }

  const topRightToBottomLeft = parseBorderSpec(
    findChild(bordersElement, "w", "tr2bl"),
  );
  if (topRightToBottomLeft) {
    borders.topRightToBottomLeft = topRightToBottomLeft;
  }

  return Object.keys(borders).length > 0 ? borders : undefined;
}

// ============================================================================
// CELL MARGINS PARSING
// ============================================================================

/**
 * Parse cell margins (w:tblCellMar or w:tcMar)
 *
 * @param marginsElement - The margins container element
 * @returns Parsed margins or undefined
 */
export function parseCellMargins(
  marginsElement: XmlElement | null,
): CellMargins | undefined {
  if (!marginsElement) {
    return undefined;
  }

  const margins: CellMargins = {};

  const top = parseWidth(findChild(marginsElement, "w", "top"));
  if (top) {
    margins.top = top;
  }

  const bottom = parseWidth(findChild(marginsElement, "w", "bottom"));
  if (bottom) {
    margins.bottom = bottom;
  }

  const left = parseWidth(
    findChildAnySpelling(marginsElement, "CT_TblWidth left"),
  );
  if (left) {
    margins.left = left;
  }

  const right = parseWidth(
    findChildAnySpelling(marginsElement, "CT_TblWidth right"),
  );
  if (right) {
    margins.right = right;
  }

  if (Object.keys(margins).length === 0) {
    return undefined;
  }

  return margins;
}

// ============================================================================
// SHADING PARSING
// ============================================================================

// ============================================================================
// TABLE LOOK PARSING
// ============================================================================

/**
 * Read a `w:tblLook` (the only reader; `styleParser` calls this one).
 *
 * What the author wrote, and nothing more: `w:val` verbatim and each flag as
 * stated, absent, `false` or `true`. Folding `w:val`'s bits into the flags here
 * would forget which of the two the document said, and writing the result back
 * would invent attributes the author never had. `resolveTableLook` owns the
 * other direction.
 *
 * @param lookElement - The w:tblLook element
 * @returns Parsed table look or undefined
 */
export function parseTableLook(
  lookElement: XmlElement | null,
): TableLook | undefined {
  if (!lookElement) {
    return undefined;
  }

  const look: TableLook = {};

  const val = getAttribute(lookElement, "w", "val");
  if (val !== null && val !== "") {
    look.val = val;
  }

  for (const flag of TABLE_LOOK_FLAGS) {
    const stated = parseOnOffAttribute(lookElement, "w", flag);
    if (stated !== undefined) {
      look[flag] = stated;
    }
  }

  if (Object.keys(look).length === 0) {
    return undefined;
  }

  return look;
}

// ============================================================================
// FLOATING TABLE PROPERTIES
// ============================================================================

/**
 * Parse floating table properties (w:tblpPr)
 *
 * @param tblpPrElement - The w:tblpPr element
 * @returns Parsed floating properties or undefined
 */
export function parseFloatingTableProperties(
  tblpPrElement: XmlElement | null,
): FloatingTableProperties | undefined {
  if (!tblpPrElement) {
    return undefined;
  }

  const floating: FloatingTableProperties = {};

  // Horizontal anchor
  const horzAnchor = getAttribute(tblpPrElement, "w", "horzAnchor");
  if (
    horzAnchor === "margin" ||
    horzAnchor === "page" ||
    horzAnchor === "text"
  ) {
    floating.horzAnchor = horzAnchor;
  }

  // Vertical anchor
  const vertAnchor = getAttribute(tblpPrElement, "w", "vertAnchor");
  if (
    vertAnchor === "margin" ||
    vertAnchor === "page" ||
    vertAnchor === "text"
  ) {
    floating.vertAnchor = vertAnchor;
  }

  // Horizontal position
  const tblpX = parseNumericAttribute(tblpPrElement, "w", "tblpX");
  if (tblpX !== undefined) {
    floating.tblpX = tblpX;
  }

  const tblpXSpec = narrowEnum(
    getAttribute(tblpPrElement, "w", "tblpXSpec"),
    FloatingTableXSpecSchema,
  );
  if (tblpXSpec) {
    floating.tblpXSpec = tblpXSpec;
  }

  // Vertical position
  const tblpY = parseNumericAttribute(tblpPrElement, "w", "tblpY");
  if (tblpY !== undefined) {
    floating.tblpY = tblpY;
  }

  const tblpYSpec = narrowEnum(
    getAttribute(tblpPrElement, "w", "tblpYSpec"),
    FloatingTableYSpecSchema,
  );
  if (tblpYSpec) {
    floating.tblpYSpec = tblpYSpec;
  }

  // Distance from text
  const topFromText = parseNumericAttribute(tblpPrElement, "w", "topFromText");
  if (topFromText !== undefined) {
    floating.topFromText = topFromText;
  }

  const bottomFromText = parseNumericAttribute(
    tblpPrElement,
    "w",
    "bottomFromText",
  );
  if (bottomFromText !== undefined) {
    floating.bottomFromText = bottomFromText;
  }

  const leftFromText = parseNumericAttribute(
    tblpPrElement,
    "w",
    "leftFromText",
  );
  if (leftFromText !== undefined) {
    floating.leftFromText = leftFromText;
  }

  const rightFromText = parseNumericAttribute(
    tblpPrElement,
    "w",
    "rightFromText",
  );
  if (rightFromText !== undefined) {
    floating.rightFromText = rightFromText;
  }

  if (Object.keys(floating).length === 0) {
    return undefined;
  }

  return floating;
}

// ============================================================================
// TABLE PROPERTIES PARSING (w:tblPr)
// ============================================================================

/**
 * Parse table properties (w:tblPr)
 *
 * @param tblPrElement - The w:tblPr element
 * @returns Parsed table formatting
 */
/**
 * Children of a property element that record a revision rather than a
 * property. They are parsed into records of their own and written back from
 * those, so the capture leaves them out: a capture that kept them would put a
 * resolved revision back into the document after it was accepted.
 */
const REVISION_PROPERTY_CHILDREN: ReadonlySet<string> = new Set([
  "tblPrChange",
  "tblPrExChange",
  "trPrChange",
  "tcPrChange",
  "ins",
  "del",
  "cellIns",
  "cellDel",
  "cellMerge",
]);

/**
 * The property element a formatting object was parsed from, kept beside the
 * typed values so a save that did not touch them writes the element back
 * exactly as it arrived.
 */
const withSourceXml = <TFormatting extends { sourceXml?: string }>(
  formatting: TFormatting,
  element: XmlElement,
): TFormatting => ({
  ...formatting,
  sourceXml: captureVerbatimXml(
    cloneElement(element, {
      elements: (element.elements ?? []).filter(
        (child) => !REVISION_PROPERTY_CHILDREN.has(getLocalName(child.name)),
      ),
    }),
  ),
});

/** Row and cell properties have no modelled attributes, in a table or a style. */
export const tablePropertyAttributes = (element: XmlElement) => {
  const preservedAttributes = attributeRemainder({
    element,
    modelled: NO_MODELLED_ATTRIBUTES,
  });
  return preservedAttributes === undefined ? {} : { preservedAttributes };
};

/**
 * The nine children `w:tblPr` and `w:tblPrEx` both declare, read once.
 *
 * `CT_TblPrEx` is the middle of `CT_TblPrBase`: the same elements, declared in
 * the same order, without the ones that describe the table as a whole. Two
 * handler maps over the same names would be two answers to the same question,
 * and the one folio would notice is the day they stop agreeing.
 */
const SHARED_TABLE_PROPERTY_HANDLERS = {
  tblW: (child, formatting) => {
    const width = parseWidth(child);
    if (width) {
      formatting.width = width;
    }
    return keptUnless(width !== undefined);
  },
  jc: (child, formatting) => {
    const justification = narrowEnum(
      getAttribute(child, "w", "val"),
      TableAlignmentSchema,
    );
    if (justification !== undefined) {
      formatting.justification = justification;
    }
    return keptUnless(justification !== undefined);
  },
  tblCellSpacing: (child, formatting) => {
    const cellSpacing = parseWidth(child);
    if (cellSpacing) {
      formatting.cellSpacing = cellSpacing;
    }
    return keptUnless(cellSpacing !== undefined);
  },
  tblInd: (child, formatting) => {
    const indent = parseWidth(child);
    if (indent) {
      formatting.indent = indent;
    }
    return keptUnless(indent !== undefined);
  },
  tblBorders: (child, formatting) => {
    const borders = parseTableBorders(child);
    if (borders) {
      formatting.borders = borders;
    }
    return keptUnless(borders !== undefined);
  },
  shd: (child, formatting) => {
    const shading = parseShading(child);
    if (shading) {
      formatting.shading = shading;
    }
    return keptUnless(shading !== undefined);
  },
  tblLayout: (child, formatting) => {
    const layout = getAttribute(child, "w", "type");
    if (layout === "fixed" || layout === "autofit") {
      formatting.layout = layout;
      return undefined;
    }
    return CAPTURE;
  },
  tblCellMar: (child, formatting) => {
    const cellMargins = parseCellMargins(child);
    if (cellMargins) {
      formatting.cellMargins = cellMargins;
    }
    return keptUnless(cellMargins !== undefined);
  },
  tblLook: (child, formatting) => {
    const look = parseTableLook(child);
    if (look) {
      formatting.look = look;
    }
    return keptUnless(look !== undefined);
  },
} as const satisfies Omit<
  ChildHandlers<"table-property-exceptions", TablePropertyExceptionFormatting>,
  "tblPrExChange"
>;

/**
 * The children the table walks skip, and the reader that takes each instead.
 *
 * Every one of them is read off its container element before the child walk
 * runs, so capturing it here as well would write it twice. The claims are at
 * module scope, not inside the parsers, so they are registered when the module
 * loads rather than the first time a table is parsed; `ownedElsewhere` is the
 * only way to make one, which is what keeps the set complete.
 */
const TABLE_PROPERTY_CHANGE_OWNER = ownedElsewhere({
  container: "table-properties",
  child: "tblPrChange",
  // A revision, not a property: `parseTablePropertyChanges` reads it into
  // `Table.propertyChanges` and the serializer writes it back from there.
  reader: "tableParser#parseTable",
});

const TABLE_PROPERTY_EXCEPTION_CHANGE_OWNER = ownedElsewhere({
  container: "table-property-exceptions",
  child: "tblPrExChange",
  reader: "tableParser#parseTableRow",
});

const CELL_PROPERTIES_OWNER = ownedElsewhere({
  container: "block-content",
  child: "tcPr",
  reader: "tableParser#parseTableCell",
});

/**
 * The revisions a row's and a cell's property set carry.
 *
 * Each is read off the property element before its child walk runs, into
 * `TableRow.structuralChange` / `propertyChanges` and the cell's equivalents,
 * and written back from there. Capturing one here as well would write it twice,
 * and worse: a capture replays a resolved revision into the document after a
 * reviewer accepted it.
 */
const ROW_INSERTION_OWNER = ownedElsewhere({
  container: "row-properties",
  child: "ins",
  reader: "tableParser#parseTableRow",
});

const ROW_DELETION_OWNER = ownedElsewhere({
  container: "row-properties",
  child: "del",
  reader: "tableParser#parseTableRow",
});

const ROW_PROPERTY_CHANGE_OWNER = ownedElsewhere({
  container: "row-properties",
  child: "trPrChange",
  reader: "tableParser#parseTableRow",
});

const CELL_INSERTION_OWNER = ownedElsewhere({
  container: "cell-properties",
  child: "cellIns",
  reader: "tableParser#parseTableCell",
});

const CELL_DELETION_OWNER = ownedElsewhere({
  container: "cell-properties",
  child: "cellDel",
  reader: "tableParser#parseTableCell",
});

const CELL_MERGE_OWNER = ownedElsewhere({
  container: "cell-properties",
  child: "cellMerge",
  reader: "tableParser#parseTableCell",
});

const CELL_PROPERTY_CHANGE_OWNER = ownedElsewhere({
  container: "cell-properties",
  child: "tcPrChange",
  reader: "tableParser#parseTableCell",
});

const ROW_CHILD_OWNERS = {
  trPr: ownedElsewhere({
    container: "row-content",
    child: "trPr",
    reader: "tableParser#parseTableRowProperties",
  }),
  tblPrEx: ownedElsewhere({
    container: "row-content",
    child: "tblPrEx",
    reader: "tableParser#parseTablePropertyExceptions",
  }),
};

const TABLE_CHILD_OWNERS = {
  tblPr: ownedElsewhere({
    container: "table-content",
    child: "tblPr",
    reader: "tableParser#parseTableProperties",
  }),
  tblGrid: ownedElsewhere({
    container: "table-content",
    child: "tblGrid",
    reader: "tableParser#parseTableGrid",
  }),
};

const TABLE_PROPERTY_HANDLERS = {
  ...SHARED_TABLE_PROPERTY_HANDLERS,
  tblStyle: (child, formatting) => {
    const styleId = getAttribute(child, "w", "val");
    if (styleId) {
      formatting.styleId = styleId;
    }
    return keptUnless(Boolean(styleId));
  },
  tblpPr: (child, formatting) => {
    const floating = parseFloatingTableProperties(child);
    if (floating) {
      formatting.floating = floating;
    }
    return keptUnless(floating !== undefined);
  },
  tblOverlap: (child, formatting) => {
    const overlap = getAttribute(child, "w", "val");
    if (overlap === "never" || overlap === "overlap") {
      formatting.overlap = overlap;
      return undefined;
    }
    return CAPTURE;
  },
  // `CT_OnOff` with no `w:val` is the value `on`, so an empty element states
  // something and the tri-state reader keeps it.
  bidiVisual: (child, formatting) => {
    formatting.bidi = parseBooleanElement(child);
  },
  tblStyleRowBandSize: (child, formatting) => {
    const size = parseNumericAttribute(child, "w", "val");
    if (size !== undefined) {
      formatting.rowBandSize = size;
    }
    return keptUnless(size !== undefined);
  },
  tblStyleColBandSize: (child, formatting) => {
    const size = parseNumericAttribute(child, "w", "val");
    if (size !== undefined) {
      formatting.columnBandSize = size;
    }
    return keptUnless(size !== undefined);
  },
  tblCaption: (child, formatting) => {
    const caption = getAttribute(child, "w", "val");
    if (caption !== null) {
      formatting.caption = caption;
    }
    return keptUnless(caption !== null);
  },
  tblDescription: (child, formatting) => {
    const description = getAttribute(child, "w", "val");
    if (description !== null) {
      formatting.description = description;
    }
    return keptUnless(description !== null);
  },
  tblPrChange: TABLE_PROPERTY_CHANGE_OWNER,
} as const satisfies ChildHandlers<"table-properties", TableFormatting>;

export function parseTableProperties(
  tblPrElement: XmlElement | null,
): TableFormatting | undefined {
  if (!tblPrElement) {
    return undefined;
  }

  const formatting: TableFormatting = {};

  const preserved = dispatchChildrenWithContext({
    element: tblPrElement,
    container: "table-properties",
    handlers: TABLE_PROPERTY_HANDLERS,
    capturePosition: sequencePositions("table-properties", tblPrElement),
    context: formatting,
  });
  if (preserved) {
    formatting.preserved = preserved;
  }

  if (Object.keys(formatting).length === 0) {
    return undefined;
  }

  return withSourceXml(formatting, tblPrElement);
}

/**
 * A revision is the author, the date and the id; the snapshot may be empty.
 *
 * `<w:tblPrChange …><w:tblPr/></w:tblPrChange>` on a table that states no
 * properties of its own records that a reviewer changed the table's
 * properties from nothing to nothing — an accepted style change, most often.
 * Dropping it because neither snapshot carried a typed value threw the
 * revision away, and with it the reviewer's ability to accept or reject.
 * `w:pPrChange` and `w:rPrChange` never did this.
 */
function parseTablePropertyChanges(
  tblPrElement: XmlElement | null,
  currentFormatting: TableFormatting | undefined,
): TablePropertyChange[] | undefined {
  if (!tblPrElement) {
    return undefined;
  }

  const changes = findChildren(tblPrElement, "w", "tblPrChange").map(
    (changeElement): TablePropertyChange => {
      const previousTblPr = findChild(changeElement, "w", "tblPr");
      const change: TablePropertyChange = {
        type: "tablePropertyChange",
        info: parsePropertyChangeInfo(changeElement),
      };
      const prev = parseTableProperties(previousTblPr);
      if (prev !== undefined) {
        change.previousFormatting = prev;
      }
      if (currentFormatting !== undefined) {
        change.currentFormatting = currentFormatting;
      }
      return change;
    },
  );

  return changes.length > 0 ? changes : undefined;
}

const TABLE_PROPERTY_EXCEPTION_HANDLERS = {
  ...SHARED_TABLE_PROPERTY_HANDLERS,
  tblPrExChange: TABLE_PROPERTY_EXCEPTION_CHANGE_OWNER,
} as const satisfies ChildHandlers<
  "table-property-exceptions",
  TablePropertyExceptionFormatting
>;

/**
 * Parse a row's table property exceptions (`w:tblPrEx`).
 *
 * The nine children are the table's own, read by the same handlers, so an
 * exception and the property it overrides can never be read into two different
 * shapes. `w:tblPrExChange` is a revision rather than a property and is read by
 * {@link parseTablePropertyExceptionChanges}.
 */
export function parseTablePropertyExceptions(
  tblPrExElement: XmlElement | null,
): TablePropertyExceptionFormatting | undefined {
  if (!tblPrExElement) {
    return undefined;
  }

  const formatting: TablePropertyExceptionFormatting = {};

  const preserved = dispatchChildrenWithContext({
    element: tblPrExElement,
    container: "table-property-exceptions",
    handlers: TABLE_PROPERTY_EXCEPTION_HANDLERS,
    capturePosition: sequencePositions(
      "table-property-exceptions",
      tblPrExElement,
    ),
    context: formatting,
  });
  if (preserved) {
    formatting.preserved = preserved;
  }

  // No empty-record guard, unlike the table's own properties: `w:tblPr` is
  // required on a `w:tbl` and written back whatever the model holds, while
  // `w:tblPrEx` is optional, so its presence is itself the value. Returning
  // `undefined` for `<w:tblPrEx/>` deleted the element, and a row that
  // overrides the table's properties with nothing is not a row that does not
  // override them.
  return withSourceXml(formatting, tblPrExElement);
}

/** `w:tblPrExChange`, read the way `w:tblPrChange` is. */
function parseTablePropertyExceptionChanges(
  tblPrExElement: XmlElement | null,
  currentFormatting: TablePropertyExceptionFormatting | undefined,
): TablePropertyExceptionChange[] | undefined {
  if (!tblPrExElement) {
    return undefined;
  }

  const changes = findChildren(tblPrExElement, "w", "tblPrExChange").map(
    (changeElement): TablePropertyExceptionChange => {
      const change: TablePropertyExceptionChange = {
        type: "tablePropertyExceptionChange",
        info: parsePropertyChangeInfo(changeElement),
      };
      const prev = parseTablePropertyExceptions(
        findChild(changeElement, "w", "tblPrEx"),
      );
      if (prev !== undefined) {
        change.previousFormatting = prev;
      }
      if (currentFormatting !== undefined) {
        change.currentFormatting = currentFormatting;
      }
      return change;
    },
  );

  return changes.length > 0 ? changes : undefined;
}

function parseTableRowPropertyChanges(
  trPrElement: XmlElement | null,
  currentFormatting: TableRowFormatting | undefined,
): TableRowPropertyChange[] | undefined {
  if (!trPrElement) {
    return undefined;
  }

  const changes = findChildren(trPrElement, "w", "trPrChange").map(
    (changeElement): TableRowPropertyChange => {
      const previousTrPr = findChild(changeElement, "w", "trPr");
      const change: TableRowPropertyChange = {
        type: "tableRowPropertyChange",
        info: parsePropertyChangeInfo(changeElement),
      };
      const prev = parseTableRowProperties(previousTrPr);
      if (prev !== undefined) {
        change.previousFormatting = prev;
      }
      if (currentFormatting !== undefined) {
        change.currentFormatting = currentFormatting;
      }
      return change;
    },
  );

  return changes.length > 0 ? changes : undefined;
}

function parseTableCellPropertyChanges(
  tcPrElement: XmlElement | null,
  currentFormatting: TableCellFormatting | undefined,
): TableCellPropertyChange[] | undefined {
  if (!tcPrElement) {
    return undefined;
  }

  const changes = findChildren(tcPrElement, "w", "tcPrChange").map(
    (changeElement): TableCellPropertyChange => {
      const previousTcPr = findChild(changeElement, "w", "tcPr");
      const change: TableCellPropertyChange = {
        type: "tableCellPropertyChange",
        info: parsePropertyChangeInfo(changeElement),
      };
      const prev = parseTableCellProperties(previousTcPr);
      if (prev !== undefined) {
        change.previousFormatting = prev;
      }
      // `CT_TcPrInner` declares the cell's structural revision, so a snapshot
      // may state one; it belongs to the snapshot rather than to the cell.
      const previousStructuralChange =
        parseTableCellStructuralChange(previousTcPr);
      if (previousStructuralChange !== undefined) {
        change.previousStructuralChange = previousStructuralChange;
      }
      if (currentFormatting !== undefined) {
        change.currentFormatting = currentFormatting;
      }
      return change;
    },
  );

  return changes.length > 0 ? changes : undefined;
}

function parseTableRowStructuralChange(
  trPrElement: XmlElement | null,
): TableRowStructuralChange | undefined {
  if (!trPrElement) {
    return undefined;
  }

  const insertion = findChild(trPrElement, "w", "ins");
  if (insertion) {
    return {
      type: "tableRowInsertion",
      info: parseTrackedChangeInfo(insertion),
    };
  }

  const deletion = findChild(trPrElement, "w", "del");
  if (deletion) {
    return {
      type: "tableRowDeletion",
      info: parseTrackedChangeInfo(deletion),
    };
  }

  return undefined;
}

function parseTableCellStructuralChange(
  tcPrElement: XmlElement | null,
): TableCellStructuralChange | undefined {
  if (!tcPrElement) {
    return undefined;
  }

  const insertion = findChild(tcPrElement, "w", "cellIns");
  if (insertion) {
    return {
      type: "tableCellInsertion",
      info: parseTrackedChangeInfo(insertion),
    };
  }

  const deletion = findChild(tcPrElement, "w", "cellDel");
  if (deletion) {
    return {
      type: "tableCellDeletion",
      info: parseTrackedChangeInfo(deletion),
    };
  }

  const merge = findChild(tcPrElement, "w", "cellMerge");
  if (merge) {
    const verticalMerge = parseTableCellVerticalMergeRevisionValue(
      getAttribute(merge, "w", "vMerge"),
    );
    const verticalMergeOriginal = parseTableCellVerticalMergeRevisionValue(
      getAttribute(merge, "w", "vMergeOrig"),
    );
    return {
      type: "tableCellMerge",
      info: parseTrackedChangeInfo(merge),
      ...(verticalMerge !== undefined ? { verticalMerge } : {}),
      ...(verticalMergeOriginal !== undefined ? { verticalMergeOriginal } : {}),
    };
  }

  return undefined;
}

function parseTableCellVerticalMergeRevisionValue(
  value: string | null | undefined,
): "continue" | "rest" | undefined {
  if (value === "cont") {
    return "continue";
  }
  if (value === "rest") {
    return "rest";
  }
  return undefined;
}

export function isTableCellMergeRevisionValue(
  value: unknown,
): value is "continue" | "rest" {
  return value === "continue" || value === "rest";
}

export function isTableCellMergeRevisionContinuation(
  value: "continue" | "rest" | undefined,
): boolean {
  return value === "continue";
}

// ============================================================================
// TABLE ROW PROPERTIES PARSING (w:trPr)
// ============================================================================

const TableGridTooWideErrorBase: TaggedErrorClass<"TableGridTooWideError"> =
  TaggedError("TableGridTooWideError");

/**
 * A table needs more grid columns than {@link MAX_TABLE_GRID_COLUMNS}. The
 * read stops rather than narrowing the table: narrowed, an edit would write
 * back fewer columns than the source holds.
 */
class TableGridTooWideError extends TableGridTooWideErrorBase<{
  message: string;
}> {
  constructor() {
    super({
      message: `A table needs more than ${MAX_TABLE_GRID_COLUMNS} grid columns or, being wider than ${WORD_MAX_TABLE_COLUMNS} columns, more than ${MAX_WIDE_TABLE_GRID_SLOTS} slots (rows times the widest row). Split it into narrower tables to open the document.`,
    });
  }
}

/** A span or skipped-column count, refused past the widest grid folio reads. */
const gridColumnCountWithinLimit = (count: number): number => {
  if (count > MAX_TABLE_GRID_COLUMNS) throw new TableGridTooWideError();
  return count;
};

/** A row and its style state the same height and rule on one element. */
export const readTableRowHeight = (
  child: XmlElement,
  formatting: TableRowFormatting,
): typeof CAPTURE | undefined => {
  const value = parseNumericAttribute(child, "w", "val");
  if (value === undefined || value <= 0) return CAPTURE;
  formatting.height = { value, type: "dxa" };
  const rule = narrowEnum(
    getAttribute(child, "w", "hRule"),
    TableRowHeightRuleSchema,
  );
  if (rule) formatting.heightRule = rule;
  else delete formatting.heightRule;
  return undefined;
};

const ROW_PROPERTY_HANDLERS = {
  cnfStyle: (child, formatting) => {
    const conditionalFormat = parseConditionalFormatStyle(child);
    if (conditionalFormat) {
      formatting.conditionalFormat = conditionalFormat;
    }
    return keptUnless(conditionalFormat !== undefined);
  },
  // `w:divId` names an HTML `div` the row belonged to in a web page Word
  // round-tripped. Nothing in the editor has a place for it, so it travels
  // as markup.
  divId: CAPTURE,
  gridBefore: (child, formatting) => {
    const gridBefore = parseNumericAttribute(child, "w", "val");
    if (gridBefore !== undefined && gridBefore > 0) {
      formatting.gridBefore = gridColumnCountWithinLimit(gridBefore);
    }
    return keptUnless(gridBefore !== undefined && gridBefore > 0);
  },
  gridAfter: (child, formatting) => {
    const gridAfter = parseNumericAttribute(child, "w", "val");
    if (gridAfter !== undefined && gridAfter > 0) {
      formatting.gridAfter = gridColumnCountWithinLimit(gridAfter);
    }
    return keptUnless(gridAfter !== undefined && gridAfter > 0);
  },
  wBefore: (child, formatting) => {
    const widthBefore = parseTableMeasurement(child);
    if (widthBefore) {
      formatting.widthBefore = widthBefore;
    }
    return keptUnless(widthBefore !== undefined);
  },
  wAfter: (child, formatting) => {
    const widthAfter = parseTableMeasurement(child);
    if (widthAfter) {
      formatting.widthAfter = widthAfter;
    }
    return keptUnless(widthAfter !== undefined);
  },
  // `CT_OnOff` with no `w:val` is the value `on`, so an empty element states
  // something and the tri-state reader keeps an explicit off apart from an
  // absent element.
  cantSplit: (child, formatting) => {
    formatting.cantSplit = parseBooleanElement(child);
  },
  trHeight: readTableRowHeight,
  tblHeader: (child, formatting) => {
    formatting.header = parseBooleanElement(child);
  },
  // The cell spacing a row overrides. `TableRowFormatting` has no field for
  // it and `w:tblPrEx` is where a row states table geometry, so the element
  // travels as markup rather than being read into a shape nothing writes.
  tblCellSpacing: CAPTURE,
  jc: (child, formatting) => {
    const justification = narrowEnum(
      getAttribute(child, "w", "val"),
      TableAlignmentSchema,
    );
    if (justification !== undefined) {
      formatting.justification = justification;
    }
    return keptUnless(justification !== undefined);
  },
  hidden: (child, formatting) => {
    formatting.hidden = parseBooleanElement(child);
  },
  ins: ROW_INSERTION_OWNER,
  del: ROW_DELETION_OWNER,
  trPrChange: ROW_PROPERTY_CHANGE_OWNER,
} as const satisfies ChildHandlers<"row-properties", TableRowFormatting>;

/**
 * Parse table row properties (w:trPr)
 *
 * @param trPrElement - The w:trPr element
 * @returns Parsed row formatting
 */
export function parseTableRowProperties(
  trPrElement: XmlElement | null,
): TableRowFormatting | undefined {
  if (!trPrElement) {
    return undefined;
  }

  const formatting: TableRowFormatting = tablePropertyAttributes(trPrElement);

  const preserved = dispatchChildrenWithContext({
    element: trPrElement,
    container: "row-properties",
    handlers: ROW_PROPERTY_HANDLERS,
    capturePosition: sequencePositions("row-properties", trPrElement),
    context: formatting,
  });
  if (preserved) {
    formatting.preserved = preserved;
  }

  // A revision-only carrier states no formatting; authored empty sets remain present.
  const children = getChildElements(trPrElement);
  if (
    Object.keys(formatting).length === 0 &&
    children.length > 0 &&
    Object.keys(trPrElement.attributes ?? {}).every(
      (name) => name === "xmlns" || name.startsWith("xmlns:"),
    ) &&
    children.every(
      (child) =>
        WORDPROCESSINGML_NAMESPACE_URIS.has(child.namespaceUri ?? "") &&
        REVISION_PROPERTY_CHILDREN.has(getLocalName(child.name)),
    )
  )
    return undefined;
  return withSourceXml(formatting, trPrElement);
}

// ============================================================================
// TABLE CELL PROPERTIES PARSING (w:tcPr)
// ============================================================================

/**
 * Parse conditional format style (for table style conditional formatting)
 *
 * @param cnfElement - The w:cnfStyle element
 * @returns Parsed conditional format or undefined
 */
export function parseConditionalFormatStyle(
  cnfElement: XmlElement | null,
): ConditionalFormatStyle | undefined {
  if (!cnfElement) {
    return undefined;
  }

  const style: ConditionalFormatStyle = {};

  // Parse individual flags
  if (parseOnOffAttribute(cnfElement, "w", "firstRow") === true) {
    style.firstRow = true;
  }

  if (parseOnOffAttribute(cnfElement, "w", "lastRow") === true) {
    style.lastRow = true;
  }

  if (parseOnOffAttribute(cnfElement, "w", "firstColumn") === true) {
    style.firstColumn = true;
  }

  if (parseOnOffAttribute(cnfElement, "w", "lastColumn") === true) {
    style.lastColumn = true;
  }

  if (parseOnOffAttribute(cnfElement, "w", "oddHBand") === true) {
    style.oddHBand = true;
  }

  if (parseOnOffAttribute(cnfElement, "w", "evenHBand") === true) {
    style.evenHBand = true;
  }

  if (parseOnOffAttribute(cnfElement, "w", "oddVBand") === true) {
    style.oddVBand = true;
  }

  if (parseOnOffAttribute(cnfElement, "w", "evenVBand") === true) {
    style.evenVBand = true;
  }

  // Corner cells
  if (parseOnOffAttribute(cnfElement, "w", "firstRowFirstColumn") === true) {
    style.nwCell = true;
  }

  if (parseOnOffAttribute(cnfElement, "w", "firstRowLastColumn") === true) {
    style.neCell = true;
  }

  if (parseOnOffAttribute(cnfElement, "w", "lastRowFirstColumn") === true) {
    style.swCell = true;
  }

  if (parseOnOffAttribute(cnfElement, "w", "lastRowLastColumn") === true) {
    style.seCell = true;
  }

  // Also check for the val attribute (binary flags string)
  const val = getAttribute(cnfElement, "w", "val");
  if (val && val.length === 12) {
    // Binary string format: XXXXXXXXXXXXXX
    // Position meanings from left to right
    if (val[0] === "1") {
      style.firstRow = true;
    }
    if (val[1] === "1") {
      style.lastRow = true;
    }
    if (val[2] === "1") {
      style.firstColumn = true;
    }
    if (val[3] === "1") {
      style.lastColumn = true;
    }
    if (val[4] === "1") {
      style.oddVBand = true;
    }
    if (val[5] === "1") {
      style.evenVBand = true;
    }
    if (val[6] === "1") {
      style.oddHBand = true;
    }
    if (val[7] === "1") {
      style.evenHBand = true;
    }
    if (val[8] === "1") {
      style.nwCell = true;
    }
    if (val[9] === "1") {
      style.neCell = true;
    }
    if (val[10] === "1") {
      style.swCell = true;
    }
    if (val[11] === "1") {
      style.seCell = true;
    }
  }

  if (Object.keys(style).length === 0) {
    return undefined;
  }

  return style;
}

const CELL_PROPERTY_HANDLERS = {
  cnfStyle: (child, formatting) => {
    const conditionalFormat = parseConditionalFormatStyle(child);
    if (conditionalFormat) {
      formatting.conditionalFormat = conditionalFormat;
    }
    return keptUnless(conditionalFormat !== undefined);
  },
  tcW: (child, formatting) => {
    const width = parseWidth(child);
    if (width) {
      formatting.width = width;
    }
    return keptUnless(width !== undefined);
  },
  gridSpan: (child, formatting) => {
    const gridSpan = parseNumericAttribute(child, "w", "val");
    if (gridSpan !== undefined && gridSpan > 1) {
      formatting.gridSpan = gridColumnCountWithinLimit(gridSpan);
      return undefined;
    }
    return CAPTURE;
  },
  // The legacy horizontal merge `w:gridSpan` replaced. folio models the span
  // and nothing reads `w:hMerge`, so it travels as markup: rewriting it as a
  // span would change how a consumer that still honours it lays the row out.
  hMerge: CAPTURE,
  vMerge: (child, formatting) => {
    // No `w:val`, or `w:val="continue"`, is a continuation.
    formatting.vMerge =
      getAttribute(child, "w", "val") === "restart" ? "restart" : "continue";
  },
  tcBorders: (child, formatting) => {
    const borders = parseTableCellBorders(child);
    if (borders) {
      formatting.borders = borders;
    }
    return keptUnless(borders !== undefined);
  },
  shd: (child, formatting) => {
    const shading = parseShading(child);
    if (shading) {
      formatting.shading = shading;
    }
    return keptUnless(shading !== undefined);
  },
  // `CT_OnOff` with no `w:val` is the value `on`; the tri-state reader keeps
  // an explicit off apart from an absent element.
  noWrap: (child, formatting) => {
    formatting.noWrap = parseBooleanElement(child);
  },
  tcMar: (child, formatting) => {
    const margins = parseCellMargins(child);
    if (margins) {
      formatting.margins = margins;
    }
    return keptUnless(margins !== undefined);
  },
  textDirection: (child, formatting) => {
    const textDir = narrowEnum(
      getAttribute(child, "w", "val"),
      TextDirectionSchema,
    );
    if (textDir) {
      formatting.textDirection = textDir;
    }
    return keptUnless(textDir !== undefined);
  },
  tcFitText: (child, formatting) => {
    formatting.fitText = parseBooleanElement(child);
  },
  vAlign: (child, formatting) => {
    const vAlign = getAttribute(child, "w", "val");
    if (vAlign === "top" || vAlign === "center" || vAlign === "bottom") {
      formatting.verticalAlign = vAlign;
      return undefined;
    }
    return CAPTURE;
  },
  hideMark: (child, formatting) => {
    formatting.hideMark = parseBooleanElement(child);
  },
  // `w:headers` names the header cells this one is described by, as
  // accessibility metadata keyed on bookmark names. folio models neither the
  // list nor the bookmarks it points at, so the element travels whole rather
  // than being rebuilt from names it would have to invent.
  headers: CAPTURE,
  cellIns: CELL_INSERTION_OWNER,
  cellDel: CELL_DELETION_OWNER,
  cellMerge: CELL_MERGE_OWNER,
  tcPrChange: CELL_PROPERTY_CHANGE_OWNER,
} as const satisfies ChildHandlers<"cell-properties", TableCellFormatting>;

/**
 * Parse table cell properties (w:tcPr)
 *
 * @param tcPrElement - The w:tcPr element
 * @returns Parsed cell formatting
 */
export function parseTableCellProperties(
  tcPrElement: XmlElement | null,
): TableCellFormatting | undefined {
  if (!tcPrElement) {
    return undefined;
  }

  const formatting: TableCellFormatting = tablePropertyAttributes(tcPrElement);

  const preserved = dispatchChildrenWithContext({
    element: tcPrElement,
    container: "cell-properties",
    handlers: CELL_PROPERTY_HANDLERS,
    capturePosition: sequencePositions("cell-properties", tcPrElement),
    context: formatting,
  });
  if (preserved) {
    formatting.preserved = preserved;
  }

  // No empty-record guard, the decision `w:tblPrEx` already made: the element
  // is optional, so its presence is the value, and returning "no properties"
  // for `<w:tcPr/>` deleted the element a producer wrote. The record is
  // present-and-empty rather than absent, and the carrier is the element
  // rather than the properties it yielded — which is what kept an empty
  // property set out of the model and out of the save.
  return withSourceXml(formatting, tcPrElement);
}

// ============================================================================
// ROW- AND CELL-LEVEL CONTENT CONTROLS
// ============================================================================

/**
 * Record a `CT_SdtRow` / `CT_SdtCell` on the rows or cells it wrapped.
 *
 * Both are transparent: what they hold is ordinary rows and cells, and the
 * control adds properties and an end mark. folio keeps the children modelled
 * and puts the control on each of them rather than modelling a wrapper
 * between them, because a table's children are rows and a row's are cells,
 * and neither has a node to spare for something that is not one.
 *
 * Outermost first, so a control inside a control — a bound row inside a
 * repeating section — comes back nested the way it was written. The
 * recursion reads the inner one first, so the outer prepends.
 */
type TablePreservedChild = NonNullable<
  TablePreservedMarkup["children"]
>[number];

const createCustomXmlWrapper = (
  element: XmlElement,
  identity: { next: number },
): TableCustomXmlWrapper => ({
  id: identity.next++,
  ...blockCustomXmlShell(element),
});

const recordCustomXmlWrapper = <
  Wrapped extends { carrierStack?: TableContentCarrier[] },
>(
  wrapped: readonly Wrapped[],
  wrapper: TableCustomXmlWrapper,
): void => {
  for (const item of wrapped) {
    item.carrierStack = [
      { type: "customXml", wrapper },
      ...(item.carrierStack ?? []),
    ];
  }
};

const recordContentControl = <
  Wrapped extends {
    contentControls?: SdtProperties[];
    carrierStack?: TableContentCarrier[];
  },
  Carrier extends {
    contentControls?: SdtProperties[];
    carrierStack?: TableContentCarrier[];
  },
>(
  wrapped: readonly Wrapped[],
  carriers: readonly Carrier[],
  sdtElement: XmlElement,
): void => {
  const properties = parseSdtProperties(
    findWordprocessingChild(sdtElement, "sdtPr"),
    findWordprocessingChild(sdtElement, "sdtEndPr"),
  );
  const siblings = captureSdtSiblingMarkers(sdtElement);
  if (siblings.before.length > 0) {
    properties.rawSdtChildrenBeforeContent = siblings.before;
  }
  if (siblings.after.length > 0) {
    properties.rawSdtChildrenAfterContent = siblings.after;
  }
  for (const item of wrapped) {
    item.contentControls = [properties, ...(item.contentControls ?? [])];
    item.carrierStack = [
      { type: "sdt", properties },
      ...(item.carrierStack ?? []),
    ];
  }
  for (const item of carriers) {
    item.contentControls = [properties, ...(item.contentControls ?? [])];
    item.carrierStack = [
      { type: "sdt", properties },
      ...(item.carrierStack ?? []),
    ];
  }
};

// ============================================================================
// CELL CONTENT PARSING
// ============================================================================

/**
 * Parse table cell content, including nested block controls.
 *
 * @param tcElement - The w:tc element
 * @param styles - Style definitions
 * @param theme - Theme for color/font resolution
 * @param numbering - Numbering definitions for lists
 * @param rels - Relationships for hyperlinks
 * @param media - Media files for images
 * @returns Array of content blocks
 */
type TableParseOptions = {
  inHeaderFooter?: boolean;
  rootXmlns?: Record<string, string>;
  /** The ledger of the package this table belongs to; a table read on its own has none. */
  previews?: PreviewLedger;
  context?: ParseContext | undefined;
};

/** What a table's rows, cells and blocks read: the ledger is settled where the walk enters. */
type TableScope = TableParseOptions & { previews: PreviewLedger };

/**
 * Accumulate a table container's own `xmlns:*` onto the inherited in-scope set,
 * so a `w:pict` nested inside a cell still resolves prefixes scoped on the
 * `w:tbl` / `w:tr` / `w:tc` wrapper.
 */
function withContainerXmlns(
  options: TableParseOptions | undefined,
  element: XmlElement,
): TableScope {
  return {
    ...options,
    rootXmlns: mergeXmlnsDeclarations(options?.rootXmlns ?? {}, element),
    previews: options?.previews ?? standalonePreviewLedger(),
  };
}

/** The parts and maps a table's content is read against. */
type TableParseResources = {
  styles: StyleMap | null;
  theme: DeepReadonly<Theme> | null;
  numbering: NumberingMap | null;
  rels: RelationshipMap | null;
  media: Map<string, MediaFile> | null;
};

/** One cell's block sequence, or a block control's inside it, as it is read. */
type CellChildrenWalk = {
  resources: TableParseResources;
  options: TableScope;
  modelled: TableCellBlock[];
  captured: PreservedChild[];
};

const findLastFlowBlock = (
  blocks: readonly TableCellBlock[],
): Paragraph | Table | undefined => {
  for (let index = blocks.length - 1; index >= 0; index -= 1) {
    const block = blocks[index];
    if (block?.type === "paragraph" || block?.type === "table") {
      return block;
    }
    if (block?.type === "blockSdt" || block?.type === "blockCustomXml") {
      const nested = findLastFlowBlock(block.content);
      if (nested) {
        return nested;
      }
    }
  }
  return undefined;
};

const CELL_CONTENT_UNDECLARED = {
  AlternateContent: (child, walk) => {
    const selectedBranch = selectAlternateContentBranch(child);
    if (!selectedBranch) {
      return;
    }
    dispatchCellChildren(selectedBranch, {
      ...walk,
      options: withContainerXmlns(
        withContainerXmlns(walk.options, child),
        selectedBranch,
      ),
    });
  },
} as const satisfies Record<string, ChildReader<CellChildrenWalk>>;

export const CELL_CONTENT_HANDLERS: {
  readonly tcPr: OwnedElsewhere<"block-content", "tcPr">;
  // Declared for `w:body`, not for a cell; the handler map is total over
  // the union every block container shares.
  readonly sectPr: "capture";
  readonly altChunk: "capture";
  readonly commentRangeEnd: (
    child: XmlElement,
    walk: {
      modelled: BlockContent[];
    },
  ) => void;
  readonly commentRangeStart: (
    child: XmlElement,
    walk: {
      modelled: BlockContent[];
    },
  ) => void;
  readonly customXmlDelRangeEnd: "capture";
  readonly customXmlDelRangeStart: "capture";
  readonly customXmlInsRangeEnd: "capture";
  readonly customXmlInsRangeStart: "capture";
  readonly customXmlMoveFromRangeEnd: "capture";
  readonly customXmlMoveFromRangeStart: "capture";
  readonly customXmlMoveToRangeEnd: "capture";
  readonly customXmlMoveToRangeStart: "capture";
  readonly del: "capture";
  readonly ins: "capture";
  readonly moveFrom: "capture";
  readonly moveTo: "capture";
  readonly permEnd: "capture";
  readonly permStart: "capture";
  readonly proofErr: "capture";
  readonly moveFromRangeStart: (
    child: XmlElement,
    walk: {
      modelled: BlockContent[];
    },
  ) => void;
  readonly moveFromRangeEnd: (
    child: XmlElement,
    walk: {
      modelled: BlockContent[];
    },
  ) => void;
  readonly moveToRangeStart: (
    child: XmlElement,
    walk: {
      modelled: BlockContent[];
    },
  ) => void;
  readonly moveToRangeEnd: (
    child: XmlElement,
    walk: {
      modelled: BlockContent[];
    },
  ) => void;
  readonly p: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      options,
      modelled,
    }: CellChildrenWalk,
  ) => void;
  readonly tbl: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      options,
      modelled,
    }: CellChildrenWalk,
  ) => void;
  readonly sdt: (
    child: XmlElement,
    { resources, options, modelled }: CellChildrenWalk,
  ) => "capture" | undefined;
  readonly customXml: (
    child: XmlElement,
    { resources, options, modelled }: CellChildrenWalk,
  ) => void;
  // `CT_Tc` declares the marker beside its blocks, so the cell keeps it
  // there rather than folding it into a neighbouring paragraph.
  readonly bookmarkStart: (
    child: XmlElement,
    { modelled }: CellChildrenWalk,
  ) => void;
  readonly bookmarkEnd: (
    child: XmlElement,
    { modelled }: CellChildrenWalk,
  ) => void;
} = {
  p: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      options,
      modelled,
    }: CellChildrenWalk,
  ): void => {
    const para = parseParagraph(child, styles, theme, numbering, rels, media, {
      ...options,
      runConsolidation: "deferred",
    });
    enrichParagraphTextBoxes(
      para,
      child,
      styles,
      theme,
      numbering,
      rels,
      media,
      parseTable,
      options.previews,
    );
    modelled.push(para);
  },
  tbl: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      options,
      modelled,
    }: CellChildrenWalk,
  ): void => {
    const table = parseTable(
      child,
      styles,
      theme,
      numbering,
      rels,
      media,
      options,
    );
    if (!table) {
      return;
    }
    modelled.push(table);
  },
  sdt: (
    child: XmlElement,
    { resources, options, modelled }: CellChildrenWalk,
  ): "capture" | undefined => {
    const properties = parseSdtProperties(
      findWordprocessingChild(child, "sdtPr"),
      findWordprocessingChild(child, "sdtEndPr"),
    );
    const siblings = captureSdtSiblingMarkers(child);
    if (siblings.before.length > 0) {
      properties.rawSdtChildrenBeforeContent = siblings.before;
    }
    if (siblings.after.length > 0) {
      properties.rawSdtChildrenAfterContent = siblings.after;
    }
    const sdtContent = findWordprocessingChild(child, "sdtContent");
    if (!sdtContent) {
      return CAPTURE;
    }
    modelled.push({
      type: "blockSdt",
      properties,
      content: parseCellChildren({
        element: sdtContent,
        resources,
        options: withContainerXmlns(
          withContainerXmlns(options, child),
          sdtContent,
        ),
        requireTrailingParagraph: false,
      }),
    });
    return undefined;
  },
  customXml: (
    child: XmlElement,
    { resources, options, modelled }: CellChildrenWalk,
  ): void => {
    const customXml: BlockCustomXml = {
      type: "blockCustomXml",
      ...blockCustomXmlShell(child),
      content: parseCellChildren({
        element: child,
        resources,
        options: withContainerXmlns(options, child),
        requireTrailingParagraph: false,
      }),
    };
    modelled.push(customXml);
  },
  // `CT_Tc` declares the marker beside its blocks, so the cell keeps it
  // there rather than folding it into a neighbouring paragraph.
  bookmarkStart: (child: XmlElement, { modelled }: CellChildrenWalk): void => {
    modelled.push(parseBookmarkStart(child));
  },
  bookmarkEnd: (child: XmlElement, { modelled }: CellChildrenWalk): void => {
    modelled.push(parseBookmarkEnd(child));
  },
  ...BLOCK_MOVE_RANGE_MARKER_HANDLERS,
  ...BLOCK_COMMENT_RANGE_MARKER_HANDLERS,
  tcPr: CELL_PROPERTIES_OWNER,
  // Declared for `w:body`, not for a cell; the handler map is total over
  // the union every block container shares.
  sectPr: CAPTURE,
  altChunk: CAPTURE,
  customXmlDelRangeEnd: CAPTURE,
  customXmlDelRangeStart: CAPTURE,
  customXmlInsRangeEnd: CAPTURE,
  customXmlInsRangeStart: CAPTURE,
  customXmlMoveFromRangeEnd: CAPTURE,
  customXmlMoveFromRangeStart: CAPTURE,
  customXmlMoveToRangeEnd: CAPTURE,
  customXmlMoveToRangeStart: CAPTURE,
  del: CAPTURE,
  ins: CAPTURE,
  moveFrom: CAPTURE,
  moveTo: CAPTURE,
  permEnd: CAPTURE,
  permStart: CAPTURE,
  proofErr: CAPTURE,
} as const satisfies ChildHandlers<"block-content", CellChildrenWalk>;

/**
 * AlternateContent is transparent to the cell's block sequence. An SDT is
 * not: it owns a nested block sequence whose preservation positions must be
 * counted independently from the surrounding cell.
 */
const dispatchCellChildren = (
  childContainer: XmlElement,
  walk: CellChildrenWalk,
): void => {
  const preserved = dispatchChildrenWithContext({
    element: childContainer,
    container: "block-content",
    capturePosition: () => walk.modelled.length,
    undeclared: CELL_CONTENT_UNDECLARED,
    handlers: CELL_CONTENT_HANDLERS,
    context: walk,
  });
  if (preserved?.children) {
    walk.captured.push(...preserved.children);
  }
};

type ParseCellChildrenOptions = {
  element: XmlElement;
  resources: TableParseResources;
  options: TableScope;
  requireTrailingParagraph: boolean;
};

const parseCellChildren = ({
  element,
  resources,
  options,
  requireTrailingParagraph,
}: ParseCellChildrenOptions): TableCellBlock[] => {
  const walk: CellChildrenWalk = {
    resources,
    options,
    modelled: [],
    captured: [],
  };
  dispatchCellChildren(element, walk);
  const { modelled, captured } = walk;

  // `CT_Tc` ends in a paragraph: a cell holds at least one, and a nested table
  // is never its last block. A package that ends a cell with a table, or with
  // nothing, states a cell no consumer can render as written, and every one of
  // them reads the implied empty paragraph there instead. Parsing it as a fact
  // keeps the model's cells the shape the format allows, so a comparison
  // against such a package is not asked to delete a paragraph mark that has to
  // stay. Neither opaque markup nor a bookmark marker is a paragraph, so the
  // block that decides this is the last paragraph or table the cell holds.
  if (requireTrailingParagraph) {
    const lastBlock = findLastFlowBlock(modelled);
    if (lastBlock?.type !== "paragraph") {
      const implied: Paragraph = { type: "paragraph", content: [] };
      readUnnamedParagraphId(implied, element);
      modelled.push(implied);
    }
  }

  return withCustomXmlMarkupRevisions(
    withPreservedChildren(
      modelled,
      { children: captured },
      (xml): PreservedBlock => ({
        type: "preservedBlock",
        xml,
      }),
    ),
  );
};

function parseCellContent(
  tcElement: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  options: TableScope,
): TableCellBlock[] {
  return parseCellChildren({
    element: tcElement,
    resources: { styles, theme, numbering, rels, media },
    options,
    requireTrailingParagraph: true,
  });
}

// ============================================================================
// TABLE CELL PARSING
// ============================================================================

/**
 * Parse a table cell (w:tc)
 *
 * @param tcElement - The w:tc element
 * @param styles - Style definitions
 * @param theme - Theme for color/font resolution
 * @param numbering - Numbering definitions for lists
 * @param rels - Relationships for hyperlinks
 * @param media - Media files for images
 * @returns Parsed table cell
 */
export function parseTableCell(
  tcElement: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  options?: TableParseOptions,
): TableCell {
  const cell: TableCell = {
    type: "tableCell",
    content: [],
  };
  const id = getAttributeByNamespaceUri(
    tcElement,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "id",
  );
  if (id !== null) {
    cell.id = id;
  }

  // Parse cell properties (w:tcPr)
  const tcPrElement = findChild(tcElement, "w", "tcPr");
  const formatting = parseTableCellProperties(tcPrElement);
  if (formatting) {
    cell.formatting = formatting;
  }
  const cellPropChanges = parseTableCellPropertyChanges(
    tcPrElement,
    formatting,
  );
  if (cellPropChanges !== undefined) {
    cell.propertyChanges = cellPropChanges;
  }
  const cellStructChange = parseTableCellStructuralChange(tcPrElement);
  if (cellStructChange !== undefined) {
    cell.structuralChange = cellStructChange;
  }

  // Parse content, threading the cell's own xmlns down the in-scope set.
  cell.content = parseCellContent(
    tcElement,
    styles,
    theme,
    numbering,
    rels,
    media,
    withContainerXmlns(options, tcElement),
  );

  return cell;
}

// ============================================================================
// TABLE ROW PARSING
// ============================================================================

/** One row's children, or a cell-level content control's, as they are read. */
type RowChildrenWalk = {
  resources: TableParseResources;
  options: TableScope;
  row: TableRow;
  bookmarks: PositionedBookmarkMarker[];
  moveRangeMarkers: PositionedMoveRangeMarker[];
  preservedChildren: TablePreservedChild[];
  sourceOrder: { next: number };
  customXmlIdentity: { next: number };
};

type PositionRowMoveRange = (child: XmlElement, walk: RowChildrenWalk) => void;
const positionRowMoveRange =
  (type: PositionedMoveRangeMarker["marker"]["type"]): PositionRowMoveRange =>
  (child, { row, moveRangeMarkers, sourceOrder }) => {
    moveRangeMarkers.push({
      index: row.cells.length,
      sourceOrder: sourceOrder.next++,
      marker: parseNativeMoveRange(child, type),
    });
  };

export const ROW_CONTENT_HANDLERS: {
  readonly commentRangeEnd: "capture";
  readonly commentRangeStart: "capture";
  readonly customXmlPr: "capture";
  readonly customXmlDelRangeEnd: "capture";
  readonly customXmlDelRangeStart: "capture";
  readonly customXmlInsRangeEnd: "capture";
  readonly customXmlInsRangeStart: "capture";
  readonly customXmlMoveFromRangeEnd: "capture";
  readonly customXmlMoveFromRangeStart: "capture";
  readonly customXmlMoveToRangeEnd: "capture";
  readonly customXmlMoveToRangeStart: "capture";
  readonly del: "capture";
  readonly ins: "capture";
  readonly moveFrom: "capture";
  readonly moveFromRangeEnd: PositionRowMoveRange;
  readonly moveFromRangeStart: PositionRowMoveRange;
  readonly moveTo: "capture";
  readonly moveToRangeEnd: PositionRowMoveRange;
  readonly moveToRangeStart: PositionRowMoveRange;
  readonly permEnd: "capture";
  readonly permStart: "capture";
  readonly proofErr: "capture";
  // A row nested directly in a row is legal markup folio has no model
  // for; captured whole rather than flattened into this row's cells,
  // which would move its content into a row the author did not write.
  readonly tr: (child: XmlElement, { options }: RowChildrenWalk) => "capture";
  readonly trPr: OwnedElsewhere<"row-content", "trPr">;
  readonly tblPrEx: OwnedElsewhere<"row-content", "tblPrEx">;
  readonly tc: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      options,
      row,
    }: RowChildrenWalk,
  ) => void;
  readonly sdt: (
    child: XmlElement,
    walk: RowChildrenWalk,
  ) => "capture" | undefined;
  readonly customXml: (
    child: XmlElement,
    walk: RowChildrenWalk,
  ) => "capture" | undefined;
  // A bookmark that selects whole rows opens and closes here, between
  // two cells. The row models one kind of child, so the marker keeps its
  // place as an index among the cells rather than as a member — and it
  // stays a typed marker rather than joining the verbatim sink, because
  // a bookmark the model cannot see is a bookmark whose partner the
  // editor deletes.
  readonly bookmarkStart: (
    child: XmlElement,
    { row, bookmarks }: RowChildrenWalk,
  ) => void;
  readonly bookmarkEnd: (
    child: XmlElement,
    { row, bookmarks }: RowChildrenWalk,
  ) => void;
} = {
  tc: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      options,
      row,
    }: RowChildrenWalk,
  ): void => {
    row.cells.push(
      parseTableCell(child, styles, theme, numbering, rels, media, options),
    );
  },

  sdt: (child: XmlElement, walk: RowChildrenWalk): "capture" | undefined => {
    const { options, row, bookmarks, moveRangeMarkers, preservedChildren } =
      walk;
    const sdtContent = findWordprocessingChild(child, "sdtContent");
    if (!sdtContent) {
      return CAPTURE;
    }
    const firstWrapped = row.cells.length;
    const firstCaptured = preservedChildren.length;
    const firstBookmark = bookmarks.length;
    const firstMoveRange = moveRangeMarkers.length;
    const sdtOptions = withContainerXmlns(options, child);
    dispatchRowChildren(sdtContent, {
      ...walk,
      options: withContainerXmlns(sdtOptions, sdtContent),
    });
    const wrapped = row.cells.slice(firstWrapped);
    if (wrapped.length === 0) {
      preservedChildren.splice(firstCaptured);
      bookmarks.splice(firstBookmark);
      moveRangeMarkers.splice(firstMoveRange);
      return CAPTURE;
    }
    recordContentControl(
      wrapped,
      [
        ...preservedChildren.slice(firstCaptured),
        ...bookmarks.slice(firstBookmark),
        ...moveRangeMarkers.slice(firstMoveRange),
      ],
      child,
    );
    return undefined;
  },

  customXml: (
    child: XmlElement,
    walk: RowChildrenWalk,
  ): "capture" | undefined => {
    const firstWrapped = walk.row.cells.length;
    const firstCaptured = walk.preservedChildren.length;
    const firstBookmark = walk.bookmarks.length;
    const firstMoveRange = walk.moveRangeMarkers.length;
    dispatchRowChildren(child, walk);
    if (walk.row.cells.length === firstWrapped) {
      walk.preservedChildren.splice(firstCaptured);
      walk.bookmarks.splice(firstBookmark);
      walk.moveRangeMarkers.splice(firstMoveRange);
      return CAPTURE;
    }
    const wrapper = createCustomXmlWrapper(child, walk.customXmlIdentity);
    recordCustomXmlWrapper(walk.row.cells.slice(firstWrapped), wrapper);
    recordCustomXmlWrapper(
      walk.preservedChildren.slice(firstCaptured),
      wrapper,
    );
    recordCustomXmlWrapper(walk.bookmarks.slice(firstBookmark), wrapper);
    recordCustomXmlWrapper(
      walk.moveRangeMarkers.slice(firstMoveRange),
      wrapper,
    );
    return undefined;
  },

  // A bookmark that selects whole rows opens and closes here, between
  // two cells. The row models one kind of child, so the marker keeps its
  // place as an index among the cells rather than as a member — and it
  // stays a typed marker rather than joining the verbatim sink, because
  // a bookmark the model cannot see is a bookmark whose partner the
  // editor deletes.
  bookmarkStart: (
    child: XmlElement,
    { row, bookmarks, sourceOrder }: RowChildrenWalk,
  ): void => {
    bookmarks.push({
      index: row.cells.length,
      sourceOrder: sourceOrder.next++,
      marker: parseBookmarkStart(child),
    });
  },
  bookmarkEnd: (
    child: XmlElement,
    { row, bookmarks, sourceOrder }: RowChildrenWalk,
  ): void => {
    bookmarks.push({
      index: row.cells.length,
      sourceOrder: sourceOrder.next++,
      marker: parseBookmarkEnd(child),
    });
  },

  ...ROW_CHILD_OWNERS,

  commentRangeEnd: CAPTURE,
  commentRangeStart: CAPTURE,
  customXmlPr: CAPTURE,
  customXmlDelRangeEnd: CAPTURE,
  customXmlDelRangeStart: CAPTURE,
  customXmlInsRangeEnd: CAPTURE,
  customXmlInsRangeStart: CAPTURE,
  customXmlMoveFromRangeEnd: CAPTURE,
  customXmlMoveFromRangeStart: CAPTURE,
  customXmlMoveToRangeEnd: CAPTURE,
  customXmlMoveToRangeStart: CAPTURE,
  del: CAPTURE,
  ins: CAPTURE,
  moveFrom: CAPTURE,
  moveFromRangeEnd: positionRowMoveRange("moveFromRangeEnd"),
  moveFromRangeStart: positionRowMoveRange("moveFromRangeStart"),
  moveTo: CAPTURE,
  moveToRangeEnd: positionRowMoveRange("moveToRangeEnd"),
  moveToRangeStart: positionRowMoveRange("moveToRangeStart"),
  permEnd: CAPTURE,
  permStart: CAPTURE,
  proofErr: CAPTURE,
  // A row nested directly in a row is legal markup folio has no model
  // for; captured whole rather than flattened into this row's cells,
  // which would move its content into a row the author did not write.
  tr: (child: XmlElement, { options }: RowChildrenWalk): "capture" => {
    options.context?.warn({
      code: PARSE_WARNING_CODES.nestedRowOpaque,
      element: child.name ?? "w:tr",
    });
    return CAPTURE;
  },
} as const satisfies ChildHandlers<"row-content", RowChildrenWalk>;

/**
 * One row's children, or a cell-level content control's.
 *
 * folio keeps the cells `w:sdt` holds as the row's own and records the
 * control on each of them, so the recursion walks the control's content
 * with the same map; the sink is the row's either way, because the control
 * holds no capture of its own.
 */
const dispatchRowChildren = (
  element: XmlElement,
  walk: RowChildrenWalk,
): void => {
  const orders: number[] = [];
  const captured = dispatchChildrenWithContext({
    element,
    container: "row-content",
    capturePosition: () => {
      orders.push(walk.sourceOrder.next++);
      return walk.row.cells.length;
    },
    handlers: ROW_CONTENT_HANDLERS,
    context: walk,
  });
  for (const [index, child] of (captured?.children ?? []).entries()) {
    const sourceOrder = orders.at(index);
    walk.preservedChildren.push({
      ...child,
      ...(sourceOrder === undefined ? {} : { sourceOrder }),
    });
  }
};

/**
 * Parse a table row (w:tr)
 *
 * @param trElement - The w:tr element
 * @param styles - Style definitions
 * @param theme - Theme for color/font resolution
 * @param numbering - Numbering definitions for lists
 * @param rels - Relationships for hyperlinks
 * @param media - Media files for images
 * @returns Parsed table row
 */
export function parseTableRow(
  trElement: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  options?: TableParseOptions,
): TableRow {
  const row: TableRow = {
    type: "tableRow",
    cells: [],
  };

  // The table properties this row overrides (w:tblPrEx). `CT_Row` declares it
  // before `w:trPr`, and the two are read off the element rather than by the
  // child walk below, which is why {@link ROW_CHILD_OWNERS} names this reader.
  const tblPrExElement = findChild(trElement, "w", "tblPrEx");
  const exceptions = parseTablePropertyExceptions(tblPrExElement);
  if (exceptions) {
    row.tablePropertyExceptions = exceptions;
  }
  const exceptionChanges = parseTablePropertyExceptionChanges(
    tblPrExElement,
    exceptions,
  );
  if (exceptionChanges !== undefined) {
    row.tablePropertyExceptionChanges = exceptionChanges;
  }

  // Parse row properties (w:trPr)
  const trPrElement = findChild(trElement, "w", "trPr");
  const formatting =
    parseTableRowProperties(trPrElement) ??
    (trPrElement && retainsEmptyRowProperties(trElement)
      ? withSourceXml({}, trPrElement)
      : undefined);
  if (formatting) {
    row.formatting = formatting;
  }
  const rowPropChanges = parseTableRowPropertyChanges(trPrElement, formatting);
  if (rowPropChanges !== undefined) {
    row.propertyChanges = rowPropChanges;
  }
  const rowStructChange = parseTableRowStructuralChange(trPrElement);
  if (rowStructChange !== undefined) {
    row.structuralChange = rowStructChange;
  }

  // Parse cells, threading the row's own xmlns down the in-scope set.
  const bookmarks: PositionedBookmarkMarker[] = [];
  const moveRangeMarkers: PositionedMoveRangeMarker[] = [];
  const preservedChildren: TablePreservedChild[] = [];
  dispatchRowChildren(trElement, {
    resources: { styles, theme, numbering, rels, media },
    options: withContainerXmlns(options, trElement),
    row,
    bookmarks,
    moveRangeMarkers,
    preservedChildren,
    sourceOrder: { next: 0 },
    customXmlIdentity: { next: 0 },
  });
  // A single list already preserves its own order. Store ordinals only when
  // restoring move boundaries requires interleaving multiple lists.
  if (
    moveRangeMarkers.length === 0 ||
    (bookmarks.length === 0 && preservedChildren.length === 0)
  ) {
    for (const child of preservedChildren) delete child.sourceOrder;
    for (const bookmark of bookmarks) delete bookmark.sourceOrder;
    for (const move of moveRangeMarkers) delete move.sourceOrder;
  }
  if (preservedChildren.length > 0) {
    row.preserved = { children: preservedChildren };
  }
  if (bookmarks.length > 0) {
    row.bookmarks = bookmarks;
  }
  if (moveRangeMarkers.length > 0) {
    row.moveRangeMarkers = moveRangeMarkers;
  }

  // `CT_Row`'s four `w:rsid*` attributes, and anything else the source put on
  // the element: `serializeTableRow` writes a bare `<w:tr>` start tag, so the
  // row models none of them.
  const remainingAttributes = attributeRemainder({
    element: trElement,
    modelled: NO_MODELLED_ATTRIBUTES,
  })?.filter((attribute) => !isEmptyRowPropertiesAttribute(attribute));
  if (remainingAttributes?.length) {
    row.preservedAttributes = remainingAttributes;
  }

  return row;
}

// ============================================================================
// TABLE GRID PARSING
// ============================================================================

const declaredGridColumnWidths = (grid: XmlElement | null) =>
  (grid === null ? [] : findChildren(grid, "w", "gridCol")).map((column) =>
    parseNumericAttribute(column, "w", "w"),
  );

export const parseTableGridWidthFields = (
  grid: XmlElement | null,
  inferColumnCount?: () => number,
): ReturnType<typeof tableColumnWidthFields> => {
  const widths = declaredGridColumnWidths(grid);
  // Keep the fallback for malformed measures without erasing a count of
  // columns whose widths were omitted altogether.
  return tableColumnWidthFields(
    widths.some((width) => width !== undefined && width >= 0) ||
      widths.every((width) => width === undefined)
      ? widths
      : [],
    inferColumnCount,
  );
};

/** Parse the numeric layout widths in twips from the live `w:tblGrid`. */
export function parseTableGrid(
  tblGridElement: XmlElement | null,
): number[] | undefined {
  return parseTableGridWidthFields(tblGridElement).columnWidths;
}

/**
 * The grid a `w:tblGridChange` snapshots, from the change's own `w:tblGrid`.
 *
 * {@link parseTableGrid} reads the *live* grid, where a column with no `w:w`
 * is a column folio has no width for and a grid of nothing but those is no
 * grid at all. A snapshot is a record of what stood, so every `w:gridCol`
 * survives whether or not it stated a width, and an unstated entry is what
 * says the column stated none.
 */
export function parseTableGridChange(
  gridElement: XmlElement,
): TableGridChange | undefined {
  const changeElement = findChild(gridElement, "w", "tblGridChange");
  if (!changeElement) {
    return undefined;
  }
  const snapshot = findChild(changeElement, "w", "tblGrid");
  return {
    id: parseTrackedChangeInfo(changeElement).id,
    ...parseTableGeometryChange(changeElement),
    columns: declaredGridColumnWidths(snapshot).map(gridColumnOf),
  };
}

function hasRowGridOffsets(rowElement: XmlElement): boolean {
  const trPrElement = findChild(rowElement, "w", "trPr");
  if (!trPrElement) {
    return false;
  }

  const gridBefore =
    parseNumericAttribute(
      findChild(trPrElement, "w", "gridBefore"),
      "w",
      "val",
    ) ?? 0;
  const gridAfter =
    parseNumericAttribute(
      findChild(trPrElement, "w", "gridAfter"),
      "w",
      "val",
    ) ?? 0;

  return gridBefore > 0 || gridAfter > 0;
}

function getTableGridWidth(table: Table): number | null {
  const totalWidth = table.columnWidths?.reduce((sum, width) => sum + width, 0);
  if (!totalWidth || totalWidth <= 0) {
    return null;
  }
  return totalWidth;
}

function cellWidthCoversTableGrid(
  cell: TableCell,
  tableGridWidth: number | null,
): boolean {
  const width = cell.formatting?.width;
  if (!width || width.type !== "dxa" || tableGridWidth === null) {
    return false;
  }
  return width.value >= tableGridWidth;
}

/**
 * Whether the source stated the cell's span, modelled or captured. Only a cell
 * that stated none takes an inferred span: the model and the capture would
 * otherwise both write `w:gridSpan`, which `CT_TcPr` declares once.
 */
const statesGridSpan = (formatting: TableCell["formatting"]): boolean =>
  formatting?.gridSpan !== undefined ||
  (formatting?.preserved?.children ?? []).some(({ xml }) =>
    capturesDeclaredChild(xml, "gridSpan"),
  );

function inferImplicitSingleCellRowSpans(
  table: Table,
  rowsWithGridOffsets: Set<number>,
): void {
  const gridColumnCount = table.columnWidths?.length ?? 0;
  if (gridColumnCount <= 1) {
    return;
  }

  const tableGridWidth = getTableGridWidth(table);
  if (tableGridWidth === null) {
    return;
  }

  for (const [rowIndex, row] of table.rows.entries()) {
    if (row.cells.length !== 1) {
      continue;
    }
    if (rowsWithGridOffsets.has(rowIndex)) {
      continue;
    }

    const cell = row.cells.at(0);
    if (!cell) {
      continue;
    }

    const currentSpan = gridSpanInColumns(cell.formatting?.gridSpan);
    if (currentSpan >= gridColumnCount) {
      continue;
    }

    if (cell.formatting?.vMerge) {
      continue;
    }
    if (statesGridSpan(cell.formatting)) {
      continue;
    }
    if (!cellWidthCoversTableGrid(cell, tableGridWidth)) {
      continue;
    }

    cell.formatting = {
      ...cell.formatting,
      gridSpan: gridColumnCount,
    };
  }
}

// ============================================================================
// MAIN TABLE PARSING
// ============================================================================

/** One table's children, or a row-level content control's, as they are read. */
type TableChildrenWalk = {
  resources: TableParseResources;
  options: TableScope;
  table: Table;
  rowsWithGridOffsets: Set<number>;
  bookmarks: PositionedBookmarkMarker[];
  preservedChildren: TablePreservedChild[];
  customXmlIdentity: { next: number };
};

export const TABLE_CONTENT_HANDLERS: {
  // A bookmark that selects a whole table opens and closes here. The
  // sink would keep the bytes and hide the marker from the pass that
  // pairs it with a `w:bookmarkStart` inside a cell, so it is typed and
  // positioned by the rows that preceded it.
  readonly bookmarkStart: (
    child: XmlElement,
    { table, bookmarks }: TableChildrenWalk,
  ) => void;
  readonly bookmarkEnd: (
    child: XmlElement,
    { table, bookmarks }: TableChildrenWalk,
  ) => void;
  readonly commentRangeEnd: "capture";
  readonly commentRangeStart: "capture";
  // Only `w:customXml` declares this property child. The wrapper itself is
  // transparent; its property record remains positioned markup.
  readonly customXmlPr: "capture";
  readonly customXmlDelRangeEnd: "capture";
  readonly customXmlDelRangeStart: "capture";
  readonly customXmlInsRangeEnd: "capture";
  readonly customXmlInsRangeStart: "capture";
  readonly customXmlMoveFromRangeEnd: "capture";
  readonly customXmlMoveFromRangeStart: "capture";
  readonly customXmlMoveToRangeEnd: "capture";
  readonly customXmlMoveToRangeStart: "capture";
  readonly del: "capture";
  readonly ins: "capture";
  readonly moveFrom: "capture";
  readonly moveFromRangeEnd: "capture";
  readonly moveFromRangeStart: "capture";
  readonly moveTo: "capture";
  readonly moveToRangeEnd: "capture";
  readonly moveToRangeStart: "capture";
  readonly permEnd: "capture";
  readonly permStart: "capture";
  readonly proofErr: "capture";
  readonly tblPr: OwnedElsewhere<"table-content", "tblPr">;
  readonly tblGrid: OwnedElsewhere<"table-content", "tblGrid">;
  readonly tr: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      options,
      table,
      rowsWithGridOffsets,
    }: TableChildrenWalk,
  ) => void;
  readonly sdt: (
    child: XmlElement,
    walk: TableChildrenWalk,
  ) => "capture" | undefined;
  readonly customXml: (
    child: XmlElement,
    walk: TableChildrenWalk,
  ) => "capture" | undefined;
} = {
  tr: (
    child: XmlElement,
    {
      resources: { styles, theme, numbering, rels, media },
      options,
      table,
      rowsWithGridOffsets,
    }: TableChildrenWalk,
  ): void => {
    const rowIndex = table.rows.length;
    table.rows.push(
      parseTableRow(child, styles, theme, numbering, rels, media, options),
    );
    if (hasRowGridOffsets(child)) {
      rowsWithGridOffsets.add(rowIndex);
    }
  },

  sdt: (child: XmlElement, walk: TableChildrenWalk): "capture" | undefined => {
    const { options, table, bookmarks, preservedChildren } = walk;
    const sdtContent = findWordprocessingChild(child, "sdtContent");
    if (!sdtContent) {
      return CAPTURE;
    }
    const firstWrapped = table.rows.length;
    const firstCaptured = preservedChildren.length;
    const firstBookmark = bookmarks.length;
    const sdtOptions = withContainerXmlns(options, child);
    dispatchTableChildren(sdtContent, {
      ...walk,
      options: withContainerXmlns(sdtOptions, sdtContent),
    });
    const wrapped = table.rows.slice(firstWrapped);
    if (wrapped.length === 0) {
      preservedChildren.splice(firstCaptured);
      bookmarks.splice(firstBookmark);
      return CAPTURE;
    }
    recordContentControl(
      wrapped,
      [
        ...preservedChildren.slice(firstCaptured),
        ...bookmarks.slice(firstBookmark),
      ],
      child,
    );
    return undefined;
  },

  customXml: (
    child: XmlElement,
    walk: TableChildrenWalk,
  ): "capture" | undefined => {
    const firstWrapped = walk.table.rows.length;
    const firstCaptured = walk.preservedChildren.length;
    const firstBookmark = walk.bookmarks.length;
    dispatchTableChildren(child, walk);
    if (walk.table.rows.length === firstWrapped) {
      walk.preservedChildren.splice(firstCaptured);
      walk.bookmarks.splice(firstBookmark);
      return CAPTURE;
    }
    const wrapper = createCustomXmlWrapper(child, walk.customXmlIdentity);
    recordCustomXmlWrapper(walk.table.rows.slice(firstWrapped), wrapper);
    recordCustomXmlWrapper(
      walk.preservedChildren.slice(firstCaptured),
      wrapper,
    );
    recordCustomXmlWrapper(walk.bookmarks.slice(firstBookmark), wrapper);
    return undefined;
  },

  ...TABLE_CHILD_OWNERS,

  // A bookmark that selects a whole table opens and closes here. The
  // sink would keep the bytes and hide the marker from the pass that
  // pairs it with a `w:bookmarkStart` inside a cell, so it is typed and
  // positioned by the rows that preceded it.
  bookmarkStart: (
    child: XmlElement,
    { table, bookmarks }: TableChildrenWalk,
  ): void => {
    bookmarks.push({
      index: table.rows.length,
      marker: parseBookmarkStart(child),
    });
  },
  bookmarkEnd: (
    child: XmlElement,
    { table, bookmarks }: TableChildrenWalk,
  ): void => {
    bookmarks.push({
      index: table.rows.length,
      marker: parseBookmarkEnd(child),
    });
  },
  commentRangeEnd: CAPTURE,
  commentRangeStart: CAPTURE,
  // Only `w:customXml` declares this property child. The wrapper itself is
  // transparent; its property record remains positioned markup.
  customXmlPr: CAPTURE,
  customXmlDelRangeEnd: CAPTURE,
  customXmlDelRangeStart: CAPTURE,
  customXmlInsRangeEnd: CAPTURE,
  customXmlInsRangeStart: CAPTURE,
  customXmlMoveFromRangeEnd: CAPTURE,
  customXmlMoveFromRangeStart: CAPTURE,
  customXmlMoveToRangeEnd: CAPTURE,
  customXmlMoveToRangeStart: CAPTURE,
  del: CAPTURE,
  ins: CAPTURE,
  moveFrom: CAPTURE,
  moveFromRangeEnd: CAPTURE,
  moveFromRangeStart: CAPTURE,
  moveTo: CAPTURE,
  moveToRangeEnd: CAPTURE,
  moveToRangeStart: CAPTURE,
  permEnd: CAPTURE,
  permStart: CAPTURE,
  proofErr: CAPTURE,
} as const satisfies ChildHandlers<"table-content", TableChildrenWalk>;

/**
 * One table's children, or a row-level content control's.
 *
 * folio keeps the rows `w:sdt` holds as the table's own and records the
 * control on each of them, so the recursion walks the control's content
 * with the same map; the sink is the table's either way, because the
 * control holds no capture of its own.
 */
const dispatchTableChildren = (
  element: XmlElement,
  walk: TableChildrenWalk,
): void => {
  const captured = dispatchChildrenWithContext({
    element,
    container: "table-content",
    capturePosition: () => walk.table.rows.length,
    handlers: TABLE_CONTENT_HANDLERS,
    context: walk,
  });
  if (captured?.children) {
    walk.preservedChildren.push(...captured.children);
  }
};

/**
 * Parse a table element (w:tbl)
 *
 * @param tblElement - The w:tbl element
 * @param styles - Style definitions
 * @param theme - Theme for color/font resolution
 * @param numbering - Numbering definitions for lists
 * @param rels - Relationships for hyperlinks
 * @param media - Media files for images
 * @returns Parsed table
 */
export function parseTable(
  tblElement: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  options?: TableParseOptions,
): Table | undefined {
  const table: Table = {
    type: "table",
    rows: [],
  };

  // Parse table properties (w:tblPr)
  const tblPrElement = findChild(tblElement, "w", "tblPr");
  const formatting = parseTableProperties(tblPrElement);
  if (formatting) {
    table.formatting = formatting;
  }
  const tblPropChanges = parseTablePropertyChanges(tblPrElement, formatting);
  if (tblPropChanges !== undefined) {
    table.propertyChanges = tblPropChanges;
  }

  // Parse table grid (w:tblGrid)
  const gridElement = findChild(tblElement, "w", "tblGrid");
  // The grid element travels with the table's formatting, so a save that did
  // not resize a column writes it back with whatever it carried. A save that
  // did resize one rebuilds the grid, and `w:tblGridChange` — the tracked
  // record of the grid a reviewer replaced — has to travel on its own to
  // survive that rebuild.
  if (gridElement) {
    const gridChange = parseTableGridChange(gridElement);
    table.formatting = {
      ...table.formatting,
      gridSourceXml: captureVerbatimXml(gridElement),
      ...(gridChange === undefined ? {} : { gridChange }),
    };
  }

  // Parse rows, threading the table's own xmlns down the in-scope set.
  const rowsWithGridOffsets = new Set<number>();
  const preservedChildren: TablePreservedChild[] = [];
  const bookmarks: PositionedBookmarkMarker[] = [];

  // A `w:tbl` nested directly in a `w:tbl` is markup the content model does
  // not declare, so the sink's default keeps it whole; flattening it would
  // move its rows into a table the author did not write.
  dispatchTableChildren(tblElement, {
    resources: { styles, theme, numbering, rels, media },
    options: withContainerXmlns(options, tblElement),
    table,
    rowsWithGridOffsets,
    bookmarks,
    preservedChildren,
    customXmlIdentity: { next: 0 },
  });

  // OOXML encountered in the wild can contain placeholder w:tbl elements
  // without rows. They have no visible content, while the canonical model
  // intentionally requires every table to contain a row. Omit the placeholder
  // instead of inventing a visible row or rejecting the entire document.
  if (table.rows.length === 0) {
    return undefined;
  }

  if (preservedChildren.length > 0) {
    table.preserved = { children: preservedChildren };
  }
  if (bookmarks.length > 0) {
    table.bookmarks = bookmarks;
  }

  const gridChange = table.formatting?.gridChange;
  const geometry = gridChange?.geometryChange;
  if (
    gridChange !== undefined &&
    geometry?.type === "mergeCells" &&
    geometry.nestedMoves?.some(({ revisions }) => revisions !== undefined)
  ) {
    const nestedMoves = geometry.nestedMoves.map((move) => {
      if (move.revisions === undefined) return move;
      const active = activeNestedTableRevisionHandoffs(table, move);
      if (active.length === move.revisions.length) return move;
      const { revisions: _original, ...anchors } = move;
      return active.length === 0 ? anchors : { ...anchors, revisions: active };
    });
    table.formatting = {
      ...table.formatting,
      gridChange: {
        ...gridChange,
        geometryChange: { ...geometry, nestedMoves },
      },
    };
  }

  Object.assign(
    table,
    parseTableGridWidthFields(gridElement, () => liveGridColumnCount(table)),
  );
  if (table.formatting?.gridChange?.geometryChange === undefined)
    inferImplicitSingleCellRowSpans(table, rowsWithGridOffsets);
  if (tableGridIsOversized(table)) throw new TableGridTooWideError();

  // A grid the model writes back byte for byte needs no capture; keeping one
  // would make a table saved without it read back different from itself.
  const captured = table.formatting;
  if (
    captured?.gridSourceXml !== undefined &&
    captured.gridSourceXml === modelTableGrid(table)
  ) {
    const { gridSourceXml: _modelGrid, ...rest } = captured;
    if (Object.keys(rest).length > 0) table.formatting = rest;
    else delete table.formatting;
  }

  return table;
}

// ============================================================================
// TABLE UTILITIES
// ============================================================================

/**
 * Get the number of columns in a table
 *
 * Uses the table grid if available, otherwise counts cells in first row.
 *
 * @param table - The table to measure
 * @returns Number of columns
 */
export function getTableColumnCount(table: Table): number {
  if (table.columnWidths && table.columnWidths.length > 0) {
    return table.columnWidths.length;
  }

  if (table.rows.length === 0) {
    return 0;
  }

  // SAFETY: rows.length > 0 verified above
  // Count cells in first row, accounting for grid span
  return table.rows[0]!.cells.reduce(
    (count, cell) => count + gridSpanInColumns(cell.formatting?.gridSpan),
    0,
  );
}

/**
 * Get the number of rows in a table
 *
 * @param table - The table to measure
 * @returns Number of rows
 */
export function getTableRowCount(table: Table): number {
  return table.rows.length;
}

/**
 * Check if a cell is part of a vertical merge
 *
 * @param cell - The cell to check
 * @returns true if cell continues a vertical merge
 */
export function isCellMergeContinuation(cell: TableCell): boolean {
  return cell.formatting?.vMerge === "continue";
}

/**
 * Check if a cell starts a vertical merge
 *
 * @param cell - The cell to check
 * @returns true if cell starts a vertical merge
 */
export function isCellMergeStart(cell: TableCell): boolean {
  return cell.formatting?.vMerge === "restart";
}

/**
 * Check if a cell spans multiple columns
 *
 * @param cell - The cell to check
 * @returns true if cell spans multiple columns
 */
export function isCellHorizontallyMerged(cell: TableCell): boolean {
  return gridSpanInColumns(cell.formatting?.gridSpan) > 1;
}

/**
 * Check if table has header row
 *
 * @param table - The table to check
 * @returns true if first row is marked as header
 */
export function hasHeaderRow(table: Table): boolean {
  if (table.rows.length === 0) {
    return false;
  }
  // SAFETY: rows.length > 0 verified above
  return table.rows[0]!.formatting?.header === true;
}

/**
 * Get all header rows from a table
 *
 * @param table - The table to search
 * @returns Array of header rows
 */
export function getHeaderRows(table: Table): TableRow[] {
  return table.rows.filter((row) => row.formatting?.header === true);
}

/**
 * Check if table is a floating table
 *
 * @param table - The table to check
 * @returns true if table has floating properties
 */
export function isFloatingTable(table: Table): boolean {
  return table.formatting?.floating !== undefined;
}
