/**
 * Style Parser - Parse styles.xml with full inheritance resolution
 *
 * Parses all style types (paragraph, character, table, list) with
 * complete basedOn inheritance chain resolution.
 *
 * OOXML Reference:
 * - Style file is at: word/styles.xml
 * - Uses WordprocessingML namespace (w:)
 *
 * Style Cascade (lowest to highest priority):
 * 1. Document defaults (w:docDefaults)
 * 2. Parent style properties (w:basedOn chain)
 * 3. Current style properties
 * 4. Direct formatting in document
 */

import type {
  CellMargins,
  DocDefaults,
  Style,
  StyleDefinitions,
  StyleType,
  TableBorders,
  TableCellBorders,
  TableCellFormatting,
  TableFormatting,
  TableMeasurement,
  TableRowFormatting,
  Theme,
} from "../types/document";
import type { DeepReadonly } from "../types/documentModel";
import { writableCopy } from "../types/documentModel";
import {
  mergeParagraphFormatting,
  paragraphIndentGroups,
} from "../utils/paragraphFormattingMerge";
import { mergeTableRowFormatting } from "../utils/tableRowFormattingMerge";
import { mergeStyleTextFormatting } from "../utils/textFormattingMerge";
import { parseBorderSpec } from "./borderParser";
import { CAPTURE } from "./containerChildren";
import { resolveDefaultParagraphStyle } from "./defaultParagraphStyle";
import { paragraphNumberingReferenceId } from "./numberingReference";
import { parseParagraphProperties } from "./paragraphProperties";
import {
  ConditionalStyleTypeSchema,
  narrowEnum,
  StyleTypeSchema,
  TableAlignmentSchema,
  TableWidthTypeSchema,
  TextDirectionSchema,
} from "./parserEnums";
import { parseRunProperties, RUN_PROPERTY_OWNERS } from "./runParser";
import { parseShading } from "./shadingParser";
import { findChildAnySpelling } from "./strictNames";
import {
  parseTableLook,
  readTableRowHeight,
  tablePropertyAttributes,
} from "./tableParser";
import {
  findChild,
  findChildren,
  getAttribute,
  getLocalName,
  parseBooleanElement,
  parseNumericAttribute,
  parseOnOffValue,
  parseTableMeasurementValue,
  parseXmlDocument,
} from "./xmlParser";
import type { XmlElement } from "./xmlParser";

/**
 * Style map keyed by styleId
 */
export type StyleMap = Map<string, Style>;

export type ParsedStylesPackage = {
  styleDefinitions: StyleDefinitions;
  styles: StyleMap;
};
/**
 * Parse table measurement (width/height with type)
 */
function parseTableMeasurement(
  element: XmlElement | null,
): TableMeasurement | undefined {
  if (!element) {
    return undefined;
  }

  const rawType = getAttribute(element, "w", "type");
  const type =
    rawType === null ? "dxa" : narrowEnum(rawType, TableWidthTypeSchema);
  const w = type ? parseTableMeasurementValue(element, type) : undefined;

  if (w !== undefined && type) {
    return { value: w, type };
  }

  return undefined;
}

/**
 * Parse table borders
 */
function parseTableBorders(
  tblBorders: XmlElement | null,
): TableBorders | undefined {
  if (!tblBorders) {
    return undefined;
  }

  const borders: TableBorders = {};

  const top = parseBorderSpec(findChild(tblBorders, "w", "top"));
  if (top) {
    borders.top = top;
  }

  const bottom = parseBorderSpec(findChild(tblBorders, "w", "bottom"));
  if (bottom) {
    borders.bottom = bottom;
  }

  const left = parseBorderSpec(
    findChildAnySpelling(tblBorders, "CT_Border left"),
  );
  if (left) {
    borders.left = left;
  }

  const right = parseBorderSpec(
    findChildAnySpelling(tblBorders, "CT_Border right"),
  );
  if (right) {
    borders.right = right;
  }

  const insideH = parseBorderSpec(findChild(tblBorders, "w", "insideH"));
  if (insideH) {
    borders.insideH = insideH;
  }

  const insideV = parseBorderSpec(findChild(tblBorders, "w", "insideV"));
  if (insideV) {
    borders.insideV = insideV;
  }

  return Object.keys(borders).length > 0 ? borders : undefined;
}

/** Parse cell-only diagonal borders in addition to the shared table sides. */
function parseTableCellBorders(
  tcBorders: XmlElement | null,
): TableCellBorders | undefined {
  if (!tcBorders) {
    return undefined;
  }

  const borders: TableCellBorders = { ...parseTableBorders(tcBorders) };
  const topLeftToBottomRight = parseBorderSpec(
    findChild(tcBorders, "w", "tl2br"),
  );
  if (topLeftToBottomRight) {
    borders.topLeftToBottomRight = topLeftToBottomRight;
  }

  const topRightToBottomLeft = parseBorderSpec(
    findChild(tcBorders, "w", "tr2bl"),
  );
  if (topRightToBottomLeft) {
    borders.topRightToBottomLeft = topRightToBottomLeft;
  }

  return Object.keys(borders).length > 0 ? borders : undefined;
}

/**
 * Parse cell margins
 */
function parseCellMargins(
  tblCellMar: XmlElement | null,
): CellMargins | undefined {
  if (!tblCellMar) {
    return undefined;
  }

  const margins: CellMargins = {};

  const top = parseTableMeasurement(findChild(tblCellMar, "w", "top"));
  if (top) {
    margins.top = top;
  }

  const bottom = parseTableMeasurement(findChild(tblCellMar, "w", "bottom"));
  if (bottom) {
    margins.bottom = bottom;
  }

  const left = parseTableMeasurement(
    findChildAnySpelling(tblCellMar, "CT_TblWidth left"),
  );
  if (left) {
    margins.left = left;
  }

  const right = parseTableMeasurement(
    findChildAnySpelling(tblCellMar, "CT_TblWidth right"),
  );
  if (right) {
    margins.right = right;
  }

  return Object.keys(margins).length > 0 ? margins : undefined;
}

/**
 * Parse table formatting properties (w:tblPr)
 */
function parseTableProperties(
  tblPr: XmlElement | null,
  _theme: DeepReadonly<Theme> | null,
): TableFormatting | undefined {
  if (!tblPr) {
    return undefined;
  }

  const formatting: TableFormatting = {};

  // Table width
  const tblW = findChild(tblPr, "w", "tblW");
  if (tblW) {
    const widthResult = parseTableMeasurement(tblW);
    if (widthResult) {
      formatting.width = widthResult;
    }
  }

  // Table placement (w:jc), narrowed against `ST_JcTable`.
  const justification = narrowEnum(
    getAttribute(findChild(tblPr, "w", "jc"), "w", "val"),
    TableAlignmentSchema,
  );
  if (justification) {
    formatting.justification = justification;
  }

  // Cell spacing
  const tblCellSpacing = findChild(tblPr, "w", "tblCellSpacing");
  if (tblCellSpacing) {
    const cellSpacingResult = parseTableMeasurement(tblCellSpacing);
    if (cellSpacingResult) {
      formatting.cellSpacing = cellSpacingResult;
    }
  }

  // Table indent
  const tblInd = findChild(tblPr, "w", "tblInd");
  if (tblInd) {
    const indentResult = parseTableMeasurement(tblInd);
    if (indentResult) {
      formatting.indent = indentResult;
    }
  }

  // Table borders
  const tblBorders = findChild(tblPr, "w", "tblBorders");
  if (tblBorders) {
    const bordersResult = parseTableBorders(tblBorders);
    if (bordersResult) {
      formatting.borders = bordersResult;
    }
  }

  // Cell margins
  const tblCellMar = findChild(tblPr, "w", "tblCellMar");
  if (tblCellMar) {
    const marginsResult = parseCellMargins(tblCellMar);
    if (marginsResult) {
      formatting.cellMargins = marginsResult;
    }
  }

  // Table layout
  const tblLayout = findChild(tblPr, "w", "tblLayout");
  if (tblLayout) {
    const val = getAttribute(tblLayout, "w", "type");
    if (val === "fixed" || val === "autofit") {
      formatting.layout = val;
    }
  }

  // Table style
  const tblStyle = findChild(tblPr, "w", "tblStyle");
  if (tblStyle) {
    const val = getAttribute(tblStyle, "w", "val");
    if (val) {
      formatting.styleId = val;
    }
  }

  // Table look
  const tblLook = findChild(tblPr, "w", "tblLook");
  if (tblLook) {
    const lookResult = parseTableLook(tblLook);
    if (lookResult) {
      formatting.look = lookResult;
    }
  }

  // Shading
  const shd = findChild(tblPr, "w", "shd");
  if (shd) {
    const shadingResult = parseShading(shd);
    if (shadingResult) {
      formatting.shading = shadingResult;
    }
  }

  // Bidi
  const bidiVisual = findChild(tblPr, "w", "bidiVisual");
  if (bidiVisual) {
    formatting.bidi = parseBooleanElement(bidiVisual);
  }

  return Object.keys(formatting).length > 0 ? formatting : undefined;
}

/**
 * Parse table row formatting properties (w:trPr)
 */
function parseTableRowProperties(
  trPr: XmlElement | null,
): TableRowFormatting | undefined {
  if (!trPr) {
    return undefined;
  }

  const formatting: TableRowFormatting = tablePropertyAttributes(trPr);

  // Row height
  const trHeight = findChild(trPr, "w", "trHeight");
  if (trHeight && readTableRowHeight(trHeight, formatting) === CAPTURE) {
    // An explicit automatic height replaces a parent style's fixed height.
    formatting.height = { value: 0, type: "dxa" };
  }

  // Header row
  const tblHeader = findChild(trPr, "w", "tblHeader");
  if (tblHeader) {
    formatting.header = parseBooleanElement(tblHeader);
  }

  // Can't split
  const cantSplit = findChild(trPr, "w", "cantSplit");
  if (cantSplit) {
    formatting.cantSplit = parseBooleanElement(cantSplit);
  }

  // Row placement (w:jc), the same `ST_JcTable` the table's own carries.
  const justification = narrowEnum(
    getAttribute(findChild(trPr, "w", "jc"), "w", "val"),
    TableAlignmentSchema,
  );
  if (justification) {
    formatting.justification = justification;
  }

  // Hidden
  const hidden = findChild(trPr, "w", "hidden");
  if (hidden) {
    formatting.hidden = parseBooleanElement(hidden);
  }

  return Object.keys(formatting).length > 0 ? formatting : undefined;
}

/**
 * Parse table cell formatting properties (w:tcPr)
 */
function parseTableCellProperties(
  tcPr: XmlElement | null,
  _theme: DeepReadonly<Theme> | null,
): TableCellFormatting | undefined {
  if (!tcPr) {
    return undefined;
  }

  const formatting: TableCellFormatting = tablePropertyAttributes(tcPr);

  // Cell width
  const tcW = findChild(tcPr, "w", "tcW");
  if (tcW) {
    const widthResult = parseTableMeasurement(tcW);
    if (widthResult) {
      formatting.width = widthResult;
    }
  }

  // Cell borders
  const tcBorders = findChild(tcPr, "w", "tcBorders");
  if (tcBorders) {
    const bordersResult = parseTableCellBorders(tcBorders);
    if (bordersResult) {
      formatting.borders = bordersResult;
    }
  }

  // Cell margins
  const tcMar = findChild(tcPr, "w", "tcMar");
  if (tcMar) {
    const marginsResult = parseCellMargins(tcMar);
    if (marginsResult) {
      formatting.margins = marginsResult;
    }
  }

  // Shading
  const shd = findChild(tcPr, "w", "shd");
  if (shd) {
    const shadingResult = parseShading(shd);
    if (shadingResult) {
      formatting.shading = shadingResult;
    }
  }

  // Vertical alignment
  const vAlign = findChild(tcPr, "w", "vAlign");
  if (vAlign) {
    const val = getAttribute(vAlign, "w", "val");
    if (val === "top" || val === "center" || val === "bottom") {
      formatting.verticalAlign = val;
    }
  }

  // Text direction
  const textDirection = findChild(tcPr, "w", "textDirection");
  if (textDirection) {
    const val = narrowEnum(
      getAttribute(textDirection, "w", "val"),
      TextDirectionSchema,
    );
    if (val) {
      formatting.textDirection = val;
    }
  }

  // Grid span (horizontal merge)
  const gridSpan = findChild(tcPr, "w", "gridSpan");
  if (gridSpan) {
    const val = parseNumericAttribute(gridSpan, "w", "val");
    if (val !== undefined) {
      formatting.gridSpan = val;
    }
  }

  // Vertical merge
  const vMerge = findChild(tcPr, "w", "vMerge");
  if (vMerge) {
    const val = getAttribute(vMerge, "w", "val");
    formatting.vMerge = val === "restart" ? "restart" : "continue";
  }

  // Fit text
  const tcFitText = findChild(tcPr, "w", "tcFitText");
  if (tcFitText) {
    formatting.fitText = parseBooleanElement(tcFitText);
  }

  // No wrap
  const noWrap = findChild(tcPr, "w", "noWrap");
  if (noWrap) {
    formatting.noWrap = parseBooleanElement(noWrap);
  }

  // Hide mark
  const hideMark = findChild(tcPr, "w", "hideMark");
  if (hideMark) {
    formatting.hideMark = parseBooleanElement(hideMark);
  }

  return Object.keys(formatting).length > 0 ? formatting : undefined;
}

type StyleChildren = {
  basedOn?: XmlElement;
  hidden?: XmlElement;
  link?: XmlElement;
  name?: XmlElement;
  next?: XmlElement;
  personal?: XmlElement;
  pPr?: XmlElement;
  qFormat?: XmlElement;
  rPr?: XmlElement;
  semiHidden?: XmlElement;
  tblPr?: XmlElement;
  tblStylePrs: XmlElement[];
  tcPr?: XmlElement;
  trPr?: XmlElement;
  uiPriority?: XmlElement;
  unhideWhenUsed?: XmlElement;
};

function collectStyleChildren(styleEl: XmlElement): StyleChildren {
  const children: StyleChildren = { tblStylePrs: [] };

  for (const child of styleEl.elements ?? []) {
    if (child.type !== "element") {
      continue;
    }

    switch (getLocalName(child.name || "")) {
      case "basedOn":
        children.basedOn ??= child;
        break;
      case "hidden":
        children.hidden ??= child;
        break;
      case "link":
        children.link ??= child;
        break;
      case "name":
        children.name ??= child;
        break;
      case "next":
        children.next ??= child;
        break;
      case "personal":
        children.personal ??= child;
        break;
      case "pPr":
        children.pPr ??= child;
        break;
      case "qFormat":
        children.qFormat ??= child;
        break;
      case "rPr":
        children.rPr ??= child;
        break;
      case "semiHidden":
        children.semiHidden ??= child;
        break;
      case "tblPr":
        children.tblPr ??= child;
        break;
      case "tblStylePr":
        children.tblStylePrs.push(child);
        break;
      case "tcPr":
        children.tcPr ??= child;
        break;
      case "trPr":
        children.trPr ??= child;
        break;
      case "uiPriority":
        children.uiPriority ??= child;
        break;
      case "unhideWhenUsed":
        children.unhideWhenUsed ??= child;
        break;
    }
  }

  return children;
}

/**
 * Parse a single style element (w:style)
 */
function parseStyle(
  styleEl: XmlElement,
  theme: DeepReadonly<Theme> | null,
): Style {
  const rawType = getAttribute(styleEl, "w", "type");
  const style: Style = {
    styleId: getAttribute(styleEl, "w", "styleId") ?? "",
    type: narrowEnum(rawType, StyleTypeSchema) ?? "paragraph",
  };

  // Default flag
  const defaultAttr = getAttribute(styleEl, "w", "default");
  if (defaultAttr) {
    style.default = parseOnOffValue(defaultAttr) ?? false;
  }

  const children = collectStyleChildren(styleEl);

  // Name
  const nameEl = children.name;
  if (nameEl) {
    const nameVal = getAttribute(nameEl, "w", "val");
    if (nameVal) {
      style.name = nameVal;
    }
  }

  // Based on (inheritance)
  const basedOn = children.basedOn;
  if (basedOn) {
    const basedOnVal = getAttribute(basedOn, "w", "val");
    if (basedOnVal) {
      style.basedOn = basedOnVal;
    }
  }

  // Next style
  const next = children.next;
  if (next) {
    const nextVal = getAttribute(next, "w", "val");
    if (nextVal) {
      style.next = nextVal;
    }
  }

  // Linked style
  const link = children.link;
  if (link) {
    const linkVal = getAttribute(link, "w", "val");
    if (linkVal) {
      style.link = linkVal;
    }
  }

  // UI Priority
  const uiPriority = children.uiPriority;
  if (uiPriority) {
    const val = parseNumericAttribute(uiPriority, "w", "val");
    if (val !== undefined) {
      style.uiPriority = val;
    }
  }

  // Hidden/Semi-hidden
  const hidden = children.hidden;
  if (hidden) {
    style.hidden = parseBooleanElement(hidden);
  }

  const semiHidden = children.semiHidden;
  if (semiHidden) {
    style.semiHidden = parseBooleanElement(semiHidden);
  }

  // Unhide when used
  const unhideWhenUsed = children.unhideWhenUsed;
  if (unhideWhenUsed) {
    style.unhideWhenUsed = parseBooleanElement(unhideWhenUsed);
  }

  // Quick format
  const qFormat = children.qFormat;
  if (qFormat) {
    style.qFormat = parseBooleanElement(qFormat);
  }

  // Personal/custom style
  const personal = children.personal;
  if (personal) {
    style.personal = parseBooleanElement(personal);
  }

  // Paragraph properties
  const pPr = children.pPr;
  if (pPr) {
    const pPrResult = parseParagraphProperties(pPr, theme);
    if (pPrResult) {
      if (bindsStyleNumbering(style.type, pPrResult)) {
        pPrResult.numberingStyleIndentOverrides =
          paragraphIndentGroups(pPrResult);
      }
      style.pPr = pPrResult;
    }
  }

  // Run properties
  const rPr = children.rPr;
  if (rPr) {
    const rPrResult = parseRunProperties(
      rPr,
      theme,
      RUN_PROPERTY_OWNERS.standalone,
    );
    if (rPrResult) {
      style.rPr = rPrResult;
    }
  }

  // Table properties (for table styles)
  const tblPr = children.tblPr;
  if (tblPr) {
    const tblPrResult = parseTableProperties(tblPr, theme);
    if (tblPrResult) {
      style.tblPr = tblPrResult;
    }
  }

  // Table row properties
  const trPr = children.trPr;
  if (trPr) {
    const trPrResult = parseTableRowProperties(trPr);
    if (trPrResult) {
      style.trPr = trPrResult;
    }
  }

  // Table cell properties
  const tcPr = children.tcPr;
  if (tcPr) {
    const tcPrResult = parseTableCellProperties(tcPr, theme);
    if (tcPrResult) {
      style.tcPr = tcPrResult;
    }
  }

  // Table style conditional formatting (tblStylePr)
  const tblStylePrs = children.tblStylePrs;
  if (tblStylePrs.length > 0) {
    style.tblStylePr = [];

    for (const tblStylePr of tblStylePrs) {
      const conditionalType = narrowEnum(
        getAttribute(tblStylePr, "w", "type"),
        ConditionalStyleTypeSchema,
      );
      if (conditionalType) {
        const conditionalStyle: NonNullable<Style["tblStylePr"]>[number] = {
          type: conditionalType,
        };

        const condPPr = findChild(tblStylePr, "w", "pPr");
        if (condPPr) {
          const condPPrResult = parseParagraphProperties(condPPr, theme);
          if (condPPrResult) {
            conditionalStyle.pPr = condPPrResult;
          }
        }

        const condRPr = findChild(tblStylePr, "w", "rPr");
        if (condRPr) {
          const condRPrResult = parseRunProperties(
            condRPr,
            theme,
            RUN_PROPERTY_OWNERS.standalone,
          );
          if (condRPrResult) {
            conditionalStyle.rPr = condRPrResult;
          }
        }

        const condTblPr = findChild(tblStylePr, "w", "tblPr");
        if (condTblPr) {
          const condTblPrResult = parseTableProperties(condTblPr, theme);
          if (condTblPrResult) {
            conditionalStyle.tblPr = condTblPrResult;
          }
        }

        const condTrPr = findChild(tblStylePr, "w", "trPr");
        if (condTrPr) {
          const condTrPrResult = parseTableRowProperties(condTrPr);
          if (condTrPrResult) {
            conditionalStyle.trPr = condTrPrResult;
          }
        }

        const condTcPr = findChild(tblStylePr, "w", "tcPr");
        if (condTcPr) {
          const condTcPrResult = parseTableCellProperties(condTcPr, theme);
          if (condTcPrResult) {
            conditionalStyle.tcPr = condTcPrResult;
          }
        }

        style.tblStylePr.push(conditionalStyle);
      }
    }
  }

  return style;
}

/**
 * Parse document defaults (w:docDefaults)
 */
function parseDocDefaults(
  docDefaults: XmlElement | null,
  theme: DeepReadonly<Theme> | null,
): DocDefaults | undefined {
  if (!docDefaults) {
    return undefined;
  }

  const result: DocDefaults = {};

  // Default run properties
  const rPrDefault = findChild(docDefaults, "w", "rPrDefault");
  if (rPrDefault) {
    const rPr = findChild(rPrDefault, "w", "rPr");
    if (rPr) {
      const rPrResult = parseRunProperties(
        rPr,
        theme,
        RUN_PROPERTY_OWNERS.standalone,
      );
      if (rPrResult) {
        result.rPr = rPrResult;
      }
    }
  }

  // Default paragraph properties
  const pPrDefault = findChild(docDefaults, "w", "pPrDefault");
  if (pPrDefault) {
    const pPr = findChild(pPrDefault, "w", "pPr");
    if (pPr) {
      const pPrResult = parseParagraphProperties(pPr, theme);
      if (pPrResult) {
        result.pPr = pPrResult;
      }
    }
  }

  // Return the (possibly empty) defaults whenever the `<w:docDefaults>` element
  // is present, so callers can distinguish "document declares empty defaults"
  // (zero spacing / single line) from "no docDefaults at all". The early guard
  // above already returns undefined for an absent element
  // (eigenpal/docx-editor#909).
  return result;
}

/** A paragraph style that binds a list starts its own indent overrides. */
export const bindsStyleNumbering = (type: Style["type"], pPr: Style["pPr"]) =>
  type === "paragraph" && pPr?.numPr?.kind === "reference";

/**
 * The base paragraph formatting a style builds on. A style that states
 * `w:numId w:val="0"` (ECMA-376 §17.9.18) removes the numbering its base
 * carries, and with it the leading and first-line indents that position the
 * removed marker: the style keeps only the `w:ind` it states itself, as a
 * paragraph that removes its style's numbering does. The trailing indent does
 * not position a marker and stays.
 */
export function baseUnderNumberingRemoval(
  base: Style["pPr"],
  style: Style["pPr"],
): Style["pPr"] {
  if (
    base === undefined ||
    style?.numPr?.kind !== "none" ||
    paragraphNumberingReferenceId(base.numPr) === undefined
  ) {
    return base;
  }
  const {
    indentLeft: _indentLeft,
    indentFirstLine: _indentFirstLine,
    hangingIndent: _hangingIndent,
    ...kept
  } = base;
  return kept;
}

/**
 * Resolve style inheritance chain
 */
export function resolveStyleInheritance(
  style: Style,
  styleMap: StyleMap,
  visited: Set<string> = new Set<string>(),
): Style {
  // Prevent circular inheritance
  if (visited.has(style.styleId)) {
    return style;
  }
  visited.add(style.styleId);

  // If no basedOn, return as-is
  if (!style.basedOn) {
    return style;
  }

  // Get parent style
  const parentStyle = styleMap.get(style.basedOn);
  if (!parentStyle) {
    return style;
  }

  // Recursively resolve parent
  const resolvedParent = resolveStyleInheritance(
    parentStyle,
    styleMap,
    visited,
  );

  return inheritStyle(style, resolvedParent);
}

/** Apply one style to its already resolved parent. */
export function inheritStyle(style: Style, resolvedParent: Style): Style {
  const resolved: Style = { ...style };

  // The resolved style owns its values: the merges share them with the
  // parent and the style they were read from.
  const mergedPPr = mergeParagraphFormatting(
    baseUnderNumberingRemoval(resolvedParent.pPr, style.pPr),
    style.pPr,
  );
  if (mergedPPr) {
    const formatting = writableCopy<NonNullable<Style["pPr"]>>(mergedPPr);
    const inheritedOverrides =
      resolvedParent.pPr?.numberingStyleIndentOverrides;
    if (formatting.numPr?.kind !== "reference") {
      delete formatting.numberingStyleIndentOverrides;
    } else if (
      inheritedOverrides &&
      !style.pPr?.numberingStyleIndentOverrides
    ) {
      const own = paragraphIndentGroups(style.pPr);
      formatting.numberingStyleIndentOverrides = {
        left: inheritedOverrides.left || own.left,
        firstLine: inheritedOverrides.firstLine || own.firstLine,
      };
    }
    resolved.pPr = formatting;
  }

  const mergedRPr = mergeStyleTextFormatting(resolvedParent.rPr, style.rPr);
  if (mergedRPr) {
    resolved.rPr = writableCopy<NonNullable<Style["rPr"]>>(mergedRPr);
  }

  // Merge table properties if this is a table style
  if (style.type === "table") {
    const tblPr = mergeTableFormatting(resolvedParent.tblPr, style.tblPr);
    if (tblPr) {
      resolved.tblPr = tblPr;
    }
    const trPr = mergeTableRowFormatting(resolvedParent.trPr, style.trPr);
    if (trPr) {
      resolved.trPr = trPr;
    }
    const tcPr = mergeTableCellFormatting(resolvedParent.tcPr, style.tcPr);
    if (tcPr) {
      resolved.tcPr = tcPr;
    }
    const tblStylePr = mergeTableStyleConditionals(
      resolvedParent.tblStylePr,
      style.tblStylePr,
    );
    if (tblStylePr) {
      resolved.tblStylePr = tblStylePr;
    }
  }

  return resolved;
}

type ConditionalTableStyle = NonNullable<Style["tblStylePr"]>[number];

function mergeTableFormatting(
  parent: TableFormatting | undefined,
  child: TableFormatting | undefined,
): TableFormatting | undefined {
  if (!parent && !child) {
    return undefined;
  }
  const tblPr: TableFormatting = { ...parent, ...child };
  const borders = mergeSides(parent?.borders, child?.borders);
  if (borders) {
    tblPr.borders = borders;
  }
  const cellMargins = mergeSides(parent?.cellMargins, child?.cellMargins);
  if (cellMargins) {
    tblPr.cellMargins = cellMargins;
  }
  return tblPr;
}

function mergeTableCellFormatting(
  parent: TableCellFormatting | undefined,
  child: TableCellFormatting | undefined,
): TableCellFormatting | undefined {
  if (!parent && !child) {
    return undefined;
  }
  const tcPr: TableCellFormatting = { ...parent, ...child };
  const borders = mergeSides(parent?.borders, child?.borders);
  if (borders) {
    tcPr.borders = borders;
  }
  const margins = mergeSides(parent?.margins, child?.margins);
  if (margins) {
    tcPr.margins = margins;
  }
  return tcPr;
}

function mergeConditionalTableStyle(
  parent: ConditionalTableStyle,
  child: ConditionalTableStyle,
): ConditionalTableStyle {
  const merged: ConditionalTableStyle = { type: child.type };
  const mergedPPr = mergeParagraphFormatting(parent.pPr, child.pPr);
  if (mergedPPr) {
    merged.pPr = writableCopy<NonNullable<Style["pPr"]>>(mergedPPr);
  }
  const mergedRPr = mergeStyleTextFormatting(parent.rPr, child.rPr);
  if (mergedRPr) {
    merged.rPr = writableCopy<NonNullable<Style["rPr"]>>(mergedRPr);
  }
  const mergedTblPr = mergeTableFormatting(parent.tblPr, child.tblPr);
  if (mergedTblPr) {
    merged.tblPr = mergedTblPr;
  }
  const mergedTrPr = mergeTableRowFormatting(parent.trPr, child.trPr);
  if (mergedTrPr) {
    merged.trPr = mergedTrPr;
  }
  const mergedTcPr = mergeTableCellFormatting(parent.tcPr, child.tcPr);
  if (mergedTcPr) {
    merged.tcPr = mergedTcPr;
  }
  return merged;
}

function mergeTableStyleConditionals(
  parent: Style["tblStylePr"],
  child: Style["tblStylePr"],
): Style["tblStylePr"] {
  if (!parent?.length && !child?.length) {
    return undefined;
  }
  const byType = new Map<
    ConditionalTableStyle["type"],
    ConditionalTableStyle
  >();
  for (const entry of parent ?? []) {
    byType.set(entry.type, writableCopy<ConditionalTableStyle>(entry));
  }
  for (const entry of child ?? []) {
    const inherited = byType.get(entry.type);
    byType.set(
      entry.type,
      inherited
        ? mergeConditionalTableStyle(inherited, entry)
        : writableCopy<ConditionalTableStyle>(entry),
    );
  }
  return Array.from(byType.values());
}

/**
 * Each child of `w:tblBorders`, `w:tcBorders`, `w:tblCellMar` and `w:tcMar` is
 * its own property, so a style that states one side inherits the others from
 * its `w:basedOn` parent (ECMA-376 §17.7.4.3).
 */
function mergeSides<T extends object>(
  parent: T | undefined,
  child: T | undefined,
): T | undefined {
  if (!parent || !child) {
    return child ?? parent;
  }
  return { ...parent, ...child };
}

/**
 * Parse styles.xml content
 *
 * @param stylesXml - XML content of styles.xml
 * @param theme - Parsed theme for resolving theme references
 * @returns StyleMap with resolved inheritance
 */
export function parseStyles(
  stylesXml: string,
  theme: DeepReadonly<Theme> | null,
): StyleMap {
  const doc = parseXmlDocument(stylesXml);
  if (!doc) {
    return new Map();
  }

  return parseStylesFromDocument(doc, theme);
}

function parseStylesFromDocument(
  doc: XmlElement,
  theme: DeepReadonly<Theme> | null,
): StyleMap {
  const styleMap: StyleMap = new Map();

  try {
    // First pass: parse all styles without inheritance resolution
    const styleElements = findChildren(doc, "w", "style");
    for (const styleEl of styleElements) {
      const style = parseStyle(styleEl, theme);
      if (style.styleId) {
        styleMap.set(style.styleId, style);
      }
    }

    // Second pass: resolve inheritance
    const authoredStyles = new Map(styleMap);
    for (const [styleId, style] of authoredStyles) {
      styleMap.set(styleId, resolveStyleInheritance(style, authoredStyles));
    }
  } catch {
    // Malformed style inheritance leaves unresolved styles in place.
  }

  return styleMap;
}

/**
 * Parse complete style definitions including docDefaults
 *
 * @param stylesXml - XML content of styles.xml
 * @param theme - Parsed theme for resolving theme references
 * @returns StyleDefinitions with docDefaults and resolved styles
 */
export function parseStyleDefinitions(
  stylesXml: string,
  theme: DeepReadonly<Theme> | null,
  resolvedStyles?: StyleMap,
): StyleDefinitions {
  const doc = parseXmlDocument(stylesXml);
  if (!doc) {
    return { styles: [] };
  }

  return parseStyleDefinitionsFromDocument(doc, theme, resolvedStyles);
}

function parseStyleDefinitionsFromDocument(
  doc: XmlElement,
  theme: DeepReadonly<Theme> | null,
  resolvedStyles?: StyleMap,
): StyleDefinitions {
  const result: StyleDefinitions = {
    styles: [],
  };

  try {
    // Parse document defaults
    const docDefaultsEl = findChild(doc, "w", "docDefaults");
    const parsedDocDefaults = parseDocDefaults(docDefaultsEl, theme);
    if (parsedDocDefaults) {
      result.docDefaults = parsedDocDefaults;
    }

    // Parse latent styles
    const latentStylesEl = findChild(doc, "w", "latentStyles");
    if (latentStylesEl) {
      const latentStyles: NonNullable<StyleDefinitions["latentStyles"]> = {
        defLockedState:
          parseOnOffValue(
            getAttribute(latentStylesEl, "w", "defLockedState"),
          ) ?? false,
        defSemiHidden:
          parseOnOffValue(getAttribute(latentStylesEl, "w", "defSemiHidden")) ??
          false,
        defUnhideWhenUsed:
          parseOnOffValue(
            getAttribute(latentStylesEl, "w", "defUnhideWhenUsed"),
          ) ?? false,
        defQFormat:
          parseOnOffValue(getAttribute(latentStylesEl, "w", "defQFormat")) ??
          false,
      };
      const defUIPriority = parseNumericAttribute(
        latentStylesEl,
        "w",
        "defUIPriority",
      );
      if (defUIPriority !== undefined) {
        latentStyles.defUIPriority = defUIPriority;
      }
      const count = parseNumericAttribute(latentStylesEl, "w", "count");
      if (count !== undefined) {
        latentStyles.count = count;
      }
      result.latentStyles = latentStyles;
    }

    // Parse styles with full inheritance resolution
    const styleMap = resolvedStyles ?? parseStylesFromDocument(doc, theme);
    result.styles = Array.from(styleMap.values());
  } catch {
    // Malformed styles return the partial definitions parsed so far.
  }

  return result;
}

export function parseStylesPackage(
  stylesXml: string,
  theme: DeepReadonly<Theme> | null,
): ParsedStylesPackage {
  const doc = parseXmlDocument(stylesXml);
  if (!doc) {
    return {
      styleDefinitions: { styles: [] },
      styles: new Map(),
    };
  }

  const styles = parseStylesFromDocument(doc, theme);
  return {
    styleDefinitions: parseStyleDefinitionsFromDocument(doc, theme, styles),
    styles,
  };
}

/**
 * Get the resolved properties for a style
 *
 * @param styleId - Style ID to look up
 * @param styleMap - Style map from parseStyles
 * @returns Resolved style or undefined
 */
export function getResolvedStyle(
  styleId: string,
  styleMap: StyleMap,
): Style | undefined {
  return styleMap.get(styleId);
}

/**
 * Get the default paragraph style
 */
export function getDefaultParagraphStyle(
  styleMap: StyleMap,
): Style | undefined {
  return resolveDefaultParagraphStyle(styleMap.values());
}

/**
 * Get the default character style
 */
export function getDefaultCharacterStyle(
  styleMap: StyleMap,
): Style | undefined {
  for (const style of styleMap.values()) {
    if (style.type === "character" && style.default) {
      return style;
    }
  }
  return undefined;
}

/**
 * Get all styles of a specific type
 */
export function getStylesByType(styleMap: StyleMap, type: StyleType): Style[] {
  const result: Style[] = [];
  for (const style of styleMap.values()) {
    if (style.type === type) {
      result.push(style);
    }
  }
  return result;
}
