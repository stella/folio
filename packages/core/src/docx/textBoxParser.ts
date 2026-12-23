/**
 * Text Box Parser - Parse floating text box containers
 *
 * Text boxes in DOCX are implemented as shapes (wps:wsp) with text body content (wps:txbx).
 * The text body contains w:txbxContent which holds paragraphs and tables like the main document.
 *
 * OOXML Structure:
 * w:drawing
 *   └── wp:inline or wp:anchor
 *       └── a:graphic
 *           └── a:graphicData
 *               └── wps:wsp (shape)
 *                   ├── wps:cNvSpPr (non-visual properties)
 *                   ├── wps:spPr (shape properties)
 *                   │   ├── a:xfrm (transform: position, size)
 *                   │   ├── a:prstGeom (preset geometry - typically "rect" for text boxes)
 *                   │   ├── a:solidFill / a:noFill (fill)
 *                   │   └── a:ln (outline)
 *                   ├── wps:txbx (text box container)
 *                   │   └── w:txbxContent (text content)
 *                   │       ├── w:p (paragraphs)
 *                   │       └── w:tbl (tables)
 *                   └── wps:bodyPr (body properties - margins, text direction, etc.)
 *
 * EMU (English Metric Units): 914400 EMU = 1 inch
 */

import type {
  ImagePosition,
  ImageSize,
  ImageWrap,
  MediaFile,
  Paragraph,
  RelationshipMap,
  ShapeTextBody,
  Table,
  TextBox,
  Theme,
} from "../types/document";
import type { DeepReadonly } from "../types/documentModel";
import { emuToPixels } from "../utils/units";
import {
  parseDrawingAnchor,
  WORDPROCESSING_DRAWING_NAMESPACE_URIS,
} from "./drawingAnchor";
import {
  parseAnchorPosition,
  parseAnchorWrap,
  parseFill,
  parseInlineWrap,
  parseOutline,
  resolveColorValueToHex,
} from "./drawingUtils";
import { parseNonVisualDrawingNames } from "./nonVisualDrawingProps";
import type { NumberingMap } from "./numberingParser";
import type { ParseContext } from "./parseContext";
import { narrowEnum, ShapeTypeSchema } from "./parserEnums";
import type { PreviewLedger } from "./previewBudget";
import type { StyleMap } from "./styleParser";
import {
  findChildByLocalName,
  findChildByNamespaceUri,
  findChildrenByLocalName,
  findChildrenByNamespaceUri,
  findDeep,
  getAttribute,
  getChildElements,
  getLocalName,
  parseNumericAttribute,
  parseOnOffAttribute,
  WORDPROCESSINGML_NAMESPACE_URIS,
} from "./xmlParser";
import type { XmlElement } from "./xmlParser";

const DRAWINGML_MAIN_NAMESPACE_URIS = new Set([
  "http://schemas.openxmlformats.org/drawingml/2006/main",
  "http://purl.oclc.org/ooxml/drawingml/main",
]);
const WORDPROCESSING_SHAPE_NAMESPACE_URIS = new Set([
  "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
]);

// ============================================================================
// CONSTANTS
// ============================================================================

/** Default text box margins in EMUs (0.1 inch) */
const DEFAULT_MARGIN_EMU = 91_440;

const parseTextBoxVerticalAlign = (
  value: string | null,
): ShapeTextBody["anchor"] | undefined => {
  switch (value) {
    case "t":
      return "top";
    case "ctr":
      return "middle";
    case "b":
      return "bottom";
    case "dist":
      return "distributed";
    case "just":
      return "justified";
    default:
      return undefined;
  }
};

// ============================================================================
// BODY PROPERTIES PARSING
// ============================================================================

/**
 * Parse text body properties from wps:bodyPr
 * Returns margins/insets for the text box
 */
function parseBodyProperties(bodyPr: XmlElement | null): {
  margins?: TextBox["margins"];
  autoFit?: ShapeTextBody["autoFit"];
  textWrap?: ShapeTextBody["textWrap"];
  verticalAlign?: ShapeTextBody["anchor"];
  wordArt?: ShapeTextBody["wordArt"];
} {
  if (!bodyPr) {
    return {};
  }

  const result: {
    margins?: TextBox["margins"];
    autoFit?: ShapeTextBody["autoFit"];
    textWrap?: ShapeTextBody["textWrap"];
    verticalAlign?: ShapeTextBody["anchor"];
    wordArt?: ShapeTextBody["wordArt"];
  } = {};

  const textWrap = getAttribute(bodyPr, null, "wrap");
  if (textWrap === "none" || textWrap === "square") {
    result.textWrap = textWrap;
  }

  if (findChildByLocalName(bodyPr, "spAutoFit")) {
    result.autoFit = "shape";
  } else if (findChildByLocalName(bodyPr, "normAutofit")) {
    result.autoFit = "normal";
  } else if (findChildByLocalName(bodyPr, "noAutofit")) {
    result.autoFit = "none";
  }

  const verticalAlign = parseTextBoxVerticalAlign(
    getAttribute(bodyPr, null, "anchor"),
  );
  if (verticalAlign) {
    result.verticalAlign = verticalAlign;
  }

  const fromWordArt = parseOnOffAttribute(bodyPr, null, "fromWordArt");
  const warp = findChildByNamespaceUri(
    bodyPr,
    DRAWINGML_MAIN_NAMESPACE_URIS,
    "prstTxWarp",
  );
  if (fromWordArt !== undefined || warp) {
    const adjustments = warp
      ? findChildrenByNamespaceUri(
          findChildByNamespaceUri(warp, DRAWINGML_MAIN_NAMESPACE_URIS, "avLst"),
          DRAWINGML_MAIN_NAMESPACE_URIS,
          "gd",
        )
          .map((adjustment) => {
            const name = getAttribute(adjustment, null, "name");
            const formula = getAttribute(adjustment, null, "fmla");
            return name !== null && formula !== null
              ? { name, formula }
              : undefined;
          })
          .filter(
            (adjustment): adjustment is { name: string; formula: string } =>
              adjustment !== undefined,
          )
      : [];
    const preset = warp ? getAttribute(warp, null, "prst") : null;
    result.wordArt = {
      ...(fromWordArt !== undefined ? { fromWordArt } : {}),
      ...(preset !== null ? { preset } : {}),
      ...(adjustments.length > 0 ? { adjustments } : {}),
    };
  }

  // Margins (insets) in EMUs
  const lIns = parseNumericAttribute(bodyPr, null, "lIns");
  const rIns = parseNumericAttribute(bodyPr, null, "rIns");
  const tIns = parseNumericAttribute(bodyPr, null, "tIns");
  const bIns = parseNumericAttribute(bodyPr, null, "bIns");

  if (
    lIns !== undefined ||
    rIns !== undefined ||
    tIns !== undefined ||
    bIns !== undefined
  ) {
    result.margins = {
      ...(lIns !== undefined ? { left: lIns } : {}),
      ...(rIns !== undefined ? { right: rIns } : {}),
      ...(tIns !== undefined ? { top: tIns } : {}),
      ...(bIns !== undefined ? { bottom: bIns } : {}),
    };
  }

  return result;
}

// ============================================================================
// CONTENT EXTRACTION
// ============================================================================

/**
 * Extract raw paragraph elements from w:txbxContent
 * Actual parsing happens via document parser to avoid circular dependencies
 */
export function extractTextBoxContentElements(txbxContent: XmlElement | null): {
  paragraphElements: XmlElement[];
  tableElements: XmlElement[];
} {
  if (!txbxContent) {
    return { paragraphElements: [], tableElements: [] };
  }

  const paragraphElements = findChildrenByLocalName(txbxContent, "p");
  const tableElements = findChildrenByLocalName(txbxContent, "tbl");

  return { paragraphElements, tableElements };
}

/**
 * Type for the paragraph parser function to avoid circular imports
 */
export type ParagraphParserFn = (
  node: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  options: { previews: PreviewLedger },
) => Paragraph;

/**
 * Type for the table parser function to avoid circular imports
 */
export type TableParserFn = (
  node: XmlElement,
  styles: StyleMap | null,
  theme: DeepReadonly<Theme> | null,
  numbering: NumberingMap | null,
  rels: RelationshipMap | null,
  media: Map<string, MediaFile> | null,
  options: { previews: PreviewLedger },
) => Table | undefined;

// ============================================================================
// TEXT BOX DETECTION
// ============================================================================

/**
 * The `wp:inline` or `wp:anchor` a drawing hangs off, resolved by namespace:
 * the `wp` prefix is the producer's choice and a package free to bind the
 * namespace elsewhere writes the same text box.
 */
const findDrawingContainer = (drawingEl: XmlElement): XmlElement | null =>
  findChildByNamespaceUri(
    drawingEl,
    WORDPROCESSING_DRAWING_NAMESPACE_URIS,
    "inline",
  ) ??
  findChildByNamespaceUri(
    drawingEl,
    WORDPROCESSING_DRAWING_NAMESPACE_URIS,
    "anchor",
  );

/**
 * Check if a drawing element contains a text box
 * Text boxes are shapes with wps:txbx content
 */
export function isTextBoxDrawing(drawingEl: XmlElement): boolean {
  const container = findDrawingContainer(drawingEl);

  if (!container) {
    return false;
  }

  const graphic = findChildByNamespaceUri(
    container,
    DRAWINGML_MAIN_NAMESPACE_URIS,
    "graphic",
  );
  if (!graphic) {
    return false;
  }

  const graphicData = findChildByNamespaceUri(
    graphic,
    DRAWINGML_MAIN_NAMESPACE_URIS,
    "graphicData",
  );
  if (!graphicData) {
    return false;
  }

  // Check for wps:wsp (shape) with text box content
  const wsp = findChildByNamespaceUri(
    graphicData,
    WORDPROCESSING_SHAPE_NAMESPACE_URIS,
    "wsp",
  );
  if (!wsp) {
    return false;
  }

  // Check for text box element
  const txbx = findChildByNamespaceUri(
    wsp,
    WORDPROCESSING_SHAPE_NAMESPACE_URIS,
    "txbx",
  );
  return txbx !== null;
}

/**
 * Check if a wps:wsp element is a text box
 */
export function isShapeTextBox(wsp: XmlElement): boolean {
  const txbx = findChildByNamespaceUri(
    wsp,
    WORDPROCESSING_SHAPE_NAMESPACE_URIS,
    "txbx",
  );
  return txbx !== null;
}

// ============================================================================
// MAIN PARSING FUNCTIONS
// ============================================================================

/**
 * Parse a text box from a w:drawing element
 *
 * This creates a TextBox object with placeholder content.
 * The actual content parsing requires paragraph/table parsers which
 * creates a circular dependency. The document parser should call
 * parseTextBoxContent() separately with the required parsers.
 *
 * @param drawingEl - The w:drawing XML element
 * @param context - Where an outline dash outside `ST_PresetLineDashVal` is reported
 * @returns TextBox object with placeholder content, or null if not a text box
 */
export function parseTextBox(
  drawingEl: XmlElement,
  context?: ParseContext,
): TextBox | null {
  const container = findDrawingContainer(drawingEl);

  if (!container) {
    return null;
  }

  const isAnchor = getLocalName(container.name) === "anchor";

  // Navigate to graphic data
  const graphic = findChildByNamespaceUri(
    container,
    DRAWINGML_MAIN_NAMESPACE_URIS,
    "graphic",
  );
  if (!graphic) {
    return null;
  }

  const graphicData = findChildByNamespaceUri(
    graphic,
    DRAWINGML_MAIN_NAMESPACE_URIS,
    "graphicData",
  );
  if (!graphicData) {
    return null;
  }

  // Check for wps:wsp (shape)
  const wsp = findChildByNamespaceUri(
    graphicData,
    WORDPROCESSING_SHAPE_NAMESPACE_URIS,
    "wsp",
  );
  if (!wsp) {
    return null;
  }

  // Check for text box
  const txbx = findChildByNamespaceUri(
    wsp,
    WORDPROCESSING_SHAPE_NAMESPACE_URIS,
    "txbx",
  );
  if (!txbx) {
    return null;
  }

  // Get shape properties
  const spPr = findChildByNamespaceUri(
    wsp,
    WORDPROCESSING_SHAPE_NAMESPACE_URIS,
    "spPr",
  );

  // Get body properties
  const bodyPr = findChildByNamespaceUri(
    wsp,
    WORDPROCESSING_SHAPE_NAMESPACE_URIS,
    "bodyPr",
  );

  // Parse size from extent
  const extent = findChildByNamespaceUri(
    container,
    WORDPROCESSING_DRAWING_NAMESPACE_URIS,
    "extent",
  );
  const cx = parseNumericAttribute(extent, null, "cx") ?? 0;
  const cy = parseNumericAttribute(extent, null, "cy") ?? 0;
  const size: ImageSize = { width: cx, height: cy };

  // Get document properties
  const docPr = findChildByNamespaceUri(
    container,
    WORDPROCESSING_DRAWING_NAMESPACE_URIS,
    "docPr",
  );
  const id = docPr ? (getAttribute(docPr, null, "id") ?? undefined) : undefined;
  const names = parseNonVisualDrawingNames(docPr);

  // Parse fill
  const fill = parseFill(spPr ?? null);

  // Parse outline
  const outline = parseOutline(spPr ?? null, context);

  // Parse preset geometry (e.g. roundRect)
  const geometry = parseTextBoxPresetGeometry(spPr ?? null);

  // Parse body properties (margins)
  const bodyProps = parseBodyProperties(bodyPr ?? null);

  // Build text box object with placeholder content
  const textBox: TextBox = {
    type: "textBox",
    size,
    content: [], // Placeholder - will be filled by document parser
    ...names,
  };

  // Add optional properties
  if (id) {
    textBox.id = id;
  }
  if (fill) {
    textBox.fill = fill;
  }
  if (outline) {
    textBox.outline = outline;
  }
  if (geometry.shapeType) {
    textBox.shapeType = geometry.shapeType;
  }
  if (geometry.geometryAdjustments) {
    textBox.geometryAdjustments = geometry.geometryAdjustments;
  }
  if (bodyProps.margins) {
    textBox.margins = bodyProps.margins;
  }
  if (bodyProps.autoFit) {
    textBox.autoFit = bodyProps.autoFit;
  }
  if (bodyProps.textWrap) {
    textBox.textWrap = bodyProps.textWrap;
  }
  if (bodyProps.verticalAlign) {
    textBox.verticalAlign = bodyProps.verticalAlign;
  }
  if (bodyProps.wordArt) {
    textBox.wordArt = bodyProps.wordArt;
  }

  // Parse position for anchored text boxes
  if (isAnchor) {
    const position = parseAnchorPosition(container);
    if (position) {
      textBox.position = position;
    }

    const wrap = parseAnchorWrap(container);
    if (wrap) {
      textBox.wrap = wrap;
    }

    const anchor = parseDrawingAnchor(container);
    if (anchor) {
      textBox.anchor = anchor;
    }
  } else {
    textBox.wrap = parseInlineWrap(container);
  }

  return textBox;
}

/**
 * Parse text box content XML element
 * @param wsp - The wps:wsp element containing the text box
 * @returns The w:txbxContent element or null
 */
export function getTextBoxContentElement(wsp: XmlElement): XmlElement | null {
  const txbx = findChildByNamespaceUri(
    wsp,
    WORDPROCESSING_SHAPE_NAMESPACE_URIS,
    "txbx",
  );
  if (!txbx) {
    return null;
  }

  return findChildByNamespaceUri(
    txbx,
    WORDPROCESSINGML_NAMESPACE_URIS,
    "txbxContent",
  );
}

/**
 * Parse text box from a wps:wsp element directly
 * Useful when you already have the shape element
 */
export function parseTextBoxFromShape(
  wsp: XmlElement,
  size: ImageSize,
  position?: ImagePosition,
  wrap?: ImageWrap,
): TextBox | null {
  const txbx = findChildByNamespaceUri(
    wsp,
    WORDPROCESSING_SHAPE_NAMESPACE_URIS,
    "txbx",
  );
  if (!txbx) {
    return null;
  }

  // Get shape properties
  const spPr = findChildByNamespaceUri(
    wsp,
    WORDPROCESSING_SHAPE_NAMESPACE_URIS,
    "spPr",
  );

  // Get body properties
  const bodyPr = findChildByNamespaceUri(
    wsp,
    WORDPROCESSING_SHAPE_NAMESPACE_URIS,
    "bodyPr",
  );

  // Get non-visual properties for ID
  const cNvPr = findChildByNamespaceUri(
    wsp,
    WORDPROCESSING_SHAPE_NAMESPACE_URIS,
    "cNvPr",
  );
  const id = cNvPr ? (getAttribute(cNvPr, null, "id") ?? undefined) : undefined;
  const names = parseNonVisualDrawingNames(cNvPr);

  // Parse fill
  const fill = parseFill(spPr ?? null);

  // Parse outline
  const outline = parseOutline(spPr ?? null);

  // Parse preset geometry (e.g. roundRect)
  const geometry = parseTextBoxPresetGeometry(spPr ?? null);

  // Parse body properties (margins)
  const bodyProps = parseBodyProperties(bodyPr ?? null);

  // Build text box object
  const textBox: TextBox = {
    type: "textBox",
    size,
    content: [], // Placeholder
    ...names,
  };

  if (id) {
    textBox.id = id;
  }
  if (fill) {
    textBox.fill = fill;
  }
  if (outline) {
    textBox.outline = outline;
  }
  if (geometry.shapeType) {
    textBox.shapeType = geometry.shapeType;
  }
  if (geometry.geometryAdjustments) {
    textBox.geometryAdjustments = geometry.geometryAdjustments;
  }
  if (bodyProps.margins) {
    textBox.margins = bodyProps.margins;
  }
  if (bodyProps.autoFit) {
    textBox.autoFit = bodyProps.autoFit;
  }
  if (bodyProps.textWrap) {
    textBox.textWrap = bodyProps.textWrap;
  }
  if (bodyProps.verticalAlign) {
    textBox.verticalAlign = bodyProps.verticalAlign;
  }
  if (position) {
    textBox.position = position;
  }
  if (wrap) {
    textBox.wrap = wrap;
  }

  return textBox;
}

// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================

/**
 * Get text box width in pixels
 */
export function getTextBoxWidthPx(textBox: TextBox): number {
  return emuToPixels(textBox.size.width);
}

/**
 * Get text box height in pixels
 */
export function getTextBoxHeightPx(textBox: TextBox): number {
  return emuToPixels(textBox.size.height);
}

/**
 * Get text box dimensions in pixels
 */
export function getTextBoxDimensionsPx(textBox: TextBox): {
  width: number;
  height: number;
} {
  return {
    width: emuToPixels(textBox.size.width),
    height: emuToPixels(textBox.size.height),
  };
}

/**
 * Get text box margins in pixels
 */
export function getTextBoxMarginsPx(textBox: TextBox): {
  top: number;
  bottom: number;
  left: number;
  right: number;
} {
  const margins = textBox.margins;
  return {
    top: emuToPixels(margins?.top ?? DEFAULT_MARGIN_EMU),
    bottom: emuToPixels(margins?.bottom ?? DEFAULT_MARGIN_EMU),
    left: emuToPixels(margins?.left ?? DEFAULT_MARGIN_EMU),
    right: emuToPixels(margins?.right ?? DEFAULT_MARGIN_EMU),
  };
}

/**
 * Check if text box is floating (anchored)
 */
export function isFloatingTextBox(textBox: TextBox): boolean {
  return textBox.position !== undefined || textBox.wrap !== undefined;
}

/**
 * Check if text box has fill
 */
export function hasTextBoxFill(textBox: TextBox): boolean {
  return textBox.fill !== undefined && textBox.fill.type !== "none";
}

function parseTextBoxPresetGeometry(spPr: XmlElement | null): {
  shapeType?: TextBox["shapeType"];
  geometryAdjustments?: TextBox["geometryAdjustments"];
} {
  if (!spPr) {
    return {};
  }
  const prstGeom = findChildByLocalName(spPr, "prstGeom");
  if (!prstGeom) {
    return {};
  }
  const prst = getAttribute(prstGeom, null, "prst");
  const shapeType = narrowEnum(prst, ShapeTypeSchema);
  const avLst = findChildByLocalName(prstGeom, "avLst");
  const adjustments: NonNullable<TextBox["geometryAdjustments"]> = [];
  if (avLst) {
    for (const gd of findChildrenByLocalName(avLst, "gd")) {
      const name = getAttribute(gd, null, "name");
      const formula = getAttribute(gd, null, "fmla");
      if (name !== null && formula !== null) {
        adjustments.push({ name, formula });
      }
    }
  }
  return {
    ...(shapeType && shapeType !== "rect" ? { shapeType } : {}),
    ...(adjustments.length > 0 ? { geometryAdjustments: adjustments } : {}),
  };
}

/**
 * Check if text box has outline
 */
export function hasTextBoxOutline(textBox: TextBox): boolean {
  return textBox.outline !== undefined;
}

/**
 * Check if text box has content
 */
export function hasTextBoxContent(textBox: TextBox): boolean {
  return textBox.content.length > 0;
}

/**
 * Resolve fill color to CSS color string
 */
export function resolveTextBoxFillColor(textBox: TextBox): string | undefined {
  if (!textBox.fill || textBox.fill.type !== "solid") {
    return undefined;
  }
  return resolveColorValueToHex(textBox.fill.color);
}

/**
 * Resolve outline color to CSS color string
 */
export function resolveTextBoxOutlineColor(
  textBox: TextBox,
): string | undefined {
  if (!textBox.outline?.color) {
    return undefined;
  }
  return resolveColorValueToHex(textBox.outline.color);
}

/**
 * Get outline width in pixels
 */
export function getTextBoxOutlineWidthPx(textBox: TextBox): number {
  if (!textBox.outline?.width) {
    return 0;
  }
  return emuToPixels(textBox.outline.width);
}

/** A text-box `w:drawing`, with the `mc:AlternateContent` branch it sits in, if any. */
export type TextBoxDrawing = {
  drawing: XmlElement;
  alternateContent?: { element: XmlElement; branch: XmlElement };
};

export type TextBoxRunScan = {
  textBoxDrawings: TextBoxDrawing[];
  vmlTextBoxes: XmlElement[];
  hasNonTextBoxContent: boolean;
};

/**
 * What a run's markup holds for the text-box pass, by kind.
 *
 * Two readers need this answer and they must not drift: the enrichment pass
 * claims these elements, and `parseParagraphContents` has to keep the run they
 * sit in even though the run parses to nothing until the pass fills it. It
 * lives here, with `isTextBoxDrawing` and `parseTextBox`, so there is one.
 */
export type ScanRunForTextBoxDrawingsOptions = {
  xmlRun: XmlElement;
  /**
   * `isVmlPictParsedByRunParser`, passed rather than imported: the run parser
   * reaches this module through the image parsers, so reading it from here
   * would close a cycle.
   */
  claimedByRunParser: (pictElement: XmlElement) => boolean;
};

export const scanRunForTextBoxDrawings = ({
  xmlRun,
  claimedByRunParser,
}: ScanRunForTextBoxDrawingsOptions): TextBoxRunScan => {
  const textBoxDrawings: TextBoxDrawing[] = [];
  const vmlTextBoxes: XmlElement[] = [];
  let hasNonTextBoxContent = false;

  const visitDrawing = (
    drawingEl: XmlElement,
    alternateContent?: TextBoxDrawing["alternateContent"],
  ): void => {
    if (isTextBoxDrawing(drawingEl)) {
      textBoxDrawings.push({
        drawing: drawingEl,
        ...(alternateContent === undefined ? {} : { alternateContent }),
      });
      return;
    }
    hasNonTextBoxContent = true;
  };

  for (const el of getChildElements(xmlRun)) {
    const name = getLocalName(el.name ?? "");
    if (name === "rPr") {
      continue;
    }
    if (name === "drawing") {
      visitDrawing(el);
      continue;
    }
    if (name === "pict") {
      // A pict the run parser claimed is preserved as one raw drawing that
      // holds the whole element. Adding an editable text-box shape here would
      // serialize a second representation beside that raw replay on every
      // save, so the pict's text would be written twice. The run parser's own
      // predicate answers, rather than a second reading of the markup.
      if (findDeep(el, "v", "textbox") && !claimedByRunParser(el)) {
        vmlTextBoxes.push(el);
      } else {
        hasNonTextBoxContent = true;
      }
      continue;
    }
    if (name === "AlternateContent") {
      const branches = getChildElements(el);
      const choice = branches.find(
        (branch) => getLocalName(branch.name ?? "") === "Choice",
      );
      const fallback = branches.find(
        (branch) => getLocalName(branch.name ?? "") === "Fallback",
      );
      const tryBranch = (branch: XmlElement | undefined): boolean => {
        if (!branch) {
          return false;
        }
        let found = false;
        for (const innerEl of getChildElements(branch)) {
          if (getLocalName(innerEl.name ?? "") === "drawing") {
            visitDrawing(innerEl, { element: el, branch });
            found = true;
          }
        }
        return found;
      };
      let foundInBranch = tryBranch(choice);
      if (!foundInBranch) {
        foundInBranch = tryBranch(fallback);
      }
      if (!foundInBranch) {
        hasNonTextBoxContent = true;
      }
      continue;
    }
    hasNonTextBoxContent = true;
  }

  return { textBoxDrawings, vmlTextBoxes, hasNonTextBoxContent };
};
