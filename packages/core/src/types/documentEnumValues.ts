import {
  COUNTER_FORMATS,
  NUMBER_FORMATS,
  PARAGRAPH_ALIGNMENTS,
  PRESET_LINE_DASH_VALS,
  type PresetLineDashVal,
  type PresetLineDashValue,
  TAB_STOP_ALIGNMENTS,
  TABLE_ALIGNMENTS,
  TEXT_DIRECTIONS,
} from "@stll/docx-core/model";

import type {
  EmphasisMark,
  FieldType,
  FloatingTableProperties,
  ImagePosition,
  ImageWrap,
  LevelSuffix,
  LineSpacingRule,
  ParagraphFormatting,
  PositionalTab,
  SdtProperties,
  SdtType,
  ShadingProperties,
  ShapeFill,
  ShapeTextBody,
  ShapeType,
  Style,
  StyleType,
  TabLeader,
  TableCellFormatting,
  TableRowFormatting,
  TableWidthType,
  TextEffect,
  TextFormatting,
  UnderlineStyle,
} from "./document";

export const SHAPE_TEXT_ANCHOR_VALUES: readonly [
  "top",
  "middle",
  "bottom",
  "distributed",
  "justified",
] = [
  "top",
  "middle",
  "bottom",
  "distributed",
  "justified",
] as const satisfies readonly NonNullable<ShapeTextBody["anchor"]>[];

export const normalizeShapeTextAnchor = (
  value: unknown,
): ShapeTextBody["anchor"] | undefined => {
  if (value === "center") {
    return "middle";
  }
  for (const anchor of SHAPE_TEXT_ANCHOR_VALUES) {
    if (value === anchor) {
      return anchor;
    }
  }
  return undefined;
};

export const UNDERLINE_STYLE_VALUES: readonly [
  "none",
  "single",
  "words",
  "double",
  "thick",
  "dotted",
  "dottedHeavy",
  "dash",
  "dashedHeavy",
  "dashLong",
  "dashLongHeavy",
  "dotDash",
  "dashDotHeavy",
  "dotDotDash",
  "dashDotDotHeavy",
  "wave",
  "wavyHeavy",
  "wavyDouble",
] = [
  "none",
  "single",
  "words",
  "double",
  "thick",
  "dotted",
  "dottedHeavy",
  "dash",
  "dashedHeavy",
  "dashLong",
  "dashLongHeavy",
  "dotDash",
  "dashDotHeavy",
  "dotDotDash",
  "dashDotDotHeavy",
  "wave",
  "wavyHeavy",
  "wavyDouble",
] as const satisfies readonly UnderlineStyle[];

export const HIGHLIGHT_COLOR_VALUES: readonly [
  "black",
  "blue",
  "cyan",
  "darkBlue",
  "darkCyan",
  "darkGray",
  "darkGreen",
  "darkMagenta",
  "darkRed",
  "darkYellow",
  "green",
  "lightGray",
  "magenta",
  "none",
  "red",
  "white",
  "yellow",
] = [
  "black",
  "blue",
  "cyan",
  "darkBlue",
  "darkCyan",
  "darkGray",
  "darkGreen",
  "darkMagenta",
  "darkRed",
  "darkYellow",
  "green",
  "lightGray",
  "magenta",
  "none",
  "red",
  "white",
  "yellow",
] as const satisfies readonly NonNullable<TextFormatting["highlight"]>[];

export const TEXT_EFFECT_VALUES: readonly [
  "none",
  "blinkBackground",
  "lights",
  "antsBlack",
  "antsRed",
  "shimmer",
  "sparkle",
] = [
  "none",
  "blinkBackground",
  "lights",
  "antsBlack",
  "antsRed",
  "shimmer",
  "sparkle",
] as const satisfies readonly TextEffect[];

export const EMPHASIS_MARK_VALUES: readonly [
  "none",
  "dot",
  "comma",
  "circle",
  "underDot",
] = [
  "none",
  "dot",
  "comma",
  "circle",
  "underDot",
] as const satisfies readonly EmphasisMark[];

type FontTheme = NonNullable<
  NonNullable<TextFormatting["fontFamily"]>["asciiTheme"]
>;
type FontHint = NonNullable<NonNullable<TextFormatting["fontFamily"]>["hint"]>;

export const FONT_THEME_VALUES: readonly [
  "majorAscii",
  "majorHAnsi",
  "majorEastAsia",
  "majorBidi",
  "minorAscii",
  "minorHAnsi",
  "minorEastAsia",
  "minorBidi",
] = [
  "majorAscii",
  "majorHAnsi",
  "majorEastAsia",
  "majorBidi",
  "minorAscii",
  "minorHAnsi",
  "minorEastAsia",
  "minorBidi",
] as const satisfies readonly FontTheme[];

export const FONT_HINT_VALUES: readonly ["default", "eastAsia", "cs"] = [
  "default",
  "eastAsia",
  "cs",
] as const satisfies readonly FontHint[];

/**
 * `ST_Jc`, from the schema rather than spelled here: the hand-written list
 * omitted `start`, `end` and `numTab`, and every one of them was dropped at
 * parse time.
 */
export const PARAGRAPH_ALIGNMENT_VALUES: readonly [
  "start",
  "center",
  "end",
  "both",
  "mediumKashida",
  "distribute",
  "numTab",
  "highKashida",
  "lowKashida",
  "thaiDistribute",
  "left",
  "right",
] = PARAGRAPH_ALIGNMENTS;

export const LINE_SPACING_RULE_VALUES: readonly ["auto", "exact", "atLeast"] = [
  "auto",
  "exact",
  "atLeast",
] as const satisfies readonly LineSpacingRule[];

/**
 * `ST_TabJc`, from the schema: the hand-written list omitted `start` and
 * `end`, and a tab stop declared with either lost its alignment on save.
 */
export const TAB_STOP_ALIGNMENT_VALUES: readonly [
  "clear",
  "start",
  "center",
  "end",
  "decimal",
  "bar",
  "num",
  "left",
  "right",
] = TAB_STOP_ALIGNMENTS;

export const TAB_LEADER_VALUES: readonly [
  "none",
  "dot",
  "hyphen",
  "underscore",
  "heavy",
  "middleDot",
] = [
  "none",
  "dot",
  "hyphen",
  "underscore",
  "heavy",
  "middleDot",
] as const satisfies readonly TabLeader[];

export const POSITIONAL_TAB_RELATIVE_TO_VALUES: readonly ["margin", "indent"] =
  ["margin", "indent"] as const satisfies readonly NonNullable<
    PositionalTab["relativeTo"]
  >[];

export const POSITIONAL_TAB_ALIGNMENT_VALUES: readonly [
  "left",
  "center",
  "right",
] = ["left", "center", "right"] as const satisfies readonly NonNullable<
  PositionalTab["alignment"]
>[];

export const POSITIONAL_TAB_LEADER_VALUES: readonly [
  "none",
  "dot",
  "hyphen",
  "underscore",
  "middleDot",
] = [
  "none",
  "dot",
  "hyphen",
  "underscore",
  "middleDot",
] as const satisfies readonly NonNullable<PositionalTab["leader"]>[];

type Frame = NonNullable<ParagraphFormatting["frame"]>;

export const FRAME_X_ALIGN_VALUES: readonly [
  "left",
  "center",
  "right",
  "inside",
  "outside",
] = [
  "left",
  "center",
  "right",
  "inside",
  "outside",
] as const satisfies readonly NonNullable<Frame["xAlign"]>[];

export const FRAME_Y_ALIGN_VALUES: readonly [
  "top",
  "center",
  "bottom",
  "inside",
  "outside",
  "inline",
] = [
  "top",
  "center",
  "bottom",
  "inside",
  "outside",
  "inline",
] as const satisfies readonly NonNullable<Frame["yAlign"]>[];

export const FRAME_WRAP_VALUES: readonly [
  "around",
  "auto",
  "none",
  "notBeside",
  "through",
  "tight",
] = [
  "around",
  "auto",
  "none",
  "notBeside",
  "through",
  "tight",
] as const satisfies readonly NonNullable<Frame["wrap"]>[];

export const SDT_LOCK_VALUES: readonly [
  "sdtLocked",
  "contentLocked",
  "sdtContentLocked",
  "unlocked",
] = [
  "sdtLocked",
  "contentLocked",
  "sdtContentLocked",
  "unlocked",
] as const satisfies readonly NonNullable<SdtProperties["lock"]>[];

export const SDT_TYPE_VALUES: readonly [
  "richText",
  "plainText",
  "date",
  "dropdown",
  "comboBox",
  "checkbox",
  "picture",
  "buildingBlockGallery",
  "group",
  "unknown",
] = [
  "richText",
  "plainText",
  "date",
  "dropdown",
  "comboBox",
  "checkbox",
  "picture",
  "buildingBlockGallery",
  "group",
  "unknown",
] as const satisfies readonly SdtType[];

export const FIELD_TYPE_VALUES: readonly [
  "PAGE",
  "NUMPAGES",
  "NUMWORDS",
  "NUMCHARS",
  "DATE",
  "TIME",
  "CREATEDATE",
  "SAVEDATE",
  "PRINTDATE",
  "AUTHOR",
  "TITLE",
  "SUBJECT",
  "KEYWORDS",
  "COMMENTS",
  "FILENAME",
  "FILESIZE",
  "TEMPLATE",
  "DOCPROPERTY",
  "DOCVARIABLE",
  "REF",
  "PAGEREF",
  "NOTEREF",
  "HYPERLINK",
  "TOC",
  "TOA",
  "INDEX",
  "SEQ",
  "STYLEREF",
  "AUTONUM",
  "AUTONUMLGL",
  "AUTONUMOUT",
  "LISTNUM",
  "IF",
  "MERGEFIELD",
  "NEXT",
  "NEXTIF",
  "ASK",
  "SET",
  "QUOTE",
  "INCLUDETEXT",
  "INCLUDEPICTURE",
  "SYMBOL",
  "ADVANCE",
  "EDITTIME",
  "REVNUM",
  "SECTION",
  "SECTIONPAGES",
  "USERADDRESS",
  "USERNAME",
  "USERINITIALS",
  "UNKNOWN",
] = [
  "PAGE",
  "NUMPAGES",
  "NUMWORDS",
  "NUMCHARS",
  "DATE",
  "TIME",
  "CREATEDATE",
  "SAVEDATE",
  "PRINTDATE",
  "AUTHOR",
  "TITLE",
  "SUBJECT",
  "KEYWORDS",
  "COMMENTS",
  "FILENAME",
  "FILESIZE",
  "TEMPLATE",
  "DOCPROPERTY",
  "DOCVARIABLE",
  "REF",
  "PAGEREF",
  "NOTEREF",
  "HYPERLINK",
  "TOC",
  "TOA",
  "INDEX",
  "SEQ",
  "STYLEREF",
  "AUTONUM",
  "AUTONUMLGL",
  "AUTONUMOUT",
  "LISTNUM",
  "IF",
  "MERGEFIELD",
  "NEXT",
  "NEXTIF",
  "ASK",
  "SET",
  "QUOTE",
  "INCLUDETEXT",
  "INCLUDEPICTURE",
  "SYMBOL",
  "ADVANCE",
  "EDITTIME",
  "REVNUM",
  "SECTION",
  "SECTIONPAGES",
  "USERADDRESS",
  "USERNAME",
  "USERINITIALS",
  "UNKNOWN",
] as const satisfies readonly FieldType[];

export const STYLE_TYPE_VALUES: readonly [
  "paragraph",
  "character",
  "numbering",
  "table",
] = [
  "paragraph",
  "character",
  "numbering",
  "table",
] as const satisfies readonly StyleType[];

type ConditionalStyleType = NonNullable<Style["tblStylePr"]>[number]["type"];

export const CONDITIONAL_STYLE_TYPE_VALUES: readonly [
  "band1Horz",
  "band1Vert",
  "band2Horz",
  "band2Vert",
  "firstCol",
  "firstRow",
  "lastCol",
  "lastRow",
  "neCell",
  "nwCell",
  "seCell",
  "swCell",
  "wholeTable",
] = [
  "band1Horz",
  "band1Vert",
  "band2Horz",
  "band2Vert",
  "firstCol",
  "firstRow",
  "lastCol",
  "lastRow",
  "neCell",
  "nwCell",
  "seCell",
  "swCell",
  "wholeTable",
] as const satisfies readonly ConditionalStyleType[];

export const TABLE_WIDTH_TYPE_VALUES: readonly ["auto", "dxa", "nil", "pct"] = [
  "auto",
  "dxa",
  "nil",
  "pct",
] as const satisfies readonly TableWidthType[];

/**
 * `ST_JcTable`, from the schema: the hand-written list omitted `start` and
 * `end`, so a table written with either read as having no placement at all.
 */
export const TABLE_JUSTIFICATION_VALUES: readonly [
  "center",
  "end",
  "left",
  "right",
  "start",
] = TABLE_ALIGNMENTS;

export const TABLE_ROW_HEIGHT_RULE_VALUES: readonly [
  "auto",
  "atLeast",
  "exact",
] = ["auto", "atLeast", "exact"] as const satisfies readonly NonNullable<
  TableRowFormatting["heightRule"]
>[];

export const TABLE_CELL_VERTICAL_ALIGNMENT_VALUES: readonly [
  "top",
  "center",
  "bottom",
] = ["top", "center", "bottom"] as const satisfies readonly NonNullable<
  TableCellFormatting["verticalAlign"]
>[];

/**
 * `ST_TextDirection`, from the schema: the hand-written list omitted `lrTb`,
 * `lrTbV` and `tbLrV`, so a cell written with one read as the table's flow and
 * saved without a `w:textDirection`.
 */
export const TEXT_DIRECTION_VALUES: readonly [
  "tb",
  "rl",
  "lr",
  "tbV",
  "rlV",
  "lrV",
  "btLr",
  "lrTb",
  "lrTbV",
  "tbLrV",
  "tbRl",
  "tbRlV",
] = TEXT_DIRECTIONS;

export const SHADING_PATTERN_VALUES: readonly [
  "clear",
  "solid",
  "horzStripe",
  "vertStripe",
  "reverseDiagStripe",
  "diagStripe",
  "horzCross",
  "diagCross",
  "thinHorzStripe",
  "thinVertStripe",
  "thinReverseDiagStripe",
  "thinDiagStripe",
  "thinHorzCross",
  "thinDiagCross",
  "pct5",
  "pct10",
  "pct12",
  "pct15",
  "pct20",
  "pct25",
  "pct30",
  "pct35",
  "pct37",
  "pct40",
  "pct45",
  "pct50",
  "pct55",
  "pct60",
  "pct62",
  "pct65",
  "pct70",
  "pct75",
  "pct80",
  "pct85",
  "pct87",
  "pct90",
  "pct95",
  "nil",
] = [
  "clear",
  "solid",
  "horzStripe",
  "vertStripe",
  "reverseDiagStripe",
  "diagStripe",
  "horzCross",
  "diagCross",
  "thinHorzStripe",
  "thinVertStripe",
  "thinReverseDiagStripe",
  "thinDiagStripe",
  "thinHorzCross",
  "thinDiagCross",
  "pct5",
  "pct10",
  "pct12",
  "pct15",
  "pct20",
  "pct25",
  "pct30",
  "pct35",
  "pct37",
  "pct40",
  "pct45",
  "pct50",
  "pct55",
  "pct60",
  "pct62",
  "pct65",
  "pct70",
  "pct75",
  "pct80",
  "pct85",
  "pct87",
  "pct90",
  "pct95",
  "nil",
] as const satisfies readonly NonNullable<ShadingProperties["pattern"]>[];

export const FLOATING_TABLE_X_SPEC_VALUES: readonly [
  "left",
  "center",
  "right",
  "inside",
  "outside",
] = [
  "left",
  "center",
  "right",
  "inside",
  "outside",
] as const satisfies readonly NonNullable<
  FloatingTableProperties["tblpXSpec"]
>[];

export const FLOATING_TABLE_Y_SPEC_VALUES: readonly [
  "top",
  "center",
  "bottom",
  "inside",
  "outside",
  "inline",
] = [
  "top",
  "center",
  "bottom",
  "inside",
  "outside",
  "inline",
] as const satisfies readonly NonNullable<
  FloatingTableProperties["tblpYSpec"]
>[];

export const IMAGE_WRAP_TYPE_VALUES: readonly [
  "inline",
  "square",
  "tight",
  "through",
  "topAndBottom",
  "behind",
  "inFront",
] = [
  "inline",
  "square",
  "tight",
  "through",
  "topAndBottom",
  "behind",
  "inFront",
] as const satisfies readonly ImageWrap["type"][];

export const IMAGE_HORIZONTAL_RELATIVE_TO_VALUES: readonly [
  "character",
  "column",
  "insideMargin",
  "leftMargin",
  "margin",
  "outsideMargin",
  "page",
  "rightMargin",
] = [
  "character",
  "column",
  "insideMargin",
  "leftMargin",
  "margin",
  "outsideMargin",
  "page",
  "rightMargin",
] as const satisfies readonly ImagePosition["horizontal"]["relativeTo"][];

export const IMAGE_HORIZONTAL_ALIGNMENT_VALUES: readonly [
  "left",
  "right",
  "center",
  "inside",
  "outside",
] = [
  "left",
  "right",
  "center",
  "inside",
  "outside",
] as const satisfies readonly NonNullable<
  ImagePosition["horizontal"]["alignment"]
>[];

export const IMAGE_VERTICAL_RELATIVE_TO_VALUES: readonly [
  "insideMargin",
  "line",
  "margin",
  "outsideMargin",
  "page",
  "paragraph",
  "topMargin",
  "bottomMargin",
] = [
  "insideMargin",
  "line",
  "margin",
  "outsideMargin",
  "page",
  "paragraph",
  "topMargin",
  "bottomMargin",
] as const satisfies readonly ImagePosition["vertical"]["relativeTo"][];

export const IMAGE_VERTICAL_ALIGNMENT_VALUES: readonly [
  "top",
  "bottom",
  "center",
  "inside",
  "outside",
] = [
  "top",
  "bottom",
  "center",
  "inside",
  "outside",
] as const satisfies readonly NonNullable<
  ImagePosition["vertical"]["alignment"]
>[];

export const IMAGE_WRAP_TEXT_VALUES: readonly [
  "bothSides",
  "left",
  "right",
  "largest",
] = [
  "bothSides",
  "left",
  "right",
  "largest",
] as const satisfies readonly NonNullable<ImageWrap["wrapText"]>[];

/** How a shape's gradient fill runs. */
export const SHAPE_GRADIENT_TYPE_VALUES: readonly [
  "linear",
  "radial",
  "rectangular",
  "path",
] = [
  "linear",
  "radial",
  "rectangular",
  "path",
] as const satisfies readonly NonNullable<ShapeFill["gradient"]>["type"][];

/**
 * All `<a:prstGeom prst="...">` values recognised by OOXML
 * (ECMA-376 Part 1 §20.1.10.55 ST_ShapeType).
 *
 * Folio's phase-1 renderer only draws a subset (rect, roundRect, ellipse,
 * line, basic arrows); presets outside the subset round-trip via the model
 * but render as a fallback rectangle. Listing every value here keeps
 * `parseShape` strictly typed: any unknown string from a malformed DOCX is
 * narrowed to `undefined` by `narrowEnum` and falls back to `rect`, while
 * known phase-2/3 presets keep their identity for serialization.
 */
export const SHAPE_TYPE_VALUES: readonly [
  "rect",
  "roundRect",
  "ellipse",
  "triangle",
  "rtTriangle",
  "parallelogram",
  "trapezoid",
  "pentagon",
  "hexagon",
  "heptagon",
  "octagon",
  "decagon",
  "dodecagon",
  "star4",
  "star5",
  "star6",
  "star7",
  "star8",
  "star10",
  "star12",
  "star16",
  "star24",
  "star32",
  "line",
  "straightConnector1",
  "bentConnector2",
  "bentConnector3",
  "bentConnector4",
  "bentConnector5",
  "curvedConnector2",
  "curvedConnector3",
  "curvedConnector4",
  "curvedConnector5",
  "rightArrow",
  "leftArrow",
  "upArrow",
  "downArrow",
  "leftRightArrow",
  "upDownArrow",
  "quadArrow",
  "leftRightUpArrow",
  "bentArrow",
  "uturnArrow",
  "leftUpArrow",
  "bentUpArrow",
  "curvedRightArrow",
  "curvedLeftArrow",
  "curvedUpArrow",
  "curvedDownArrow",
  "stripedRightArrow",
  "notchedRightArrow",
  "homePlate",
  "chevron",
  "rightArrowCallout",
  "downArrowCallout",
  "leftArrowCallout",
  "upArrowCallout",
  "leftRightArrowCallout",
  "quadArrowCallout",
  "circularArrow",
  "flowChartProcess",
  "flowChartAlternateProcess",
  "flowChartDecision",
  "flowChartInputOutput",
  "flowChartPredefinedProcess",
  "flowChartInternalStorage",
  "flowChartDocument",
  "flowChartMultidocument",
  "flowChartTerminator",
  "flowChartPreparation",
  "flowChartManualInput",
  "flowChartManualOperation",
  "flowChartConnector",
  "flowChartOffpageConnector",
  "flowChartPunchedCard",
  "flowChartPunchedTape",
  "flowChartSummingJunction",
  "flowChartOr",
  "flowChartCollate",
  "flowChartSort",
  "flowChartExtract",
  "flowChartMerge",
  "flowChartOnlineStorage",
  "flowChartDelay",
  "flowChartMagneticTape",
  "flowChartMagneticDisk",
  "flowChartMagneticDrum",
  "flowChartDisplay",
  "wedgeRectCallout",
  "wedgeRoundRectCallout",
  "wedgeEllipseCallout",
  "cloudCallout",
  "borderCallout1",
  "borderCallout2",
  "borderCallout3",
  "accentCallout1",
  "accentCallout2",
  "accentCallout3",
  "callout1",
  "callout2",
  "callout3",
  "accentBorderCallout1",
  "accentBorderCallout2",
  "accentBorderCallout3",
  "actionButtonBlank",
  "actionButtonHome",
  "actionButtonHelp",
  "actionButtonInformation",
  "actionButtonBackPrevious",
  "actionButtonForwardNext",
  "actionButtonBeginning",
  "actionButtonEnd",
  "actionButtonReturn",
  "actionButtonDocument",
  "actionButtonSound",
  "actionButtonMovie",
  "irregularSeal1",
  "irregularSeal2",
  "frame",
  "halfFrame",
  "corner",
  "diagStripe",
  "chord",
  "arc",
  "bracketPair",
  "bracePair",
  "leftBracket",
  "rightBracket",
  "leftBrace",
  "rightBrace",
  "can",
  "cube",
  "bevel",
  "donut",
  "noSmoking",
  "blockArc",
  "foldedCorner",
  "smileyFace",
  "heart",
  "lightningBolt",
  "sun",
  "moon",
  "cloud",
  "snip1Rect",
  "snip2SameRect",
  "snip2DiagRect",
  "snipRoundRect",
  "round1Rect",
  "round2SameRect",
  "round2DiagRect",
  "plaque",
  "teardrop",
  "mathPlus",
  "mathMinus",
  "mathMultiply",
  "mathDivide",
  "mathEqual",
  "mathNotEqual",
  "gear6",
  "gear9",
  "funnel",
  "pieWedge",
  "pie",
  "leftCircularArrow",
  "leftRightCircularArrow",
  "swooshArrow",
  "textBox",
] = [
  // Basic shapes
  "rect",
  "roundRect",
  "ellipse",
  "triangle",
  "rtTriangle",
  "parallelogram",
  "trapezoid",
  "pentagon",
  "hexagon",
  "heptagon",
  "octagon",
  "decagon",
  "dodecagon",
  "star4",
  "star5",
  "star6",
  "star7",
  "star8",
  "star10",
  "star12",
  "star16",
  "star24",
  "star32",
  // Lines and connectors
  "line",
  "straightConnector1",
  "bentConnector2",
  "bentConnector3",
  "bentConnector4",
  "bentConnector5",
  "curvedConnector2",
  "curvedConnector3",
  "curvedConnector4",
  "curvedConnector5",
  // Arrows
  "rightArrow",
  "leftArrow",
  "upArrow",
  "downArrow",
  "leftRightArrow",
  "upDownArrow",
  "quadArrow",
  "leftRightUpArrow",
  "bentArrow",
  "uturnArrow",
  "leftUpArrow",
  "bentUpArrow",
  "curvedRightArrow",
  "curvedLeftArrow",
  "curvedUpArrow",
  "curvedDownArrow",
  "stripedRightArrow",
  "notchedRightArrow",
  "homePlate",
  "chevron",
  "rightArrowCallout",
  "downArrowCallout",
  "leftArrowCallout",
  "upArrowCallout",
  "leftRightArrowCallout",
  "quadArrowCallout",
  "circularArrow",
  // Flowchart
  "flowChartProcess",
  "flowChartAlternateProcess",
  "flowChartDecision",
  "flowChartInputOutput",
  "flowChartPredefinedProcess",
  "flowChartInternalStorage",
  "flowChartDocument",
  "flowChartMultidocument",
  "flowChartTerminator",
  "flowChartPreparation",
  "flowChartManualInput",
  "flowChartManualOperation",
  "flowChartConnector",
  "flowChartOffpageConnector",
  "flowChartPunchedCard",
  "flowChartPunchedTape",
  "flowChartSummingJunction",
  "flowChartOr",
  "flowChartCollate",
  "flowChartSort",
  "flowChartExtract",
  "flowChartMerge",
  "flowChartOnlineStorage",
  "flowChartDelay",
  "flowChartMagneticTape",
  "flowChartMagneticDisk",
  "flowChartMagneticDrum",
  "flowChartDisplay",
  // Callouts
  "wedgeRectCallout",
  "wedgeRoundRectCallout",
  "wedgeEllipseCallout",
  "cloudCallout",
  "borderCallout1",
  "borderCallout2",
  "borderCallout3",
  "accentCallout1",
  "accentCallout2",
  "accentCallout3",
  "callout1",
  "callout2",
  "callout3",
  "accentBorderCallout1",
  "accentBorderCallout2",
  "accentBorderCallout3",
  // Other
  "actionButtonBlank",
  "actionButtonHome",
  "actionButtonHelp",
  "actionButtonInformation",
  "actionButtonBackPrevious",
  "actionButtonForwardNext",
  "actionButtonBeginning",
  "actionButtonEnd",
  "actionButtonReturn",
  "actionButtonDocument",
  "actionButtonSound",
  "actionButtonMovie",
  "irregularSeal1",
  "irregularSeal2",
  "frame",
  "halfFrame",
  "corner",
  "diagStripe",
  "chord",
  "arc",
  "bracketPair",
  "bracePair",
  "leftBracket",
  "rightBracket",
  "leftBrace",
  "rightBrace",
  "can",
  "cube",
  "bevel",
  "donut",
  "noSmoking",
  "blockArc",
  "foldedCorner",
  "smileyFace",
  "heart",
  "lightningBolt",
  "sun",
  "moon",
  "cloud",
  "snip1Rect",
  "snip2SameRect",
  "snip2DiagRect",
  "snipRoundRect",
  "round1Rect",
  "round2SameRect",
  "round2DiagRect",
  "plaque",
  "teardrop",
  "mathPlus",
  "mathMinus",
  "mathMultiply",
  "mathDivide",
  "mathEqual",
  "mathNotEqual",
  "gear6",
  "gear9",
  "funnel",
  "pieWedge",
  "pie",
  "leftCircularArrow",
  "leftRightCircularArrow",
  "swooshArrow",
  "textBox",
] as const satisfies readonly ShapeType[];

/**
 * CSS border-style names folio historically stored on `outlineStyle`. They are
 * NOT part of OOXML `ST_PresetLineDashVal`; they exist only because the node
 * kept CSS values. This tuple is the single source of truth for which aliases
 * are accepted, and {@link OUTLINE_ATTR_PRESET_DASHES} is total over the
 * vocabulary they help build, so an alias cannot be listed without a dash.
 * eigenpal #694.
 */
export const OUTLINE_STYLE_CSS_ALIAS_VALUES = ["dashed", "dotted"] as const;

/** The DrawingML presets: `textBox` is the model's own name for a text box. */
export const PRESET_GEOMETRY_VALUES: readonly Exclude<ShapeType, "textBox">[] =
  SHAPE_TYPE_VALUES.filter((value) => value !== "textBox");

export type OutlineStyleCssAlias =
  (typeof OUTLINE_STYLE_CSS_ALIAS_VALUES)[number];

/**
 * Allowed `outlineStyle` values for the shape / text-box ProseMirror attribute:
 * the complete OOXML `ST_PresetLineDashVal` set ({@link PRESET_LINE_DASH_VALS},
 * derived from the committed schema graph), the folio CSS aliases
 * ({@link OUTLINE_STYLE_CSS_ALIAS_VALUES}), and the `"none"`
 * sentinel — an explicit "no outline" the author can choose, distinct from an
 * unset style (which falls back to the node default). The DOCX serializer
 * suppresses the `<a:ln>` element for `"none"` and maps the aliases to OOXML, so
 * every accepted value round-trips. All three groups are kept valid (not
 * stripped) so loading a document that persisted any of them does not fail
 * validation. eigenpal #694.
 */
export const OUTLINE_STYLE_ATTR_VALUES: readonly [
  "solid",
  "dot",
  "dash",
  "lgDash",
  "dashDot",
  "lgDashDot",
  "lgDashDotDot",
  "sysDash",
  "sysDot",
  "sysDashDot",
  "sysDashDotDot",
  "dashed",
  "dotted",
  "none",
] = [
  ...PRESET_LINE_DASH_VALS,
  ...OUTLINE_STYLE_CSS_ALIAS_VALUES,
  "none",
] as const;

/**
 * A shape/text-box outline dash style, a folio CSS alias, or `"none"` for an
 * explicit no-outline.
 */
export type OutlineStyleAttr = (typeof OUTLINE_STYLE_ATTR_VALUES)[number];

/**
 * Every `outlineStyle` attribute value as the dash it means, or `"none"` for
 * the explicit no-outline sentinel.
 *
 * The attribute mixes three vocabularies: DrawingML's own dash names, the two
 * CSS aliases folio's node kept, and a sentinel that is neither. Reading it
 * needs one total table rather than an alias lookup followed by a narrowing
 * pass that silently dropped whatever neither step recognised.
 */
const OUTLINE_ATTR_PRESET_DASHES = {
  solid: "solid",
  dot: "dot",
  dash: "dash",
  lgDash: "lgDash",
  dashDot: "dashDot",
  lgDashDot: "lgDashDot",
  lgDashDotDot: "lgDashDotDot",
  sysDash: "sysDash",
  sysDot: "sysDot",
  sysDashDot: "sysDashDot",
  sysDashDotDot: "sysDashDotDot",
  dashed: "dash",
  dotted: "dot",
  none: "none",
} as const satisfies Record<OutlineStyleAttr, PresetLineDashVal | "none">;

const OUTLINE_ATTR_DASHES_BY_VALUE: ReadonlyMap<
  string,
  PresetLineDashVal | "none"
> = new Map(Object.entries(OUTLINE_ATTR_PRESET_DASHES));

/**
 * The dash an `outlineStyle` attribute names, `"none"` for the sentinel, or
 * `undefined` for a value outside the attribute's vocabulary.
 */
export const presetDashForOutlineAttr = (
  value: string | undefined,
): PresetLineDashVal | "none" | undefined =>
  value === undefined ? undefined : OUTLINE_ATTR_DASHES_BY_VALUE.get(value);

/**
 * The `outlineStyle` attribute a parsed dash travels on.
 *
 * The attribute's vocabulary is closed, so a `@val` the schema does not
 * declare cannot ride the node; it reaches the editor as the plain line it
 * paints. The authored token still survives a parse and save that does not
 * rebuild the outline, because the serializer replays `ShapeOutline.rawXml`.
 */
export const outlineAttrForDash = (
  dash: PresetLineDashValue | undefined,
): OutlineStyleAttr | undefined => {
  if (dash === undefined) {
    return undefined;
  }
  return typeof dash === "string" ? dash : "solid";
};

/**
 * `ST_NumberFormat`, from the schema: the hand-written list omitted
 * `bahtText`, `dollarText` and `custom`, and carried three `decimalZeroN`
 * members the format does not declare at all.
 */
export const NUMBER_FORMAT_VALUES: readonly [
  "decimal",
  "upperRoman",
  "lowerRoman",
  "upperLetter",
  "lowerLetter",
  "ordinal",
  "cardinalText",
  "ordinalText",
  "hex",
  "chicago",
  "ideographDigital",
  "japaneseCounting",
  "aiueo",
  "iroha",
  "decimalFullWidth",
  "decimalHalfWidth",
  "japaneseLegal",
  "japaneseDigitalTenThousand",
  "decimalEnclosedCircle",
  "decimalFullWidth2",
  "aiueoFullWidth",
  "irohaFullWidth",
  "decimalZero",
  "bullet",
  "ganada",
  "chosung",
  "decimalEnclosedFullstop",
  "decimalEnclosedParen",
  "decimalEnclosedCircleChinese",
  "ideographEnclosedCircle",
  "ideographTraditional",
  "ideographZodiac",
  "ideographZodiacTraditional",
  "taiwaneseCounting",
  "ideographLegalTraditional",
  "taiwaneseCountingThousand",
  "taiwaneseDigital",
  "chineseCounting",
  "chineseLegalSimplified",
  "chineseCountingThousand",
  "koreanDigital",
  "koreanCounting",
  "koreanLegal",
  "koreanDigital2",
  "vietnameseCounting",
  "russianLower",
  "russianUpper",
  "none",
  "numberInDash",
  "hebrew1",
  "hebrew2",
  "arabicAlpha",
  "arabicAbjad",
  "hindiVowels",
  "hindiConsonants",
  "hindiNumbers",
  "hindiCounting",
  "thaiLetters",
  "thaiNumbers",
  "thaiCounting",
  "bahtText",
  "dollarText",
  "custom",
] = NUMBER_FORMATS;

/** What a marker may count in, which is wider than what a `w:numFmt` may say. */
export const COUNTER_FORMAT_VALUES: readonly [
  "decimal",
  "upperRoman",
  "lowerRoman",
  "upperLetter",
  "lowerLetter",
  "ordinal",
  "cardinalText",
  "ordinalText",
  "hex",
  "chicago",
  "ideographDigital",
  "japaneseCounting",
  "aiueo",
  "iroha",
  "decimalFullWidth",
  "decimalHalfWidth",
  "japaneseLegal",
  "japaneseDigitalTenThousand",
  "decimalEnclosedCircle",
  "decimalFullWidth2",
  "aiueoFullWidth",
  "irohaFullWidth",
  "decimalZero",
  "bullet",
  "ganada",
  "chosung",
  "decimalEnclosedFullstop",
  "decimalEnclosedParen",
  "decimalEnclosedCircleChinese",
  "ideographEnclosedCircle",
  "ideographTraditional",
  "ideographZodiac",
  "ideographZodiacTraditional",
  "taiwaneseCounting",
  "ideographLegalTraditional",
  "taiwaneseCountingThousand",
  "taiwaneseDigital",
  "chineseCounting",
  "chineseLegalSimplified",
  "chineseCountingThousand",
  "koreanDigital",
  "koreanCounting",
  "koreanLegal",
  "koreanDigital2",
  "vietnameseCounting",
  "russianLower",
  "russianUpper",
  "none",
  "numberInDash",
  "hebrew1",
  "hebrew2",
  "arabicAlpha",
  "arabicAbjad",
  "hindiVowels",
  "hindiConsonants",
  "hindiNumbers",
  "hindiCounting",
  "thaiLetters",
  "thaiNumbers",
  "thaiCounting",
  "bahtText",
  "dollarText",
  "custom",
  "decimalZero3",
  "decimalZero4",
  "decimalZero5",
] = COUNTER_FORMATS;

export const LEVEL_SUFFIX_VALUES: readonly ["tab", "space", "nothing"] = [
  "tab",
  "space",
  "nothing",
] as const satisfies readonly LevelSuffix[];
