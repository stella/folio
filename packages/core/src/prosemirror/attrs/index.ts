import type { Mark, Node as PMNode } from "prosemirror-model";

import {
  DRAWING_RAW_XML_MODES,
  type ForeignNamespace,
  isOoxmlSymbolCharacter,
  isWritablePreservedAttribute,
  THEME_COLORS,
} from "@stll/docx-core/model";
import { isCopyOriginAncestors } from "@stll/docx-core/ops";
import {
  isSafePreservedChildXml,
  isWithinPreservedMarkupBudget,
} from "@stll/docx-core/schema";

import { DRAWING_ANCHOR_FLAG_KEYS } from "../../docx/drawingAnchor";
import { isFoldedListNumber } from "../../docx/foldedListNumberFields";
import { GRAPHIC_FRAME_LOCK_KEYS } from "../../docx/graphicFrameLocks";
import {
  allowsDirectDrawingEdit,
  isDrawingRawXmlMode,
} from "../../docx/imageRawXml";
import {
  isParagraphMarkResolutionJoin,
  isResolutionJoins,
} from "../../docx/reviewResolutionProvenance";
import {
  attrsRecord,
  attrsResult,
  expectAttrs,
  expectCachedNodeAttrs,
  expectNodeType,
  isRecord,
  type ProseMirrorAttrIssue,
  type ReadProseMirrorAttrsResult,
} from "../../internal/prosemirrorAttrBoundary";
import type { ParagraphFormatting, RecordField } from "../../types/document";
import {
  COUNTER_FORMAT_VALUES,
  EMPHASIS_MARK_VALUES,
  FIELD_TYPE_VALUES,
  FONT_HINT_VALUES,
  FONT_THEME_VALUES,
  HIGHLIGHT_COLOR_VALUES,
  IMAGE_HORIZONTAL_ALIGNMENT_VALUES,
  IMAGE_HORIZONTAL_RELATIVE_TO_VALUES,
  IMAGE_VERTICAL_ALIGNMENT_VALUES,
  IMAGE_VERTICAL_RELATIVE_TO_VALUES,
  IMAGE_WRAP_TEXT_VALUES,
  IMAGE_WRAP_TYPE_VALUES,
  LINE_SPACING_RULE_VALUES,
  OUTLINE_STYLE_ATTR_VALUES,
  PARAGRAPH_ALIGNMENT_VALUES,
  POSITIONAL_TAB_ALIGNMENT_VALUES,
  POSITIONAL_TAB_LEADER_VALUES,
  POSITIONAL_TAB_RELATIVE_TO_VALUES,
  PRESET_GEOMETRY_VALUES,
  SDT_LOCK_VALUES,
  SDT_TYPE_VALUES,
  SHADING_PATTERN_VALUES,
  TAB_LEADER_VALUES,
  TAB_STOP_ALIGNMENT_VALUES,
  TABLE_CELL_VERTICAL_ALIGNMENT_VALUES,
  TABLE_JUSTIFICATION_VALUES,
  TABLE_ROW_HEIGHT_RULE_VALUES,
  TABLE_WIDTH_TYPE_VALUES,
  TEXT_DIRECTION_VALUES,
  TEXT_EFFECT_VALUES,
  UNDERLINE_STYLE_VALUES,
} from "../../types/documentEnumValues";
import { canonicalJson } from "../../utils/canonicalJson";
import { normalizeHorizontalScalePercent } from "../../utils/horizontalScale";
import { PICTURE_NAME_DOM_ATTRIBUTES } from "../imagePictureNames";
import { isNoteReferenceOccurrenceId } from "../noteReferenceOccurrenceId";
import { paragraphNumberingFromAttrValue } from "../numberingAttr";
import { outlineLevelFromAttrValue } from "../outlineLevelAttr";
import { isParagraphDirection } from "../paragraphDirection";
import type {
  BlockCustomXmlAttrs,
  BlockSdtAttrs,
  CharacterSpacingAttrs,
  CharacterStyleAttrs,
  CommentAttrs,
  EmphasisMarkAttrs,
  FieldAttrs,
  FontFamilyAttrs,
  FontSizeAttrs,
  FootnoteRefAttrs,
  HardBreakAttrs,
  HighlightAttrs,
  HyperlinkAttrs,
  ImageAttrs,
  InlineWrapperAttrs,
  InlineWrapperKind,
  InlineWrapperLayer,
  LanguageAttrs,
  MathAttrs,
  PageBreakRunAttrs,
  ParagraphAttrs,
  PreservedBlockAttrs,
  PreservedXmlAttrs,
  RunFormattingOverrideAttrs,
  RunIdentityMarkAttrs,
  RunPropertyChangeMarkAttrs,
  RunShadingAttrs,
  SdtAttrs,
  ShapeAttrs,
  StrikeAttrs,
  SymbolAttrs,
  TabAttrs,
  TableAttrs,
  TableCellAttrs,
  TableRowAttrs,
  TextBoxAttrs,
  TextColorAttrs,
  TextEffectAttrs,
  TrackedChangeMarkAttrs,
  TrackedRevisionAncestor,
  UnderlineAttrs,
} from "../schema";
import {
  COMPLEX_SCRIPT_RUN_PROPERTY_KEYS,
  RUN_FORMATTING_BOOLEAN_PROPERTIES,
  RUN_FORMATTING_VALUE_PROPERTIES,
  TRACKED_CHANGE_PROVENANCE_VALUES,
} from "../schema/marks";
import {
  PRESERVED_XML_LEVELS,
  TEXT_BOX_TEXT_BODY_CONTENT_STATE_TYPES,
} from "../schema/nodes";

export type {
  ProseMirrorAttrIssue,
  ReadProseMirrorAttrsResult,
} from "../../internal/prosemirrorAttrBoundary";

const RUN_FORMATTING_VALUE_PROPERTY_SET: ReadonlySet<string> = new Set(
  RUN_FORMATTING_VALUE_PROPERTIES,
);

const PRESERVED_XML_LEVEL_VALUES: ReadonlySet<unknown> = new Set(
  Object.values(PRESERVED_XML_LEVELS),
);

const IMAGE_DISPLAY_MODES = [
  "inline",
  "float",
  "block",
] as const satisfies readonly NonNullable<ImageAttrs["displayMode"]>[];

const IMAGE_CSS_FLOATS = [
  "left",
  "right",
  "none",
] as const satisfies readonly NonNullable<ImageAttrs["cssFloat"]>[];

const TEXT_BOX_AUTO_FIT_VALUES = [
  "none",
  "normal",
  "shape",
] as const satisfies readonly NonNullable<TextBoxAttrs["autoFit"]>[];

const TEXT_BOX_TEXT_WRAP_VALUES = [
  "square",
  "none",
] as const satisfies readonly NonNullable<TextBoxAttrs["textWrap"]>[];

/** The complete DrawingML transform subset carried by text boxes. */
const TEXT_BOX_TRANSFORM_PATTERN =
  /^(?=rotate|scaleX|scaleY)(?:rotate\(-?\d+(?:\.\d+)?deg\)(?: )?)?(?:scaleX\(-1\)(?: )?)?(?:scaleY\(-1\))?$/u;

const FIELD_KINDS = [
  "simple",
  "complex",
] as const satisfies readonly FieldAttrs["fieldKind"][];

const MATH_DISPLAYS = [
  "inline",
  "block",
] as const satisfies readonly NonNullable<MathAttrs["display"]>[];

const SHAPE_FILL_TYPES = [
  "none",
  "solid",
  "gradient",
  "pattern",
  "picture",
] as const satisfies readonly NonNullable<ShapeAttrs["fillType"]>[];

const SHAPE_GRADIENT_TYPES = [
  "linear",
  "radial",
  "rectangular",
  "path",
] as const satisfies readonly NonNullable<ShapeAttrs["gradientType"]>[];

const SHAPE_OUTLINE_CAPS = [
  "flat",
  "round",
  "square",
] as const satisfies readonly NonNullable<ShapeAttrs["outlineCap"]>[];

const SHAPE_OUTLINE_JOINS = [
  "bevel",
  "miter",
  "round",
] as const satisfies readonly NonNullable<ShapeAttrs["outlineJoin"]>[];

const SHAPE_LINE_END_TYPES = [
  "none",
  "triangle",
  "stealth",
  "diamond",
  "oval",
  "arrow",
] as const satisfies readonly NonNullable<
  ShapeAttrs["outlineHeadEnd"]
>["type"][];

const SHAPE_LINE_END_SIZES = [
  "sm",
  "med",
  "lg",
] as const satisfies readonly NonNullable<
  ShapeAttrs["outlineHeadEnd"]
>["width"][];

const EMPHASIS_MARK_TYPES = [
  "dot",
  "comma",
  "circle",
  "underDot",
] as const satisfies readonly NonNullable<EmphasisMarkAttrs["type"]>[];

// eigenpal #424 (gap 11) — w:effect values minus the no-op "none" sentinel.
// The mark is only minted when there is an actual animation to round-trip.
const TEXT_EFFECT_NON_NONE_VALUES = TEXT_EFFECT_VALUES.filter(
  (value): value is TextEffectAttrs["effect"] => value !== "none",
);

const NOTE_TYPES = [
  "footnote",
  "endnote",
] as const satisfies readonly NonNullable<FootnoteRefAttrs["noteType"]>[];

const NOTE_REF_VERT_ALIGNS = [
  "baseline",
  "superscript",
] as const satisfies readonly NonNullable<FootnoteRefAttrs["vertAlign"]>[];

const TEXT_BOX_DOCX_PLACEMENTS = [
  "standalone",
  "inlineWithPrevious",
] as const satisfies readonly NonNullable<TextBoxAttrs["_docxPlacement"]>[];

const TRACKED_CHANGE_MOVE_KINDS = [
  "moveTo",
  "moveFrom",
] as const satisfies readonly NonNullable<TrackedChangeMarkAttrs["moveKind"]>[];
const TRACKED_REVISION_ANCESTOR_TYPES = [
  "insertion",
  "deletion",
  "moveFrom",
  "moveTo",
] as const satisfies readonly TrackedRevisionAncestor["type"][];

const TEXT_BOX_TRACKED_CHANGE_TYPES = [
  "insertion",
  "deletion",
  "moveFrom",
  "moveTo",
] as const satisfies readonly NonNullable<
  TextBoxAttrs["_docxTrackedChange"]
>["type"][];

const HARD_BREAK_TYPES = [
  "column",
  "textWrapping",
] as const satisfies readonly NonNullable<HardBreakAttrs["breakType"]>[];

const HARD_BREAK_SOURCE_ELEMENTS = [
  "br",
  "cr",
] as const satisfies readonly NonNullable<HardBreakAttrs["sourceElement"]>[];

const PAGE_BREAK_CLEAR_VALUES = [
  "none",
  "left",
  "right",
  "all",
] as const satisfies readonly NonNullable<PageBreakRunAttrs["clear"]>[];

const RUN_FORMATTING_OVERRIDE_BOOLEAN_KEYS = [
  "bold",
  "italic",
  "strike",
  "allCaps",
  "smallCaps",
  "hidden",
  "emboss",
  "imprint",
  "shadow",
  "outline",
] as const satisfies readonly (keyof RunFormattingOverrideAttrs)[];

const RUN_FORMATTING_OVERRIDE_FALSE_KEYS = [
  "doubleStrike",
  "rtl",
] as const satisfies readonly (keyof RunFormattingOverrideAttrs)[];

const RUN_FORMATTING_OVERRIDE_STRING_SENTINELS = {
  color: ["auto"],
  effect: ["none"],
  emphasisMark: ["none"],
  highlight: ["none"],
  underline: ["none"],
  vertAlign: ["baseline"],
} as const satisfies Record<
  keyof Pick<
    RunFormattingOverrideAttrs,
    | "color"
    | "effect"
    | "emphasisMark"
    | "highlight"
    | "underline"
    | "vertAlign"
  >,
  readonly string[]
>;

const RUN_FORMATTING_OVERRIDE_NUMBER_SENTINELS = {
  kerning: 0,
  position: 0,
  scale: 100,
  spacing: 0,
} as const satisfies Record<
  keyof Pick<
    RunFormattingOverrideAttrs,
    "kerning" | "position" | "scale" | "spacing"
  >,
  number
>;

const RUN_FORMATTING_OVERRIDE_DIRECT_FONT_PROPERTIES = [
  "fontFamily",
  "fontSize",
  "color",
] as const;

const SECTION_ORIENTATIONS = ["portrait", "landscape"] as const;
const SECTION_START_TYPES = [
  "continuous",
  "nextPage",
  "oddPage",
  "evenPage",
  "nextColumn",
] as const;
const SECTION_VERTICAL_ALIGNMENTS = [
  "top",
  "center",
  "both",
  "bottom",
] as const;
const OMITTED_GRID_SLOT_VALUES = ["before", "after"] as const;

const hardBreakAttrsCache = new WeakMap<PMNode, HardBreakAttrs>();
const pageBreakRunAttrsCache = new WeakMap<PMNode, PageBreakRunAttrs>();
const tabAttrsCache = new WeakMap<PMNode, TabAttrs>();
const symbolAttrsCache = new WeakMap<PMNode, SymbolAttrs>();
const preservedXmlAttrsCache = new WeakMap<PMNode, PreservedXmlAttrs>();
const preservedBlockAttrsCache = new WeakMap<PMNode, PreservedBlockAttrs>();
const tableCellAttrsCache = new WeakMap<PMNode, TableCellAttrs>();
const imageAttrsCache = new WeakMap<PMNode, ImageAttrs>();
const fieldAttrsCache = new WeakMap<PMNode, FieldAttrs>();
const mathAttrsCache = new WeakMap<PMNode, MathAttrs>();
const sdtAttrsCache = new WeakMap<PMNode, SdtAttrs>();
const shapeAttrsCache = new WeakMap<PMNode, ShapeAttrs>();
const textBoxAttrsCache = new WeakMap<PMNode, TextBoxAttrs>();

const underlineAttrsCache = new WeakMap<Mark, UnderlineAttrs>();
const strikeAttrsCache = new WeakMap<Mark, StrikeAttrs>();
const textColorAttrsCache = new WeakMap<Mark, TextColorAttrs>();
const highlightAttrsCache = new WeakMap<Mark, HighlightAttrs>();
const runShadingAttrsCache = new WeakMap<Mark, RunShadingAttrs>();
const fontSizeAttrsCache = new WeakMap<Mark, FontSizeAttrs>();
const fontFamilyAttrsCache = new WeakMap<Mark, FontFamilyAttrs>();
const languageAttrsCache = new WeakMap<Mark, LanguageAttrs>();
const characterSpacingAttrsCache = new WeakMap<Mark, CharacterSpacingAttrs>();
const characterStyleAttrsCache = new WeakMap<Mark, CharacterStyleAttrs>();
const emphasisMarkAttrsCache = new WeakMap<Mark, EmphasisMarkAttrs>();
const textEffectAttrsCache = new WeakMap<Mark, TextEffectAttrs>();
const footnoteRefAttrsCache = new WeakMap<Mark, FootnoteRefAttrs>();
const commentAttrsCache = new WeakMap<Mark, CommentAttrs>();
const trackedChangeAttrsCache = new WeakMap<Mark, TrackedChangeMarkAttrs>();
const runPropertyChangeAttrsCache = new WeakMap<
  Mark,
  RunPropertyChangeMarkAttrs
>();
const runIdentityAttrsCache = new WeakMap<Mark, RunIdentityMarkAttrs>();
const inlineWrapperAttrsCache = new WeakMap<Mark, InlineWrapperAttrs>();
const runFormattingOverrideAttrsCache = new WeakMap<
  Mark,
  RunFormattingOverrideAttrs
>();
const hyperlinkAttrsCache = new WeakMap<Mark, HyperlinkAttrs>();

/**
 * Read a node's attrs once per node. Nodes are immutable, and one conversion
 * reads each paragraph, table and row several times (node validation, the
 * bookmark walk, numbering). The cached result is frozen, value and issues
 * included, so no caller can change what the next one reads.
 */
const memoizeNodeAttrsReader = <T extends object>(
  read: (node: PMNode) => ReadProseMirrorAttrsResult<T>,
): ((node: PMNode) => ReadProseMirrorAttrsResult<Readonly<T>>) => {
  const results = new WeakMap<
    PMNode,
    ReadProseMirrorAttrsResult<Readonly<T>>
  >();
  return (node) => {
    const cached = results.get(node);
    if (cached !== undefined) {
      return cached;
    }
    const result = freezeAttrsResult(read(node));
    results.set(node, result);
    return result;
  };
};

const freezeAttrsResult = <T extends object>(
  result: ReadProseMirrorAttrsResult<T>,
): ReadProseMirrorAttrsResult<Readonly<T>> => {
  if (!result.ok) {
    const issues = result.issues.map((issue) => Object.freeze({ ...issue }));
    return Object.freeze({ ok: false, issues: Object.freeze(issues) });
  }
  return Object.freeze({ ok: true, value: Object.freeze(result.value) });
};

const readParagraphAttrsUncached = (
  node: PMNode,
): ReadProseMirrorAttrsResult<ParagraphAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "paragraph", issues);

  const paragraphMark = attrs["pPrMark"];
  if (
    isRecord(paragraphMark) &&
    paragraphMark["resolutionJoin"] !== undefined &&
    !isParagraphMarkResolutionJoin(paragraphMark["resolutionJoin"])
  ) {
    issues.push({
      path: "paragraph.attrs.pPrMark.resolutionJoin",
      message: "Expected a non-negative bounded paragraph cut depth.",
    });
  }
  if (
    isRecord(paragraphMark) &&
    paragraphMark["handsOverProperties"] !== undefined &&
    (paragraphMark["kind"] !== "del" ||
      paragraphMark["handsOverProperties"] !== true)
  ) {
    issues.push({
      path: "paragraph.attrs.pPrMark.handsOverProperties",
      message: "Expected true on a deleted paragraph mark.",
    });
  }
  if (
    isRecord(paragraphMark) &&
    paragraphMark["joinsPastTables"] !== undefined &&
    (paragraphMark["kind"] !== "del" ||
      (paragraphMark["joinsPastTables"] !== true &&
        paragraphMark["joinsPastTables"] !== "awaitingTables"))
  ) {
    issues.push({
      path: "paragraph.attrs.pPrMark.joinsPastTables",
      message: 'Expected true or "awaitingTables" on a deleted paragraph mark.',
    });
  }
  if (
    isRecord(paragraphMark) &&
    paragraphMark["awaitsFollower"] !== undefined &&
    ((paragraphMark["kind"] !== "del" &&
      paragraphMark["kind"] !== "moveFrom") ||
      paragraphMark["awaitsFollower"] !== true)
  ) {
    issues.push({
      path: "paragraph.attrs.pPrMark.awaitsFollower",
      message: "Expected true on a paragraph mark deleted or moved away.",
    });
  }
  if (
    isRecord(paragraphMark) &&
    paragraphMark["emptiedCutPiece"] !== undefined &&
    ((paragraphMark["kind"] !== "ins" && paragraphMark["kind"] !== "moveTo") ||
      (paragraphMark["emptiedCutPiece"] !== "before" &&
        paragraphMark["emptiedCutPiece"] !== "after"))
  ) {
    issues.push({
      path: "paragraph.attrs.pPrMark.emptiedCutPiece",
      message: 'Expected "before" or "after" on an added paragraph mark.',
    });
  }
  optionalString(attrs, "paraId", "paragraph.attrs.paraId", issues);
  optionalString(
    attrs,
    "_docxParagraphSourceToken",
    "paragraph.attrs._docxParagraphSourceToken",
    issues,
  );
  optionalString(attrs, "textId", "paragraph.attrs.textId", issues);
  optionalOneOf(
    attrs,
    "alignment",
    "paragraph.attrs.alignment",
    issues,
    PARAGRAPH_ALIGNMENT_VALUES,
  );
  optionalOneOf(
    attrs,
    "alignmentFromStyle",
    "paragraph.attrs.alignmentFromStyle",
    issues,
    PARAGRAPH_ALIGNMENT_VALUES,
  );
  optionalString(attrs, "styleId", "paragraph.attrs.styleId", issues);
  optionalNumber(
    attrs,
    "_tableOfContentsLevel",
    "paragraph.attrs._tableOfContentsLevel",
    issues,
  );
  optionalBoolean(attrs, "kinsoku", "paragraph.attrs.kinsoku", issues);
  optionalBoolean(attrs, "autoSpaceDE", "paragraph.attrs.autoSpaceDE", issues);
  optionalBoolean(attrs, "autoSpaceDN", "paragraph.attrs.autoSpaceDN", issues);
  optionalBoolean(
    attrs,
    "overflowPunctuation",
    "paragraph.attrs.overflowPunctuation",
    issues,
  );
  optionalBoolean(
    attrs,
    "suppressAutoHyphens",
    "paragraph.attrs.suppressAutoHyphens",
    issues,
  );
  optionalBoolean(
    attrs,
    "suppressLineNumbers",
    "paragraph.attrs.suppressLineNumbers",
    issues,
  );
  optionalNumber(attrs, "spaceBefore", "paragraph.attrs.spaceBefore", issues);
  optionalNumber(attrs, "spaceAfter", "paragraph.attrs.spaceAfter", issues);
  optionalNumber(attrs, "lineSpacing", "paragraph.attrs.lineSpacing", issues);
  optionalLineSpacingProvenance(
    attrs,
    "lineSpacingExplicit",
    "paragraph.attrs.lineSpacingExplicit",
    issues,
  );
  optionalBoolean(attrs, "snapToGrid", "paragraph.attrs.snapToGrid", issues);
  optionalOneOf(
    attrs,
    "lineSpacingRule",
    "paragraph.attrs.lineSpacingRule",
    issues,
    LINE_SPACING_RULE_VALUES,
  );
  optionalNumber(attrs, "indentLeft", "paragraph.attrs.indentLeft", issues);
  optionalNumber(attrs, "indentRight", "paragraph.attrs.indentRight", issues);
  optionalNumber(
    attrs,
    "indentFirstLine",
    "paragraph.attrs.indentFirstLine",
    issues,
  );
  optionalBoolean(
    attrs,
    "hangingIndent",
    "paragraph.attrs.hangingIndent",
    issues,
  );
  optionalOutlineLevel(
    attrs,
    "outlineLevel",
    "paragraph.attrs.outlineLevel",
    issues,
  );
  optionalString(attrs, "listNumFmt", "paragraph.attrs.listNumFmt", issues);
  optionalBoolean(
    attrs,
    "listIsBullet",
    "paragraph.attrs.listIsBullet",
    issues,
  );
  optionalBoolean(attrs, "listIsLegal", "paragraph.attrs.listIsLegal", issues);
  optionalString(attrs, "listMarker", "paragraph.attrs.listMarker", issues);
  optionalString(
    attrs,
    "listMarkerTemplate",
    "paragraph.attrs.listMarkerTemplate",
    issues,
  );
  optionalString(
    attrs,
    "listFoldedMarkerSuffix",
    "paragraph.attrs.listFoldedMarkerSuffix",
    issues,
  );
  optionalBoolean(
    attrs,
    "listMarkerHidden",
    "paragraph.attrs.listMarkerHidden",
    issues,
  );
  optionalTextFormatting(
    attrs,
    "listMarkerFormatting",
    "paragraph.attrs.listMarkerFormatting",
    issues,
  );
  optionalOneOf(
    attrs,
    "listMarkerAlignment",
    "paragraph.attrs.listMarkerAlignment",
    issues,
    ["left", "center", "right"],
  );
  optionalString(
    attrs,
    "listMarkerSuffix",
    "paragraph.attrs.listMarkerSuffix",
    issues,
  );
  optionalBoolean(
    attrs,
    "listMarkerAllCaps",
    "paragraph.attrs.listMarkerAllCaps",
    issues,
  );
  optionalNumber(
    attrs,
    "listImplicitChildLevelAdvances",
    "paragraph.attrs.listImplicitChildLevelAdvances",
    issues,
  );
  optionalNumber(
    attrs,
    "listMarkerSecondSlotOffsetTwips",
    "paragraph.attrs.listMarkerSecondSlotOffsetTwips",
    issues,
  );
  optionalNumber(
    attrs,
    "listStartOverride",
    "paragraph.attrs.listStartOverride",
    issues,
  );
  optionalBoolean(
    attrs,
    "pageBreakBefore",
    "paragraph.attrs.pageBreakBefore",
    issues,
  );
  optionalBoolean(
    attrs,
    "_instructionContinues",
    "paragraph.attrs._instructionContinues",
    issues,
  );
  optionalBoolean(
    attrs,
    "renderedPageBreakBefore",
    "paragraph.attrs.renderedPageBreakBefore",
    issues,
  );
  optionalBoolean(
    attrs,
    "_trailingPageBreak",
    "paragraph.attrs._trailingPageBreak",
    issues,
  );
  optionalBoolean(
    attrs,
    "_pageBreakCarrier",
    "paragraph.attrs._pageBreakCarrier",
    issues,
  );
  optionalBoolean(
    attrs,
    "runInWithNext",
    "paragraph.attrs.runInWithNext",
    issues,
  );
  optionalBoolean(attrs, "keepNext", "paragraph.attrs.keepNext", issues);
  optionalBoolean(attrs, "keepLines", "paragraph.attrs.keepLines", issues);
  optionalBoolean(
    attrs,
    "widowControl",
    "paragraph.attrs.widowControl",
    issues,
  );
  optionalBoolean(
    attrs,
    "contextualSpacing",
    "paragraph.attrs.contextualSpacing",
    issues,
  );
  const direction = attrs["direction"];
  if (
    direction !== undefined &&
    direction !== null &&
    !isParagraphDirection(direction)
  ) {
    issues.push({
      path: "paragraph.attrs.direction",
      message: "Expected a ParagraphDirection.",
    });
  }
  optionalStringArray(
    attrs,
    "listLevelNumFmts",
    "paragraph.attrs.listLevelNumFmts",
    issues,
  );
  optionalNumberArray(
    attrs,
    "listLevelStarts",
    "paragraph.attrs.listLevelStarts",
    issues,
  );
  optionalTabStops(
    attrs,
    "listLevelTabs",
    "paragraph.attrs.listLevelTabs",
    issues,
  );
  optionalNumber(
    attrs,
    "listAbstractNumId",
    "paragraph.attrs.listAbstractNumId",
    issues,
  );
  optionalBorderMap(attrs, "borders", "paragraph.attrs.borders", issues, [
    "top",
    "bottom",
    "left",
    "right",
    "between",
    "bar",
  ]);
  optionalShading(attrs, "shading", "paragraph.attrs.shading", issues);
  optionalTabStops(attrs, "tabs", "paragraph.attrs.tabs", issues);
  optionalRecord(
    attrs,
    "spacingExplicit",
    "paragraph.attrs.spacingExplicit",
    issues,
  );
  optionalRecord(
    attrs,
    "spacingFromDocDefaults",
    "paragraph.attrs.spacingFromDocDefaults",
    issues,
  );
  optionalRecord(
    attrs,
    "spacingFromImplicitDefaultStyle",
    "paragraph.attrs.spacingFromImplicitDefaultStyle",
    issues,
  );
  optionalTextFormatting(
    attrs,
    "defaultTextFormatting",
    "paragraph.attrs.defaultTextFormatting",
    issues,
  );
  optionalTextFormatting(
    attrs,
    "_tableRunFormatting",
    "paragraph.attrs._tableRunFormatting",
    issues,
  );
  optionalParagraphNumbering(attrs, "numPr", "paragraph.attrs.numPr", issues);
  optionalParagraphNumbering(
    attrs,
    "numPrFromStyle",
    "paragraph.attrs.numPrFromStyle",
    issues,
  );
  optionalNestedRecord(
    attrs,
    "_originalFormatting",
    "paragraph.attrs._originalFormatting",
    issues,
    validateParagraphFormatting,
  );
  optionalBookmarkArray(attrs["bookmarks"], issues);
  optionalEmptyHyperlinkArray(attrs["_emptyHyperlinks"], issues);
  optionalAutospacingBase(attrs, "paragraph.attrs._autospacingBase", issues);
  optionalSectionProperties(
    attrs,
    "_sectionProperties",
    "paragraph.attrs._sectionProperties",
    issues,
  );
  optionalPropertyChanges(
    attrs,
    "_propertyChanges",
    "paragraph.attrs._propertyChanges",
    issues,
    ["paragraphPropertyChange"],
  );
  optionalPreservedAttributes(
    attrs,
    "_preservedAttributes",
    "paragraph.attrs._preservedAttributes",
    issues,
  );

  return attrsResult(attrs, issues);
};

export const readParagraphAttrs: (
  node: PMNode,
) => ReadProseMirrorAttrsResult<Readonly<ParagraphAttrs>> =
  memoizeNodeAttrsReader(readParagraphAttrsUncached);

export const expectParagraphAttrs = (node: PMNode): Readonly<ParagraphAttrs> =>
  expectAttrs(readParagraphAttrs(node), "paragraph attrs");

export const readHardBreakAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<HardBreakAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "hardBreak", issues);

  optionalOneOf(
    attrs,
    "sourceElement",
    "hardBreak.attrs.sourceElement",
    issues,
    HARD_BREAK_SOURCE_ELEMENTS,
  );
  optionalOneOf(
    attrs,
    "breakType",
    "hardBreak.attrs.breakType",
    issues,
    HARD_BREAK_TYPES,
  );
  optionalOneOf(
    attrs,
    "clear",
    "hardBreak.attrs.clear",
    issues,
    PAGE_BREAK_CLEAR_VALUES,
  );
  if (attrs["sourceElement"] === "cr") {
    if (attrs["breakType"] !== undefined && attrs["breakType"] !== null) {
      issues.push({
        path: "hardBreak.attrs.breakType",
        message: "Not allowed on a carriage-return element.",
      });
    }
    if (attrs["clear"] !== undefined && attrs["clear"] !== null) {
      issues.push({
        path: "hardBreak.attrs.clear",
        message: "Not allowed on a carriage-return element.",
      });
    }
  }

  return attrsResult(attrs, issues);
};

export const expectHardBreakAttrs = (node: PMNode): HardBreakAttrs =>
  expectCachedNodeAttrs(
    node,
    hardBreakAttrsCache,
    readHardBreakAttrs,
    "hard break attrs",
  );

export const readPageBreakRunAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<PageBreakRunAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "pageBreakRun", issues);

  optionalOneOf(
    attrs,
    "clear",
    "pageBreakRun.attrs.clear",
    issues,
    PAGE_BREAK_CLEAR_VALUES,
  );

  return attrsResult(attrs, issues);
};

export const expectPageBreakRunAttrs = (node: PMNode): PageBreakRunAttrs =>
  expectCachedNodeAttrs(
    node,
    pageBreakRunAttrsCache,
    readPageBreakRunAttrs,
    "page break run attrs",
  );

export const readTabAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<TabAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "tab", issues);

  optionalRecord(attrs, "positional", "tab.attrs.positional", issues);
  const positional = attrs["positional"];
  if (isRecord(positional)) {
    optionalOneOf(
      positional,
      "relativeTo",
      "tab.attrs.positional.relativeTo",
      issues,
      POSITIONAL_TAB_RELATIVE_TO_VALUES,
    );
    optionalOneOf(
      positional,
      "alignment",
      "tab.attrs.positional.alignment",
      issues,
      POSITIONAL_TAB_ALIGNMENT_VALUES,
    );
    optionalOneOf(
      positional,
      "leader",
      "tab.attrs.positional.leader",
      issues,
      POSITIONAL_TAB_LEADER_VALUES,
    );
  }

  return attrsResult(attrs, issues);
};

export const expectTabAttrs = (node: PMNode): TabAttrs =>
  expectCachedNodeAttrs(node, tabAttrsCache, readTabAttrs, "tab attrs");

export const readSymbolAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<SymbolAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "symbol", issues);

  requiredString(attrs, "font", "symbol.attrs.font", issues);
  requiredString(attrs, "char", "symbol.attrs.char", issues);
  // Both are optional on `CT_Sym`, and an empty string here is the parser's
  // record of an attribute the document did not write. Refusing the projection
  // would stop a document Word opens from reaching the editor at all.
  if (
    typeof attrs["char"] === "string" &&
    attrs["char"] !== "" &&
    !isOoxmlSymbolCharacter(attrs["char"])
  ) {
    issues.push({
      path: "symbol.attrs.char",
      message: "Expected exactly four hexadecimal digits.",
    });
  }

  return attrsResult(attrs, issues);
};

export const expectSymbolAttrs = (node: PMNode): SymbolAttrs =>
  expectCachedNodeAttrs(
    node,
    symbolAttrsCache,
    readSymbolAttrs,
    "symbol attrs",
  );

export const readPreservedXmlAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<PreservedXmlAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "preservedXml", issues);

  requiredString(attrs, "xml", "preservedXml.attrs.xml", issues);
  requiredString(attrs, "text", "preservedXml.attrs.text", issues);
  const folded = attrs["foldedListNumber"];
  if (folded !== undefined && folded !== null && !isFoldedListNumber(folded)) {
    issues.push({
      path: "preservedXml.attrs.foldedListNumber",
      message: "Expected a folded list-number field or tab.",
    });
  }
  // The level decides whether the save path writes the markup inside a `w:r`.
  // A value the schema does not name is not a default to fall back on: it
  // would put a paragraph child in a run, which Word reports as unreadable.
  if (!PRESERVED_XML_LEVEL_VALUES.has(attrs["level"])) {
    issues.push({
      path: "preservedXml.attrs.level",
      message: `Expected one of ${[...PRESERVED_XML_LEVEL_VALUES].join(", ")}.`,
    });
  }

  return attrsResult(attrs, issues);
};

export const expectPreservedXmlAttrs = (node: PMNode): PreservedXmlAttrs =>
  expectCachedNodeAttrs(
    node,
    preservedXmlAttrsCache,
    readPreservedXmlAttrs,
    "preservedXml attrs",
  );

export const readPreservedBlockAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<PreservedBlockAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "preservedBlock", issues);

  requiredString(attrs, "xml", "preservedBlock.attrs.xml", issues);
  optionalString(
    attrs,
    "readerText",
    "preservedBlock.attrs.readerText",
    issues,
  );

  return attrsResult(attrs, issues);
};

export const expectPreservedBlockAttrs = (node: PMNode): PreservedBlockAttrs =>
  expectCachedNodeAttrs(
    node,
    preservedBlockAttrsCache,
    readPreservedBlockAttrs,
    "preservedBlock attrs",
  );

const readTableAttrsUncached = (
  node: PMNode,
): ReadProseMirrorAttrsResult<TableAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "table", issues);

  optionalString(attrs, "styleId", "table.attrs.styleId", issues);
  optionalNumber(attrs, "width", "table.attrs.width", issues);
  optionalOneOf(
    attrs,
    "widthType",
    "table.attrs.widthType",
    issues,
    TABLE_WIDTH_TYPE_VALUES,
  );
  optionalOneOf(
    attrs,
    "justification",
    "table.attrs.justification",
    issues,
    TABLE_JUSTIFICATION_VALUES,
  );
  optionalNumberArray(
    attrs,
    "columnWidths",
    "table.attrs.columnWidths",
    issues,
  );
  optionalRecord(attrs, "floating", "table.attrs.floating", issues);
  optionalInsetMap(attrs, "cellMargins", "table.attrs.cellMargins", issues);
  optionalRecord(attrs, "look", "table.attrs.look", issues);
  optionalBorderMap(attrs, "borders", "table.attrs.borders", issues, [
    "top",
    "bottom",
    "left",
    "right",
    "insideH",
    "insideV",
  ]);
  optionalOneOf(
    attrs,
    "_resolvedJustification",
    "table.attrs._resolvedJustification",
    issues,
    TABLE_JUSTIFICATION_VALUES,
  );
  optionalBoolean(attrs, "_resolvedBidi", "table.attrs._resolvedBidi", issues);
  optionalRecord(
    attrs,
    "_originalFormatting",
    "table.attrs._originalFormatting",
    issues,
  );
  optionalPositionedRanges({
    value: attrs["_bookmarks"],
    path: "table.attrs._bookmarks",
    kind: "bookmark",
    issues,
  });
  optionalTablePreservedMarkup(
    attrs,
    "_preserved",
    "table.attrs._preserved",
    issues,
  );
  optionalTableContentCarriers(
    attrs,
    "carrierStack",
    "table.attrs.carrierStack",
    issues,
  );

  return attrsResult(attrs, issues);
};

export const readTableAttrs: (
  node: PMNode,
) => ReadProseMirrorAttrsResult<Readonly<TableAttrs>> = memoizeNodeAttrsReader(
  readTableAttrsUncached,
);

export const expectTableAttrs = (node: PMNode): Readonly<TableAttrs> =>
  expectAttrs(readTableAttrs(node), "table attrs");

const readTableRowAttrsUncached = (
  node: PMNode,
): ReadProseMirrorAttrsResult<TableRowAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "tableRow", issues);

  optionalNumber(attrs, "height", "tableRow.attrs.height", issues);
  optionalOneOf(
    attrs,
    "heightRule",
    "tableRow.attrs.heightRule",
    issues,
    TABLE_ROW_HEIGHT_RULE_VALUES,
  );
  optionalNumber(
    attrs,
    "_resolvedHeight",
    "tableRow.attrs._resolvedHeight",
    issues,
  );
  optionalOneOf(
    attrs,
    "_resolvedHeightRule",
    "tableRow.attrs._resolvedHeightRule",
    issues,
    TABLE_ROW_HEIGHT_RULE_VALUES,
  );
  optionalBoolean(attrs, "isHeader", "tableRow.attrs.isHeader", issues);
  optionalBoolean(
    attrs,
    "_resolvedHeader",
    "tableRow.attrs._resolvedHeader",
    issues,
  );
  optionalBoolean(attrs, "hidden", "tableRow.attrs.hidden", issues);
  optionalOneOf(
    attrs,
    "_resolvedJustification",
    "tableRow.attrs._resolvedJustification",
    issues,
    TABLE_JUSTIFICATION_VALUES,
  );
  optionalRecord(
    attrs,
    "_originalFormatting",
    "tableRow.attrs._originalFormatting",
    issues,
  );
  optionalRecord(
    attrs,
    "_tablePropertyExceptions",
    "tableRow.attrs._tablePropertyExceptions",
    issues,
  );
  optionalTableRowRevision(attrs, "trIns", issues);
  optionalTableRowRevision(attrs, "trDel", issues);
  if (attrs["trIns"] != null && attrs["trDel"] != null) {
    issues.push({
      path: "tableRow.attrs",
      message: "Expected at most one structural revision marker.",
    });
  }
  optionalPreservedAttributes(
    attrs,
    "_preservedAttributes",
    "tableRow.attrs._preservedAttributes",
    issues,
  );
  optionalPositionedRanges({
    value: attrs["_bookmarks"],
    path: "tableRow.attrs._bookmarks",
    kind: "bookmark",
    issues,
  });
  optionalPositionedRanges({
    value: attrs["_moveRangeMarkers"],
    path: "tableRow.attrs._moveRangeMarkers",
    kind: "move",
    issues,
  });
  optionalContentControls(attrs, "tableRow.attrs.contentControls", issues);
  optionalTableContentCarriers(
    attrs,
    "carrierStack",
    "tableRow.attrs.carrierStack",
    issues,
  );
  optionalTablePreservedMarkup(
    attrs,
    "_preserved",
    "tableRow.attrs._preserved",
    issues,
  );

  return attrsResult(attrs, issues);
};

export const readTableRowAttrs: (
  node: PMNode,
) => ReadProseMirrorAttrsResult<Readonly<TableRowAttrs>> =
  memoizeNodeAttrsReader(readTableRowAttrsUncached);

export const expectTableRowAttrs = (node: PMNode): Readonly<TableRowAttrs> =>
  expectAttrs(readTableRowAttrs(node), "table row attrs");

export const readTableCellAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<TableCellAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeTypeOneOf(node, ["tableCell", "tableHeader"], issues);

  optionalString(attrs, "_docxCellId", "tableCell.attrs._docxCellId", issues);
  requiredNumber(attrs, "colspan", "tableCell.attrs.colspan", issues);
  requiredNumber(attrs, "rowspan", "tableCell.attrs.rowspan", issues);
  optionalOneOf(
    attrs,
    "_omittedGridSlot",
    "tableCell.attrs._omittedGridSlot",
    issues,
    OMITTED_GRID_SLOT_VALUES,
  );
  optionalNumberArray(attrs, "colwidth", "tableCell.attrs.colwidth", issues, {
    allowNull: true,
  });
  optionalNumber(attrs, "width", "tableCell.attrs.width", issues);
  optionalOneOf(
    attrs,
    "widthType",
    "tableCell.attrs.widthType",
    issues,
    TABLE_WIDTH_TYPE_VALUES,
  );
  optionalAuthoredWidth(attrs, issues);
  optionalOneOf(
    attrs,
    "verticalAlign",
    "tableCell.attrs.verticalAlign",
    issues,
    TABLE_CELL_VERTICAL_ALIGNMENT_VALUES,
  );
  optionalOneOf(
    attrs,
    "_resolvedVerticalAlign",
    "tableCell.attrs._resolvedVerticalAlign",
    issues,
    TABLE_CELL_VERTICAL_ALIGNMENT_VALUES,
  );
  optionalString(
    attrs,
    "backgroundColor",
    "tableCell.attrs.backgroundColor",
    issues,
  );
  optionalString(
    attrs,
    "_resolvedBackgroundColor",
    "tableCell.attrs._resolvedBackgroundColor",
    issues,
  );
  optionalOneOf(
    attrs,
    "textDirection",
    "tableCell.attrs.textDirection",
    issues,
    TEXT_DIRECTION_VALUES,
  );
  optionalBoolean(attrs, "noWrap", "tableCell.attrs.noWrap", issues);
  optionalBoolean(attrs, "hideMark", "tableCell.attrs.hideMark", issues);
  optionalBorderMap(attrs, "borders", "tableCell.attrs.borders", issues, [
    "top",
    "bottom",
    "left",
    "right",
    "topLeftToBottomRight",
    "topRightToBottomLeft",
  ]);
  optionalInsetMap(attrs, "margins", "tableCell.attrs.margins", issues);
  optionalRecord(
    attrs,
    "_originalFormatting",
    "tableCell.attrs._originalFormatting",
    issues,
  );
  optionalTableCellRevision(attrs, issues);
  optionalContentControls(attrs, "tableCell.attrs.contentControls", issues);
  optionalTableContentCarriers(
    attrs,
    "carrierStack",
    "tableCell.attrs.carrierStack",
    issues,
  );
  optionalBoolean(
    attrs,
    "_preserveVMergeRestart",
    "tableCell.attrs._preserveVMergeRestart",
    issues,
  );
  return attrsResult(attrs, issues);
};

export const expectTableCellAttrs = (node: PMNode): TableCellAttrs =>
  expectCachedNodeAttrs(
    node,
    tableCellAttrsCache,
    readTableCellAttrs,
    "table cell attrs",
  );

export const readImageAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<ImageAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "image", issues);

  requiredString(attrs, "src", "image.attrs.src", issues);
  optionalString(attrs, "docPrName", "image.attrs.docPrName", issues);
  optionalNestedRecord(
    attrs,
    "pictureNames",
    "image.attrs.pictureNames",
    issues,
    (names, path, nestedIssues) => {
      for (const key of Object.keys(PICTURE_NAME_DOM_ATTRIBUTES))
        optionalString(names, key, `${path}.${key}`, nestedIssues);
    },
  );
  optionalString(attrs, "alt", "image.attrs.alt", issues);
  optionalString(attrs, "title", "image.attrs.title", issues);
  optionalString(attrs, "rId", "image.attrs.rId", issues);
  optionalNumber(attrs, "width", "image.attrs.width", issues);
  optionalNumber(attrs, "height", "image.attrs.height", issues);
  optionalOneOf(
    attrs,
    "wrapType",
    "image.attrs.wrapType",
    issues,
    IMAGE_WRAP_TYPE_VALUES,
  );
  optionalOneOf(
    attrs,
    "displayMode",
    "image.attrs.displayMode",
    issues,
    IMAGE_DISPLAY_MODES,
  );
  optionalOneOf(
    attrs,
    "cssFloat",
    "image.attrs.cssFloat",
    issues,
    IMAGE_CSS_FLOATS,
  );
  optionalString(attrs, "transform", "image.attrs.transform", issues);
  optionalNumber(attrs, "docxRotation", "image.attrs.docxRotation", issues);
  optionalBoolean(attrs, "docxFlipH", "image.attrs.docxFlipH", issues);
  optionalBoolean(attrs, "docxFlipV", "image.attrs.docxFlipV", issues);
  optionalNumber(attrs, "distTop", "image.attrs.distTop", issues);
  optionalNumber(attrs, "distBottom", "image.attrs.distBottom", issues);
  optionalNumber(attrs, "distLeft", "image.attrs.distLeft", issues);
  optionalNumber(attrs, "distRight", "image.attrs.distRight", issues);
  optionalNumber(attrs, "opacity", "image.attrs.opacity", issues);
  optionalNumber(attrs, "brightness", "image.attrs.brightness", issues);
  optionalNumber(attrs, "contrast", "image.attrs.contrast", issues);
  optionalNumber(attrs, "cropTop", "image.attrs.cropTop", issues);
  optionalNumber(attrs, "cropRight", "image.attrs.cropRight", issues);
  optionalNumber(attrs, "cropBottom", "image.attrs.cropBottom", issues);
  optionalNumber(attrs, "cropLeft", "image.attrs.cropLeft", issues);
  optionalNumber(attrs, "paddingTop", "image.attrs.paddingTop", issues);
  optionalNumber(attrs, "paddingRight", "image.attrs.paddingRight", issues);
  optionalNumber(attrs, "paddingBottom", "image.attrs.paddingBottom", issues);
  optionalNumber(attrs, "paddingLeft", "image.attrs.paddingLeft", issues);
  optionalImagePosition(attrs, "position", "image.attrs.position", issues);
  optionalDrawingAnchor(attrs, "anchor", "image.attrs.anchor", issues);
  optionalWrapDistanceSlots(
    attrs,
    "wrapDistanceSlots",
    "image.attrs.wrapDistanceSlots",
    issues,
  );
  optionalEffectExtentSlots(
    attrs,
    "wrapEffectExtentSlots",
    "image.attrs.wrapEffectExtentSlots",
    issues,
  );
  optionalWrapPolygon(attrs, "wrapPolygon", "image.attrs.wrapPolygon", issues);
  optionalBoolean(attrs, "decorative", "image.attrs.decorative", issues);
  optionalBoolean(attrs, "hidden", "image.attrs.hidden", issues);
  optionalStringArray(
    attrs,
    "docPrExtensions",
    "image.attrs.docPrExtensions",
    issues,
  );
  optionalImageFrameLocks(
    attrs,
    "frameLocks",
    "image.attrs.frameLocks",
    issues,
  );
  optionalAuthoredEmu(
    attrs,
    "_docxAuthoredEmu",
    "image.attrs._docxAuthoredEmu",
    issues,
    IMAGE_AUTHORED_EMU_ATTRS,
  );
  optionalNumber(attrs, "borderWidth", "image.attrs.borderWidth", issues);
  optionalString(attrs, "borderColor", "image.attrs.borderColor", issues);
  optionalString(attrs, "borderStyle", "image.attrs.borderStyle", issues);
  optionalOneOf(
    attrs,
    "wrapText",
    "image.attrs.wrapText",
    issues,
    IMAGE_WRAP_TEXT_VALUES,
  );
  optionalString(attrs, "hlinkHref", "image.attrs.hlinkHref", issues);
  optionalString(attrs, "hlinkRId", "image.attrs.hlinkRId", issues);
  optionalDocPrLink(
    attrs,
    "hlinkClickSource",
    "image.attrs.hlinkClickSource",
    issues,
  );
  optionalString(attrs, "hlinkHoverXml", "image.attrs.hlinkHoverXml", issues);
  optionalString(attrs, "docPrId", "image.attrs.docPrId", issues);
  optionalString(attrs, "_docxRawXml", "image.attrs._docxRawXml", issues);
  optionalOneOf(
    attrs,
    "_docxRawXmlMode",
    "image.attrs._docxRawXmlMode",
    issues,
    Object.values(DRAWING_RAW_XML_MODES),
  );
  optionalString(
    attrs,
    "_docxRawImageFingerprint",
    "image.attrs._docxRawImageFingerprint",
    issues,
  );
  optionalLiftedGroupTextBoxes(
    attrs,
    "_docxLiftedTextBoxes",
    "image.attrs._docxLiftedTextBoxes",
    issues,
  );
  // Only a group the preview draws lifts text boxes out of its XML.
  if (
    attrs["_docxLiftedTextBoxes"] !== undefined &&
    attrs["_docxLiftedTextBoxes"] !== null &&
    attrs["_docxRawXmlMode"] !== DRAWING_RAW_XML_MODES.PREVIEW_ONLY
  ) {
    issues.push({
      path: "image.attrs._docxLiftedTextBoxes",
      message: "Only a preview-only drawing lifts text boxes.",
    });
  }
  const rawXml = attrs["_docxRawXml"];
  // Every mode classifies captured raw XML, so a classified drawing without it
  // is incoherent: the model union makes `rawXml` required on both branches.
  if (
    isDrawingRawXmlMode(attrs["_docxRawXmlMode"]) &&
    (typeof rawXml !== "string" || rawXml.trim().length === 0)
  ) {
    issues.push({
      path: "image.attrs._docxRawXml",
      message: "Classified drawings require raw XML.",
    });
  }
  optionalBoolean(
    attrs,
    "_docxObjectPreview",
    "image.attrs._docxObjectPreview",
    issues,
  );

  return attrsResult(attrs, issues);
};

export const expectImageAttrs = (node: PMNode): ImageAttrs =>
  expectCachedNodeAttrs(node, imageAttrsCache, readImageAttrs, "image attrs");

const validateEmptyFieldResultRuns = (
  value: unknown,
  issues: ProseMirrorAttrIssue[],
): void => {
  if (!Array.isArray(value) || value.length === 0) {
    issues.push({
      path: "field.attrs._docxEmptyResultRuns",
      message: "Expected a nonempty array of empty runs.",
    });
    return;
  }

  for (const [index, run] of value.entries()) {
    const path = `field.attrs._docxEmptyResultRuns[${index}]`;
    if (!isRecord(run) || run["type"] !== "run") {
      issues.push({ path, message: "Expected a run." });
      continue;
    }
    const content = run["content"];
    if (
      !Array.isArray(content) ||
      !content.every(
        (item) =>
          isRecord(item) && item["type"] === "text" && item["text"] === "",
      )
    ) {
      issues.push({
        path: `${path}.content`,
        message: "Expected only empty text.",
      });
    }
    const formatting = run["formatting"];
    if (formatting !== undefined) {
      if (!isRecord(formatting)) {
        issues.push({
          path: `${path}.formatting`,
          message: "Expected formatting object.",
        });
      } else {
        validateTextFormatting(formatting, `${path}.formatting`, issues);
      }
    }
    optionalPropertyChanges(
      run,
      "propertyChanges",
      `${path}.propertyChanges`,
      issues,
      ["runPropertyChange"],
    );
    optionalPreservedAttributes(
      run,
      "preservedAttributes",
      `${path}.preservedAttributes`,
      issues,
    );
  }
};

export const isValidEmptyFieldResultRuns = (
  value: unknown,
): value is NonNullable<FieldAttrs["_docxEmptyResultRuns"]> => {
  const issues: ProseMirrorAttrIssue[] = [];
  validateEmptyFieldResultRuns(value, issues);
  return issues.length === 0;
};

const isFieldCodeContent = (value: unknown): boolean => {
  if (!isRecord(value)) return false;
  switch (value["type"]) {
    case "text":
    case "instrText":
      return typeof value["text"] === "string";
    case "fieldChar":
      return (
        value["charType"] === "begin" ||
        value["charType"] === "separate" ||
        value["charType"] === "end"
      );
    case "preservedXml":
      return (
        typeof value["xml"] === "string" &&
        isSafePreservedChildXml(value["xml"]) &&
        typeof value["text"] === "string"
      );
    case "symbol":
      return (
        typeof value["font"] === "string" && typeof value["char"] === "string"
      );
    case "footnoteRef":
    case "endnoteRef":
      return typeof value["id"] === "number";
    case "noteMarker":
      return value["kind"] === "footnote" || value["kind"] === "endnote";
    case "drawing":
      return isRecord(value["image"]);
    case "shape":
      return isRecord(value["shape"]);
    case "tab":
    case "break":
    case "softHyphen":
    case "noBreakHyphen":
    case "renderedPageBreak":
      return true;
    default:
      return false;
  }
};

export const isValidFieldCode = (
  value: unknown,
): value is NonNullable<FieldAttrs["_docxFieldCode"]> => {
  if (!isRecord(value) || typeof value["instruction"] !== "string")
    return false;
  const runs = value["runs"];
  if (!Array.isArray(runs) || runs.length === 0) return false;
  const issues: ProseMirrorAttrIssue[] = [];
  for (const [index, run] of runs.entries()) {
    if (
      !isRecord(run) ||
      run["type"] !== "run" ||
      !Array.isArray(run["content"])
    ) {
      return false;
    }
    if (!run["content"].every(isFieldCodeContent)) return false;
    const path = `field.attrs._docxFieldCode.runs[${index}]`;
    if (run["formatting"] !== undefined) {
      if (!isRecord(run["formatting"])) return false;
      validateTextFormatting(run["formatting"], `${path}.formatting`, issues);
    }
    optionalPropertyChanges(
      run,
      "propertyChanges",
      `${path}.propertyChanges`,
      issues,
      ["runPropertyChange"],
    );
    optionalPreservedAttributes(
      run,
      "preservedAttributes",
      `${path}.preservedAttributes`,
      issues,
    );
  }
  return issues.length === 0;
};

export const readFieldAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<FieldAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeTypeOneOf(node, ["field", "structuredField"], issues);

  requiredOneOf(
    attrs,
    "fieldType",
    "field.attrs.fieldType",
    issues,
    FIELD_TYPE_VALUES,
  );
  requiredString(attrs, "instruction", "field.attrs.instruction", issues);
  requiredString(attrs, "displayText", "field.attrs.displayText", issues);
  optionalString(
    attrs,
    "_numberedRefBaseline",
    "field.attrs._numberedRefBaseline",
    issues,
  );
  requiredOneOf(
    attrs,
    "fieldKind",
    "field.attrs.fieldKind",
    issues,
    FIELD_KINDS,
  );
  optionalBoolean(attrs, "fldLock", "field.attrs.fldLock", issues);
  optionalBoolean(attrs, "dirty", "field.attrs.dirty", issues);
  optionalBoolean(
    attrs,
    "fieldResultIsFallback",
    "field.attrs.fieldResultIsFallback",
    issues,
  );
  optionalString(
    attrs,
    "formFieldDataXml",
    "field.attrs.formFieldDataXml",
    issues,
  );
  optionalString(
    attrs,
    "numberingChangeXml",
    "field.attrs.numberingChangeXml",
    issues,
  );
  if (attrs["fieldKind"] === "simple") {
    if (
      attrs["numberingChangeXml"] !== undefined &&
      attrs["numberingChangeXml"] !== null
    ) {
      issues.push({
        path: "field.attrs.numberingChangeXml",
        message: "Simple fields have no end character to carry numbering.",
      });
    }
    if (
      attrs["fieldResultIsFallback"] !== undefined &&
      attrs["fieldResultIsFallback"] !== null
    ) {
      issues.push({
        path: "field.attrs.fieldResultIsFallback",
        message:
          "Simple fields cannot have a synthesized complex-field result.",
      });
    }
    if (
      attrs["formFieldDataXml"] !== undefined &&
      attrs["formFieldDataXml"] !== null
    ) {
      issues.push({
        path: "field.attrs.formFieldDataXml",
        message: "Simple fields cannot carry complex-field form data.",
      });
    }
  }
  const emptyResultRuns = attrs["_docxEmptyResultRuns"];
  if (emptyResultRuns !== undefined && emptyResultRuns !== null) {
    validateEmptyFieldResultRuns(emptyResultRuns, issues);
  }
  const fieldCode = attrs["_docxFieldCode"];
  if (
    fieldCode !== undefined &&
    fieldCode !== null &&
    !isValidFieldCode(fieldCode)
  ) {
    issues.push({
      path: "field.attrs._docxFieldCode",
      message: "Expected source field code runs.",
    });
  }
  if (attrs["fieldKind"] === "simple") {
    if (fieldCode !== undefined && fieldCode !== null) {
      issues.push({
        path: "field.attrs._docxFieldCode",
        message: "Simple fields cannot carry complex-field code runs.",
      });
    }
    if (
      attrs["fieldResultIsFallback"] !== undefined &&
      attrs["fieldResultIsFallback"] !== null
    ) {
      issues.push({
        path: "field.attrs.fieldResultIsFallback",
        message:
          "Simple fields cannot have a synthesized complex-field result.",
      });
    }
  }

  return attrsResult(attrs, issues);
};

export const expectFieldAttrs = (node: PMNode): FieldAttrs =>
  expectCachedNodeAttrs(node, fieldAttrsCache, readFieldAttrs, "field attrs");

export const readMathAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<MathAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "math", issues);

  optionalOneOf(attrs, "display", "math.attrs.display", issues, MATH_DISPLAYS);
  requiredString(attrs, "ommlXml", "math.attrs.ommlXml", issues);
  optionalString(attrs, "plainText", "math.attrs.plainText", issues);

  return attrsResult(attrs, issues);
};

export const expectMathAttrs = (node: PMNode): MathAttrs =>
  expectCachedNodeAttrs(node, mathAttrsCache, readMathAttrs, "math attrs");

export const readSdtAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<SdtAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "sdt", issues);
  validateSdtAttrsRecord(attrs, "sdt.attrs", issues);

  return attrsResult(attrs, issues);
};

export const expectSdtAttrs = (node: PMNode): SdtAttrs =>
  expectCachedNodeAttrs(node, sdtAttrsCache, readSdtAttrs, "sdt attrs");

const blockSdtAttrsCache = new WeakMap<PMNode, BlockSdtAttrs>();

const blockCustomXmlAttrsCache = new WeakMap<PMNode, BlockCustomXmlAttrs>();

export const readBlockCustomXmlAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<BlockCustomXmlAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "blockCustomXml", issues);
  requiredString(
    attrs,
    "openingXml",
    "blockCustomXml.attrs.openingXml",
    issues,
  );
  requiredString(
    attrs,
    "closingXml",
    "blockCustomXml.attrs.closingXml",
    issues,
  );
  optionalBoolean(
    attrs,
    "_originallyEmpty",
    "blockCustomXml.attrs._originallyEmpty",
    issues,
  );
  for (const key of ["insertion", "deletion"] as const) {
    const record = attrs[key];
    if (record === undefined || record === null) continue;
    if (!isRecord(record) || !isRecord(record["info"])) {
      issues.push({
        path: `blockCustomXml.attrs.${key}`,
        message: "Expected { info } or null.",
      });
      continue;
    }
    requiredNumber(
      record["info"],
      "id",
      `blockCustomXml.attrs.${key}.info.id`,
      issues,
    );
    requiredString(
      record["info"],
      "author",
      `blockCustomXml.attrs.${key}.info.author`,
      issues,
    );
  }
  return attrsResult(attrs, issues);
};

export const expectBlockCustomXmlAttrs = (node: PMNode): BlockCustomXmlAttrs =>
  expectCachedNodeAttrs(
    node,
    blockCustomXmlAttrsCache,
    readBlockCustomXmlAttrs,
    "blockCustomXml attrs",
  );

export const readBlockSdtAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<BlockSdtAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "blockSdt", issues);

  requiredOneOf(
    attrs,
    "sdtType",
    "blockSdt.attrs.sdtType",
    issues,
    SDT_TYPE_VALUES,
  );
  optionalString(attrs, "alias", "blockSdt.attrs.alias", issues);
  optionalString(attrs, "tag", "blockSdt.attrs.tag", issues);
  optionalNumber(attrs, "id", "blockSdt.attrs.id", issues);
  optionalOneOf(attrs, "lock", "blockSdt.attrs.lock", issues, SDT_LOCK_VALUES);
  optionalString(attrs, "placeholder", "blockSdt.attrs.placeholder", issues);
  optionalBoolean(
    attrs,
    "showingPlaceholder",
    "blockSdt.attrs.showingPlaceholder",
    issues,
  );
  optionalString(attrs, "dateFormat", "blockSdt.attrs.dateFormat", issues);
  optionalString(attrs, "dateValueISO", "blockSdt.attrs.dateValueISO", issues);
  optionalSdtListItems(attrs, "listItems", "blockSdt.attrs.listItems", issues);
  optionalString(
    attrs,
    "dropdownLastValue",
    "blockSdt.attrs.dropdownLastValue",
    issues,
  );
  optionalBoolean(attrs, "checked", "blockSdt.attrs.checked", issues);
  optionalBoolean(
    attrs,
    "_originallyEmpty",
    "blockSdt.attrs._originallyEmpty",
    issues,
  );
  optionalPreservedMarkup(
    attrs,
    "_preserved",
    "blockSdt.attrs._preserved",
    issues,
  );
  optionalString(
    attrs,
    "rawEndPropertiesXml",
    "blockSdt.attrs.rawEndPropertiesXml",
    issues,
  );
  optionalSdtEndProperties(attrs, "blockSdt.attrs.endProperties", issues);
  optionalString(
    attrs,
    "rawSdtChildrenBeforeContent",
    "blockSdt.attrs.rawSdtChildrenBeforeContent",
    issues,
  );
  optionalString(
    attrs,
    "rawSdtChildrenAfterContent",
    "blockSdt.attrs.rawSdtChildrenAfterContent",
    issues,
  );

  return attrsResult(attrs, issues);
};

export const expectBlockSdtAttrs = (node: PMNode): BlockSdtAttrs =>
  expectCachedNodeAttrs(
    node,
    blockSdtAttrsCache,
    readBlockSdtAttrs,
    "blockSdt attrs",
  );

export const readShapeAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<ShapeAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "shape", issues);

  optionalString(attrs, "shapeType", "shape.attrs.shapeType", issues);
  optionalString(
    attrs,
    "geometryAdjustments",
    "shape.attrs.geometryAdjustments",
    issues,
  );
  optionalString(attrs, "shapeId", "shape.attrs.shapeId", issues);
  optionalString(attrs, "shapeName", "shape.attrs.shapeName", issues);
  optionalString(attrs, "alt", "shape.attrs.alt", issues);
  optionalString(attrs, "title", "shape.attrs.title", issues);
  optionalNumber(attrs, "width", "shape.attrs.width", issues);
  optionalNumber(attrs, "height", "shape.attrs.height", issues);
  optionalAuthoredEmu(
    attrs,
    "_docxAuthoredEmu",
    "shape.attrs._docxAuthoredEmu",
    issues,
    SHAPE_AUTHORED_EMU_ATTRS,
  );
  optionalString(attrs, "fillColor", "shape.attrs.fillColor", issues);
  optionalColorValue(
    attrs,
    "fillColorValue",
    "shape.attrs.fillColorValue",
    issues,
  );
  optionalOneOf(
    attrs,
    "fillType",
    "shape.attrs.fillType",
    issues,
    SHAPE_FILL_TYPES,
  );
  optionalOneOf(
    attrs,
    "gradientType",
    "shape.attrs.gradientType",
    issues,
    SHAPE_GRADIENT_TYPES,
  );
  optionalNumber(attrs, "gradientAngle", "shape.attrs.gradientAngle", issues);
  optionalGradientStops(
    attrs,
    "gradientStops",
    "shape.attrs.gradientStops",
    issues,
  );
  optionalNumber(attrs, "outlineWidth", "shape.attrs.outlineWidth", issues);
  optionalString(attrs, "outlineColor", "shape.attrs.outlineColor", issues);
  optionalColorValue(
    attrs,
    "outlineColorValue",
    "shape.attrs.outlineColorValue",
    issues,
  );
  optionalOneOf(
    attrs,
    "outlineStyle",
    "shape.attrs.outlineStyle",
    issues,
    OUTLINE_STYLE_ATTR_VALUES,
  );
  optionalOneOf(
    attrs,
    "outlineCap",
    "shape.attrs.outlineCap",
    issues,
    SHAPE_OUTLINE_CAPS,
  );
  optionalOneOf(
    attrs,
    "outlineJoin",
    "shape.attrs.outlineJoin",
    issues,
    SHAPE_OUTLINE_JOINS,
  );
  optionalShapeLineEnd(
    attrs,
    "outlineHeadEnd",
    "shape.attrs.outlineHeadEnd",
    issues,
  );
  optionalShapeLineEnd(
    attrs,
    "outlineTailEnd",
    "shape.attrs.outlineTailEnd",
    issues,
  );
  optionalString(attrs, "transform", "shape.attrs.transform", issues);
  optionalNumber(attrs, "docxRotation", "shape.attrs.docxRotation", issues);
  optionalBoolean(attrs, "docxFlipH", "shape.attrs.docxFlipH", issues);
  optionalBoolean(attrs, "docxFlipV", "shape.attrs.docxFlipV", issues);
  optionalOneOf(
    attrs,
    "displayMode",
    "shape.attrs.displayMode",
    issues,
    IMAGE_DISPLAY_MODES,
  );
  optionalOneOf(
    attrs,
    "cssFloat",
    "shape.attrs.cssFloat",
    issues,
    IMAGE_CSS_FLOATS,
  );
  optionalOneOf(
    attrs,
    "wrapType",
    "shape.attrs.wrapType",
    issues,
    IMAGE_WRAP_TYPE_VALUES,
  );
  optionalOneOf(
    attrs,
    "wrapText",
    "shape.attrs.wrapText",
    issues,
    IMAGE_WRAP_TEXT_VALUES,
  );
  optionalNumber(attrs, "distTop", "shape.attrs.distTop", issues);
  optionalNumber(attrs, "distBottom", "shape.attrs.distBottom", issues);
  optionalNumber(attrs, "distLeft", "shape.attrs.distLeft", issues);
  optionalNumber(attrs, "distRight", "shape.attrs.distRight", issues);
  optionalImagePosition(attrs, "position", "shape.attrs.position", issues);
  optionalDrawingAnchor(attrs, "anchor", "shape.attrs.anchor", issues);
  optionalWrapDistanceSlots(
    attrs,
    "wrapDistanceSlots",
    "shape.attrs.wrapDistanceSlots",
    issues,
  );
  optionalEffectExtentSlots(
    attrs,
    "wrapEffectExtentSlots",
    "shape.attrs.wrapEffectExtentSlots",
    issues,
  );
  optionalWrapPolygon(attrs, "wrapPolygon", "shape.attrs.wrapPolygon", issues);
  optionalString(attrs, "shadowColor", "shape.attrs.shadowColor", issues);
  optionalNumber(attrs, "shadowBlur", "shape.attrs.shadowBlur", issues);
  optionalNumber(attrs, "shadowOffsetX", "shape.attrs.shadowOffsetX", issues);
  optionalNumber(attrs, "shadowOffsetY", "shape.attrs.shadowOffsetY", issues);
  optionalString(attrs, "glowColor", "shape.attrs.glowColor", issues);
  optionalNumber(attrs, "glowRadius", "shape.attrs.glowRadius", issues);
  optionalAlternateContent(attrs, "shape.attrs._docxAlternateContent", issues);

  return attrsResult(attrs, issues);
};

export const expectShapeAttrs = (node: PMNode): ShapeAttrs =>
  expectCachedNodeAttrs(node, shapeAttrsCache, readShapeAttrs, "shape attrs");

export const readTextBoxAttrs = (
  node: PMNode,
): ReadProseMirrorAttrsResult<TextBoxAttrs> => {
  const attrs = attrsRecord(node.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectNodeType(node, "textBox", issues);

  optionalNumber(attrs, "width", "textBox.attrs.width", issues);
  optionalNumber(attrs, "height", "textBox.attrs.height", issues);
  optionalOneOf(
    attrs,
    "autoFit",
    "textBox.attrs.autoFit",
    issues,
    TEXT_BOX_AUTO_FIT_VALUES,
  );
  optionalWordArt(attrs, "wordArt", "textBox.attrs.wordArt", issues);
  optionalOneOf(
    attrs,
    "textWrap",
    "textBox.attrs.textWrap",
    issues,
    TEXT_BOX_TEXT_WRAP_VALUES,
  );
  optionalString(attrs, "textBoxId", "textBox.attrs.textBoxId", issues);
  optionalString(attrs, "textBoxName", "textBox.attrs.textBoxName", issues);
  optionalString(attrs, "alt", "textBox.attrs.alt", issues);
  optionalString(attrs, "title", "textBox.attrs.title", issues);
  optionalString(attrs, "fillColor", "textBox.attrs.fillColor", issues);
  optionalGradientFill(
    attrs,
    "gradientFill",
    "textBox.attrs.gradientFill",
    issues,
  );
  optionalNumber(attrs, "outlineWidth", "textBox.attrs.outlineWidth", issues);
  optionalAuthoredEmu(
    attrs,
    "_docxAuthoredEmu",
    "textBox.attrs._docxAuthoredEmu",
    issues,
    TEXT_BOX_AUTHORED_EMU_ATTRS,
  );
  optionalString(attrs, "outlineColor", "textBox.attrs.outlineColor", issues);
  optionalOneOf(
    attrs,
    "shapeType",
    "textBox.attrs.shapeType",
    issues,
    PRESET_GEOMETRY_VALUES,
  );
  optionalString(
    attrs,
    "geometryAdjustments",
    "textBox.attrs.geometryAdjustments",
    issues,
  );
  optionalOneOf(
    attrs,
    "outlineStyle",
    "textBox.attrs.outlineStyle",
    issues,
    OUTLINE_STYLE_ATTR_VALUES,
  );
  optionalTextBoxTransform(
    attrs,
    "transform",
    "textBox.attrs.transform",
    issues,
  );
  optionalNumber(attrs, "docxRotation", "textBox.attrs.docxRotation", issues);
  optionalBoolean(attrs, "docxFlipH", "textBox.attrs.docxFlipH", issues);
  optionalBoolean(attrs, "docxFlipV", "textBox.attrs.docxFlipV", issues);
  optionalNumber(attrs, "marginTop", "textBox.attrs.marginTop", issues);
  optionalNumber(attrs, "marginBottom", "textBox.attrs.marginBottom", issues);
  optionalNumber(attrs, "marginLeft", "textBox.attrs.marginLeft", issues);
  optionalNumber(attrs, "marginRight", "textBox.attrs.marginRight", issues);
  optionalString(attrs, "verticalAlign", "textBox.attrs.verticalAlign", issues);
  optionalOneOf(
    attrs,
    "displayMode",
    "textBox.attrs.displayMode",
    issues,
    IMAGE_DISPLAY_MODES,
  );
  optionalOneOf(
    attrs,
    "cssFloat",
    "textBox.attrs.cssFloat",
    issues,
    IMAGE_CSS_FLOATS,
  );
  optionalOneOf(
    attrs,
    "wrapType",
    "textBox.attrs.wrapType",
    issues,
    IMAGE_WRAP_TYPE_VALUES,
  );
  optionalOneOf(
    attrs,
    "wrapText",
    "textBox.attrs.wrapText",
    issues,
    IMAGE_WRAP_TEXT_VALUES,
  );
  optionalNumber(attrs, "distTop", "textBox.attrs.distTop", issues);
  optionalNumber(attrs, "distBottom", "textBox.attrs.distBottom", issues);
  optionalNumber(attrs, "distLeft", "textBox.attrs.distLeft", issues);
  optionalNumber(attrs, "distRight", "textBox.attrs.distRight", issues);
  optionalImagePosition(attrs, "position", "textBox.attrs.position", issues);
  optionalDrawingAnchor(attrs, "anchor", "textBox.attrs.anchor", issues);
  optionalWrapDistanceSlots(
    attrs,
    "wrapDistanceSlots",
    "textBox.attrs.wrapDistanceSlots",
    issues,
  );
  optionalEffectExtentSlots(
    attrs,
    "wrapEffectExtentSlots",
    "textBox.attrs.wrapEffectExtentSlots",
    issues,
  );
  optionalWrapPolygon(
    attrs,
    "wrapPolygon",
    "textBox.attrs.wrapPolygon",
    issues,
  );
  optionalOneOf(
    attrs,
    "_docxPlacement",
    "textBox.attrs._docxPlacement",
    issues,
    TEXT_BOX_DOCX_PLACEMENTS,
  );
  optionalAlternateContent(
    attrs,
    "textBox.attrs._docxAlternateContent",
    issues,
  );
  optionalString(attrs, "_docxGroupId", "textBox.attrs._docxGroupId", issues);
  optionalString(attrs, "_docxAnchorId", "textBox.attrs._docxAnchorId", issues);
  optionalDrawingGroupChild(
    attrs,
    "_docxGroupChild",
    "textBox.attrs._docxGroupChild",
    issues,
  );
  requiredTextBoxBodyContentState(attrs, issues);
  optionalTextBoxTrackedChange(attrs, issues);
  optionalTextBoxInlineSdts(attrs, issues);
  optionalPreservedAttributes(
    attrs,
    "_preservedAttributes",
    "textBox.attrs._preservedAttributes",
    issues,
  );
  optionalRecord(
    attrs,
    "_docxHostParagraph",
    "textBox.attrs._docxHostParagraph",
    issues,
  );

  return attrsResult(attrs, issues);
};

export const expectTextBoxAttrs = (node: PMNode): TextBoxAttrs =>
  expectCachedNodeAttrs(
    node,
    textBoxAttrsCache,
    readTextBoxAttrs,
    "text box attrs",
  );

export const readUnderlineMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<UnderlineAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "underline", issues);

  optionalOneOf(
    attrs,
    "style",
    "underline.attrs.style",
    issues,
    UNDERLINE_STYLE_VALUES,
  );
  optionalTextColor(attrs, "color", "underline.attrs.color", issues);

  return attrsResult(attrs, issues);
};

export const expectUnderlineMarkAttrs = (mark: Mark): UnderlineAttrs =>
  expectCachedMarkAttrs(
    mark,
    underlineAttrsCache,
    readUnderlineMarkAttrs,
    "underline attrs",
  );

export const readStrikeMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<StrikeAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "strike", issues);

  optionalBoolean(attrs, "double", "strike.attrs.double", issues);

  return attrsResult(attrs, issues);
};

export const expectStrikeMarkAttrs = (mark: Mark): StrikeAttrs =>
  expectCachedMarkAttrs(
    mark,
    strikeAttrsCache,
    readStrikeMarkAttrs,
    "strike attrs",
  );

export const readTextColorMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<TextColorAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "textColor", issues);

  optionalTextColorFields(attrs, "textColor.attrs", issues);

  return attrsResult(attrs, issues);
};

export const expectTextColorMarkAttrs = (mark: Mark): TextColorAttrs =>
  expectCachedMarkAttrs(
    mark,
    textColorAttrsCache,
    readTextColorMarkAttrs,
    "text color attrs",
  );

export const readHighlightMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<HighlightAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "highlight", issues);

  requiredOneOf(
    attrs,
    "color",
    "highlight.attrs.color",
    issues,
    HIGHLIGHT_COLOR_VALUES,
  );

  return attrsResult(attrs, issues);
};

export const expectHighlightMarkAttrs = (mark: Mark): HighlightAttrs =>
  expectCachedMarkAttrs(
    mark,
    highlightAttrsCache,
    readHighlightMarkAttrs,
    "highlight attrs",
  );

export const readRunShadingMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<RunShadingAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "runShading", issues);

  // Fill color (flattened ColorValue, same shape as textColor).
  optionalTextColorFields(attrs, "runShading.attrs", issues);
  optionalOneOf(
    attrs,
    "pattern",
    "runShading.attrs.pattern",
    issues,
    SHADING_PATTERN_VALUES,
  );
  optionalString(
    attrs,
    "patternColor",
    "runShading.attrs.patternColor",
    issues,
  );

  return attrsResult(attrs, issues);
};

export const expectRunShadingMarkAttrs = (mark: Mark): RunShadingAttrs =>
  expectCachedMarkAttrs(
    mark,
    runShadingAttrsCache,
    readRunShadingMarkAttrs,
    "run shading attrs",
  );

export const readCharacterStyleMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<CharacterStyleAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "characterStyle", issues);

  requiredString(attrs, "styleId", "characterStyle.attrs.styleId", issues);

  return attrsResult(attrs, issues);
};

export const expectCharacterStyleMarkAttrs = (
  mark: Mark,
): CharacterStyleAttrs =>
  expectCachedMarkAttrs(
    mark,
    characterStyleAttrsCache,
    readCharacterStyleMarkAttrs,
    "character style attrs",
  );

export const readFontSizeMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<FontSizeAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "fontSize", issues);

  requiredNumber(attrs, "size", "fontSize.attrs.size", issues);

  return attrsResult(attrs, issues);
};

export const expectFontSizeMarkAttrs = (mark: Mark): FontSizeAttrs =>
  expectCachedMarkAttrs(
    mark,
    fontSizeAttrsCache,
    readFontSizeMarkAttrs,
    "font size attrs",
  );

export const readFontFamilyMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<FontFamilyAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "fontFamily", issues);

  optionalString(attrs, "ascii", "fontFamily.attrs.ascii", issues);
  optionalString(attrs, "hAnsi", "fontFamily.attrs.hAnsi", issues);
  optionalString(attrs, "eastAsia", "fontFamily.attrs.eastAsia", issues);
  optionalString(attrs, "cs", "fontFamily.attrs.cs", issues);
  optionalString(attrs, "hint", "fontFamily.attrs.hint", issues);
  optionalOneOf(
    attrs,
    "asciiTheme",
    "fontFamily.attrs.asciiTheme",
    issues,
    FONT_THEME_VALUES,
  );
  optionalOneOf(
    attrs,
    "hAnsiTheme",
    "fontFamily.attrs.hAnsiTheme",
    issues,
    FONT_THEME_VALUES,
  );
  optionalOneOf(
    attrs,
    "eastAsiaTheme",
    "fontFamily.attrs.eastAsiaTheme",
    issues,
    FONT_THEME_VALUES,
  );
  optionalOneOf(
    attrs,
    "csTheme",
    "fontFamily.attrs.csTheme",
    issues,
    FONT_THEME_VALUES,
  );

  return attrsResult(attrs, issues);
};

export const expectFontFamilyMarkAttrs = (mark: Mark): FontFamilyAttrs =>
  expectCachedMarkAttrs(
    mark,
    fontFamilyAttrsCache,
    readFontFamilyMarkAttrs,
    "font family attrs",
  );

export const readLanguageMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<LanguageAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "language", issues);

  optionalString(attrs, "val", "language.attrs.val", issues);
  optionalString(attrs, "eastAsia", "language.attrs.eastAsia", issues);
  optionalString(attrs, "bidi", "language.attrs.bidi", issues);

  return attrsResult(attrs, issues);
};

export const expectLanguageMarkAttrs = (mark: Mark): LanguageAttrs =>
  expectCachedMarkAttrs(
    mark,
    languageAttrsCache,
    readLanguageMarkAttrs,
    "language attrs",
  );

export const readCharacterSpacingMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<CharacterSpacingAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "characterSpacing", issues);

  optionalNumber(attrs, "spacing", "characterSpacing.attrs.spacing", issues);
  optionalNumber(attrs, "position", "characterSpacing.attrs.position", issues);
  optionalNumber(attrs, "scale", "characterSpacing.attrs.scale", issues);
  optionalNumber(attrs, "kerning", "characterSpacing.attrs.kerning", issues);

  const result = attrsResult<CharacterSpacingAttrs>(attrs, issues);
  if (!result.ok) {
    return result;
  }
  const { scale, ...rest } = result.value;
  const horizontalScale = normalizeHorizontalScalePercent(scale);
  result.value = {
    ...rest,
    ...(horizontalScale !== undefined ? { scale: horizontalScale } : {}),
  };
  return result;
};

export const expectCharacterSpacingMarkAttrs = (
  mark: Mark,
): CharacterSpacingAttrs =>
  expectCachedMarkAttrs(
    mark,
    characterSpacingAttrsCache,
    readCharacterSpacingMarkAttrs,
    "character spacing attrs",
  );

export const readEmphasisMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<EmphasisMarkAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "emphasisMark", issues);

  optionalOneOf(
    attrs,
    "type",
    "emphasisMark.attrs.type",
    issues,
    EMPHASIS_MARK_TYPES,
  );

  return attrsResult(attrs, issues);
};

export const expectEmphasisMarkAttrs = (mark: Mark): EmphasisMarkAttrs =>
  expectCachedMarkAttrs(
    mark,
    emphasisMarkAttrsCache,
    readEmphasisMarkAttrs,
    "emphasis mark attrs",
  );

export const readTextEffectMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<TextEffectAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "textEffect", issues);

  requiredOneOf(
    attrs,
    "effect",
    "textEffect.attrs.effect",
    issues,
    TEXT_EFFECT_NON_NONE_VALUES,
  );

  return attrsResult(attrs, issues);
};

export const expectTextEffectMarkAttrs = (mark: Mark): TextEffectAttrs =>
  expectCachedMarkAttrs(
    mark,
    textEffectAttrsCache,
    readTextEffectMarkAttrs,
    "text effect attrs",
  );

export const readFootnoteRefMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<FootnoteRefAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "footnoteRef", issues);

  requiredStringOrNumber(attrs, "id", "footnoteRef.attrs.id", issues);
  if (!isNoteReferenceOccurrenceId(attrs["occurrenceId"]))
    issues.push({
      path: "footnoteRef.attrs.occurrenceId",
      message: "Expected a nonblank occurrence identity.",
    });
  optionalOneOf(
    attrs,
    "noteType",
    "footnoteRef.attrs.noteType",
    issues,
    NOTE_TYPES,
  );
  optionalOneOf(
    attrs,
    "vertAlign",
    "footnoteRef.attrs.vertAlign",
    issues,
    NOTE_REF_VERT_ALIGNS,
  );
  optionalBoolean(
    attrs,
    "customMarkFollows",
    "footnoteRef.attrs.customMarkFollows",
    issues,
  );

  return attrsResult(attrs, issues);
};

export const expectFootnoteRefMarkAttrs = (mark: Mark): FootnoteRefAttrs =>
  expectCachedMarkAttrs(
    mark,
    footnoteRefAttrsCache,
    readFootnoteRefMarkAttrs,
    "footnote reference attrs",
  );

export const readCommentMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<CommentAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "comment", issues);

  requiredNumber(attrs, "commentId", "comment.attrs.commentId", issues);
  optionalBoolean(attrs, "point", "comment.attrs.point", issues);
  optionalString(attrs, "suggestionId", "comment.attrs.suggestionId", issues);

  return attrsResult(attrs, issues);
};

export const expectCommentMarkAttrs = (mark: Mark): CommentAttrs =>
  expectCachedMarkAttrs(
    mark,
    commentAttrsCache,
    readCommentMarkAttrs,
    "comment attrs",
  );

export const isTrackedRevisionAncestorArray = (
  value: unknown,
): value is readonly TrackedRevisionAncestor[] =>
  Array.isArray(value) &&
  value.length > 0 &&
  value.every(
    (ancestor: unknown) =>
      isRecord(ancestor) &&
      TRACKED_REVISION_ANCESTOR_TYPES.some(
        (type) => type === ancestor["type"],
      ) &&
      typeof ancestor["revisionId"] === "number" &&
      Number.isSafeInteger(ancestor["revisionId"]) &&
      ancestor["revisionId"] >= 0 &&
      typeof ancestor["author"] === "string" &&
      (ancestor["date"] === undefined ||
        typeof ancestor["date"] === "string") &&
      (ancestor["utcDate"] === undefined ||
        typeof ancestor["utcDate"] === "string") &&
      (ancestor["initials"] === undefined ||
        typeof ancestor["initials"] === "string") &&
      typeof ancestor["outerWrapperCount"] === "number" &&
      Number.isSafeInteger(ancestor["outerWrapperCount"]) &&
      ancestor["outerWrapperCount"] >= 0 &&
      (ancestor["resolutionJoins"] === undefined ||
        isResolutionJoins(ancestor["resolutionJoins"])) &&
      (ancestor["suggestionId"] === undefined ||
        (typeof ancestor["suggestionId"] === "string" &&
          ancestor["suggestionId"].length > 0)),
  );

export const readTrackedChangeMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<TrackedChangeMarkAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkTypeOneOf(mark, ["insertion", "deletion"], issues);

  requiredNumber(
    attrs,
    "revisionId",
    `${mark.type.name}.attrs.revisionId`,
    issues,
  );
  requiredString(attrs, "author", `${mark.type.name}.attrs.author`, issues);
  optionalString(attrs, "date", `${mark.type.name}.attrs.date`, issues);
  optionalString(attrs, "utcDate", `${mark.type.name}.attrs.utcDate`, issues);
  optionalString(attrs, "initials", `${mark.type.name}.attrs.initials`, issues);
  const outerWrapperCount = attrs["_docxOuterWrapperCount"];
  if (
    outerWrapperCount !== undefined &&
    outerWrapperCount !== null &&
    (typeof outerWrapperCount !== "number" ||
      !Number.isSafeInteger(outerWrapperCount) ||
      outerWrapperCount < 0)
  ) {
    issues.push({
      path: `${mark.type.name}.attrs._docxOuterWrapperCount`,
      message: "Expected a non-negative safe integer.",
    });
  }
  const ancestors = attrs["_docxRevisionAncestors"];
  const resolutionJoins = attrs["_docxResolutionJoins"];
  const commentRangeBoundaries = attrs["_docxCommentRangeBoundaries"];
  if (
    commentRangeBoundaries !== undefined &&
    commentRangeBoundaries !== null &&
    (!Array.isArray(commentRangeBoundaries) ||
      commentRangeBoundaries.some(
        (boundary) =>
          typeof boundary !== "object" ||
          boundary === null ||
          (boundary["type"] !== "start" && boundary["type"] !== "end") ||
          (boundary["owner"] !== "revision" &&
            boundary["owner"] !== "parent") ||
          typeof boundary["commentId"] !== "number" ||
          !Number.isSafeInteger(boundary["commentId"]) ||
          boundary["commentId"] < 0,
      ))
  ) {
    issues.push({
      path: `${mark.type.name}.attrs._docxCommentRangeBoundaries`,
      message: "Expected valid tracked comment boundary ownership.",
    });
  }
  if (
    resolutionJoins !== undefined &&
    resolutionJoins !== null &&
    !isResolutionJoins(resolutionJoins)
  ) {
    issues.push({
      path: `${mark.type.name}.attrs._docxResolutionJoins`,
      message: "Expected valid tracked-resolution provenance.",
    });
  }
  if (
    ancestors !== undefined &&
    ancestors !== null &&
    !isTrackedRevisionAncestorArray(ancestors)
  ) {
    issues.push({
      path: `${mark.type.name}.attrs._docxRevisionAncestors`,
      message: "Expected a non-empty array of valid revision ancestors.",
    });
  }
  optionalOneOf(
    attrs,
    "moveKind",
    `${mark.type.name}.attrs.moveKind`,
    issues,
    TRACKED_CHANGE_MOVE_KINDS,
  );
  optionalOneOf(
    attrs,
    "provenance",
    `${mark.type.name}.attrs.provenance`,
    issues,
    TRACKED_CHANGE_PROVENANCE_VALUES,
  );
  optionalString(
    attrs,
    "suggestionId",
    `${mark.type.name}.attrs.suggestionId`,
    issues,
  );
  optionalBoolean(
    attrs,
    "_historicalFormatting",
    `${mark.type.name}.attrs._historicalFormatting`,
    issues,
  );

  return attrsResult(attrs, issues);
};

export const expectTrackedChangeMarkAttrs = (
  mark: Mark,
): TrackedChangeMarkAttrs =>
  expectCachedMarkAttrs(
    mark,
    trackedChangeAttrsCache,
    readTrackedChangeMarkAttrs,
    "tracked change attrs",
  );

export const readRunPropertyChangeMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<RunPropertyChangeMarkAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "runPropertyChange", issues);
  optionalPropertyChanges(
    attrs,
    "changes",
    "runPropertyChange.attrs.changes",
    issues,
    ["runPropertyChange"],
  );
  optionalOneOf(
    attrs,
    "provenance",
    "runPropertyChange.attrs.provenance",
    issues,
    TRACKED_CHANGE_PROVENANCE_VALUES,
  );
  optionalString(
    attrs,
    "suggestionId",
    "runPropertyChange.attrs.suggestionId",
    issues,
  );

  return attrsResult(attrs, issues);
};

export const expectRunPropertyChangeMarkAttrs = (
  mark: Mark,
): RunPropertyChangeMarkAttrs =>
  expectCachedMarkAttrs(
    mark,
    runPropertyChangeAttrsCache,
    readRunPropertyChangeMarkAttrs,
    "run property change attrs",
  );

/**
 * The identity mark's payload, field by field.
 *
 * Every field is read strictly because the mark reaches this build from three
 * places it does not control: a paste, a collaboration snapshot written by
 * another build, and a host that edited the document through the public API.
 * A remainder entry that is not a resolved name and a string value would be
 * written straight back into a `w:r` start tag.
 */
export const readRunIdentityMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<RunIdentityMarkAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "runIdentity", issues);
  const id = attrs["id"];
  if (typeof id !== "number" || !Number.isSafeInteger(id) || id < 0) {
    issues.push({
      path: "runIdentity.attrs.id",
      message: "Expected a non-negative safe integer.",
    });
  }
  optionalPreservedAttributes(
    attrs,
    "preservedAttributes",
    "runIdentity.attrs.preservedAttributes",
    issues,
  );
  optionalPreservedMarkup(
    attrs,
    "preserved",
    "runIdentity.attrs.preserved",
    issues,
  );
  return attrsResult(attrs, issues);
};

export const expectRunIdentityMarkAttrs = (mark: Mark): RunIdentityMarkAttrs =>
  expectCachedMarkAttrs(
    mark,
    runIdentityAttrsCache,
    readRunIdentityMarkAttrs,
    "run identity attrs",
  );

type InlineWrapperLayerValidator = (
  layer: Record<string, unknown>,
  path: string,
  issues: ProseMirrorAttrIssue[],
) => void;

const BIDI_LAYER_CONTROLS = [
  "embedding",
  "override",
] as const satisfies readonly Extract<
  InlineWrapperLayer,
  { kind: "bidi" }
>["control"][];

const BIDI_LAYER_DIRECTIONS = [
  "ltr",
  "rtl",
] as const satisfies readonly NonNullable<
  Extract<InlineWrapperLayer, { kind: "bidi" }>["direction"]
>[];

const BIDI_LAYER_KEYS = new Set(["kind", "control", "direction"]);

const TAGGED_LAYER_KEYS = new Set(["kind", "element", "uri", "propertiesXml"]);

/**
 * `w:smartTag` and the run-level `w:customXml` declare the same three slots.
 *
 * `element` is required by both content models. `uri` and `propertiesXml` are
 * optional and must be absent rather than `null`: the model spells an absent
 * field as absent, and a `null` stored on the layer would reach the serializer
 * as a `w:uri=""` the source never wrote.
 */
const taggedLayerValidator =
  (label: string): InlineWrapperLayerValidator =>
  (layer, path, issues) => {
    requiredString(layer, "element", `${path}.element`, issues);
    for (const key of ["uri", "propertiesXml"]) {
      if (layer[key] !== undefined && typeof layer[key] !== "string") {
        issues.push({ path: `${path}.${key}`, message: "Expected a string." });
      }
    }
    const propertiesXml = layer["propertiesXml"];
    if (
      typeof propertiesXml === "string" &&
      !isSafePreservedChildXml(propertiesXml)
    ) {
      issues.push({
        path: `${path}.propertiesXml`,
        message: "Expected one bounded, well-formed XML element.",
      });
    }
    for (const key of Object.keys(layer)) {
      if (!TAGGED_LAYER_KEYS.has(key)) {
        issues.push({
          path: `${path}.${key}`,
          message: `Unexpected ${label} wrapper property.`,
        });
      }
    }
  };

/**
 * One validator per wrapper kind, total over the kinds the model declares: a
 * kind added without a field-by-field check does not compile, and a layer that
 * states a field its kind does not carry (a smart tag with a bidi `control`)
 * is rejected rather than stored and written back.
 */
const INLINE_WRAPPER_LAYER_VALIDATORS = {
  bidi: (layer, path, issues) => {
    requiredOneOf(
      layer,
      "control",
      `${path}.control`,
      issues,
      BIDI_LAYER_CONTROLS,
    );
    optionalOneOf(
      layer,
      "direction",
      `${path}.direction`,
      issues,
      BIDI_LAYER_DIRECTIONS,
    );
    for (const key of Object.keys(layer)) {
      if (!BIDI_LAYER_KEYS.has(key)) {
        issues.push({
          path: `${path}.${key}`,
          message: "Unexpected bidi wrapper property.",
        });
      }
    }
  },
  smartTag: taggedLayerValidator("smart tag"),
  customXml: taggedLayerValidator("custom XML"),
} as const satisfies Record<InlineWrapperKind, InlineWrapperLayerValidator>;

const inlineWrapperLayerValidator = (
  kind: unknown,
): InlineWrapperLayerValidator | undefined => {
  const byKind: Record<string, InlineWrapperLayerValidator | undefined> =
    INLINE_WRAPPER_LAYER_VALIDATORS;
  return typeof kind === "string" ? byKind[kind] : undefined;
};

const inlineWrapperProperties = function* (
  layers: readonly unknown[],
): Generator<unknown> {
  for (let index = 0; index < layers.length; index += 1) {
    const layer = layers[index];
    yield {
      xml:
        isRecord(layer) && typeof layer["propertiesXml"] === "string"
          ? layer["propertiesXml"]
          : "",
    };
  }
};

const emptyHyperlinkWrapperProperties = function* (
  stacks: readonly unknown[],
): Generator<unknown> {
  for (let stackIndex = 0; stackIndex < stacks.length; stackIndex += 1) {
    const stack = stacks[stackIndex];
    // One entry per stack keeps empty arrays inside the same aggregate count
    // boundary as their layers.
    yield {};
    if (Array.isArray(stack)) {
      yield* inlineWrapperProperties(stack);
    }
  }
};

const validateInlineWrapperStack = (
  value: unknown,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  if (!Array.isArray(value)) {
    issues.push({
      path,
      message: "Expected an array of inline wrapper layers.",
    });
    return;
  }
  if (value.length === 0) {
    issues.push({
      path,
      message: "Expected at least one inline wrapper layer.",
    });
    return;
  }
  if (!isWithinPreservedMarkupBudget(inlineWrapperProperties(value))) {
    issues.push({
      path,
      message: "Inline wrapper stack exceeds its resource budget.",
    });
    return;
  }
  for (const [index, layer] of value.entries()) {
    const layerPath = `${path}[${index}]`;
    if (!isRecord(layer)) {
      issues.push({
        path: layerPath,
        message: "Expected an inline wrapper layer object.",
      });
      continue;
    }
    const validator = inlineWrapperLayerValidator(layer["kind"]);
    if (!validator) {
      issues.push({
        path: `${layerPath}.kind`,
        message: `Expected one of ${Object.keys(INLINE_WRAPPER_LAYER_VALIDATORS).join(", ")}.`,
      });
      continue;
    }
    validator(layer, layerPath, issues);
  }
};

/**
 * A wrapper stack read from outside the editor — the DOM on paste, a stored
 * snapshot — validated layer by layer.
 */
export const readInlineWrapperStack = (
  value: unknown,
  path = "inlineWrapper.attrs.stack",
): ReadProseMirrorAttrsResult<readonly InlineWrapperLayer[]> => {
  const issues: ProseMirrorAttrIssue[] = [];
  validateInlineWrapperStack(value, path, issues);
  if (issues.length > 0) {
    return { ok: false, issues };
  }
  // SAFETY: this module is the ProseMirror FFI boundary, and the validation
  // above established every layer's kind and its own fields.
  return { ok: true, value: value as readonly InlineWrapperLayer[] };
};

export const readInlineWrapperMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<InlineWrapperAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "inlineWrapper", issues);
  validateInlineWrapperStack(
    attrs["stack"],
    "inlineWrapper.attrs.stack",
    issues,
  );
  const hyperlinkIndex = attrs["_docxHyperlinkIndex"];
  const stackStart = attrs["_docxInsideHyperlinkStackStart"];
  const hasHyperlinkIndex =
    hyperlinkIndex !== undefined && hyperlinkIndex !== null;
  const hasStackStart = stackStart !== undefined && stackStart !== null;
  if (hasHyperlinkIndex !== hasStackStart) {
    issues.push({
      path: "inlineWrapper.attrs",
      message:
        "Hyperlink wrapper provenance requires both an index and stack start.",
    });
  } else if (hasHyperlinkIndex && hasStackStart) {
    validateNonNegativeInteger(
      hyperlinkIndex,
      "inlineWrapper.attrs._docxHyperlinkIndex",
      issues,
    );
    validateNonNegativeInteger(
      stackStart,
      "inlineWrapper.attrs._docxInsideHyperlinkStackStart",
      issues,
    );
    if (
      typeof stackStart === "number" &&
      Array.isArray(attrs["stack"]) &&
      stackStart >= attrs["stack"].length
    ) {
      issues.push({
        path: "inlineWrapper.attrs._docxInsideHyperlinkStackStart",
        message: "Expected a stack position inside the wrapper stack.",
      });
    }
  }

  return attrsResult(attrs, issues);
};

export const expectInlineWrapperMarkAttrs = (mark: Mark): InlineWrapperAttrs =>
  expectCachedMarkAttrs(
    mark,
    inlineWrapperAttrsCache,
    readInlineWrapperMarkAttrs,
    "inline wrapper attrs",
  );

export const readRunFormattingOverrideMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<RunFormattingOverrideAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "runFormattingOverride", issues);

  for (const key of RUN_FORMATTING_OVERRIDE_BOOLEAN_KEYS) {
    optionalBoolean(attrs, key, `runFormattingOverride.attrs.${key}`, issues);
  }
  for (const key of RUN_FORMATTING_OVERRIDE_FALSE_KEYS) {
    optionalFalse(attrs, key, `runFormattingOverride.attrs.${key}`, issues);
  }
  optionalBoolean(
    attrs,
    "boldCs",
    "runFormattingOverride.attrs.boldCs",
    issues,
  );
  optionalBoolean(
    attrs,
    "italicCs",
    "runFormattingOverride.attrs.italicCs",
    issues,
  );
  optionalNumber(
    attrs,
    "fontSizeCs",
    "runFormattingOverride.attrs.fontSizeCs",
    issues,
  );
  optionalBoolean(attrs, "cs", "runFormattingOverride.attrs.cs", issues);
  optionalShading(
    attrs,
    "shading",
    "runFormattingOverride.attrs.shading",
    issues,
  );
  const shading = attrs["shading"];
  if (isRecord(shading) && shading["pattern"] !== "nil") {
    issues.push({
      path: "runFormattingOverride.attrs.shading.pattern",
      message: 'Expected "nil".',
    });
  }
  for (const [key, values] of Object.entries(
    RUN_FORMATTING_OVERRIDE_STRING_SENTINELS,
  )) {
    optionalOneOf(
      attrs,
      key,
      `runFormattingOverride.attrs.${key}`,
      issues,
      values,
    );
  }
  for (const [key, expected] of Object.entries(
    RUN_FORMATTING_OVERRIDE_NUMBER_SENTINELS,
  )) {
    const value = attrs[key];
    if (value !== undefined && value !== null && value !== expected) {
      issues.push({
        path: `runFormattingOverride.attrs.${key}`,
        message: `Expected ${expected}.`,
      });
    }
  }
  optionalOneOfArray(
    attrs,
    "directFontProperties",
    "runFormattingOverride.attrs.directFontProperties",
    issues,
    RUN_FORMATTING_OVERRIDE_DIRECT_FONT_PROPERTIES,
  );
  optionalOneOfArray(
    attrs,
    "complexScriptPropertyAbsences",
    "runFormattingOverride.attrs.complexScriptPropertyAbsences",
    issues,
    COMPLEX_SCRIPT_RUN_PROPERTY_KEYS,
  );
  optionalOneOfArray(
    attrs,
    "_authoredOn",
    "runFormattingOverride.attrs._authoredOn",
    issues,
    RUN_FORMATTING_BOOLEAN_PROPERTIES,
  );
  optionalOneOfArray(
    attrs,
    "_authoredOff",
    "runFormattingOverride.attrs._authoredOff",
    issues,
    RUN_FORMATTING_BOOLEAN_PROPERTIES,
  );
  optionalTextFormatting(
    attrs,
    "_authoredValues",
    "runFormattingOverride.attrs._authoredValues",
    issues,
  );
  const authoredValues = attrs["_authoredValues"];
  if (isRecord(authoredValues)) {
    for (const property of Object.keys(authoredValues)) {
      if (!RUN_FORMATTING_VALUE_PROPERTY_SET.has(property)) {
        issues.push({
          path: `runFormattingOverride.attrs._authoredValues.${property}`,
          message: "Expected a non-boolean authored formatting property.",
        });
      }
    }
  }
  const directFontProperties = attrs["directFontProperties"];
  if (
    Array.isArray(directFontProperties) &&
    new Set(directFontProperties).size !== directFontProperties.length
  ) {
    issues.push({
      path: "runFormattingOverride.attrs.directFontProperties",
      message: "Expected unique direct font properties.",
    });
  }
  const complexScriptPropertyAbsences = attrs["complexScriptPropertyAbsences"];
  if (
    Array.isArray(complexScriptPropertyAbsences) &&
    new Set(complexScriptPropertyAbsences).size !==
      complexScriptPropertyAbsences.length
  ) {
    issues.push({
      path: "runFormattingOverride.attrs.complexScriptPropertyAbsences",
      message: "Expected unique complex-script property absences.",
    });
  }
  if (Array.isArray(complexScriptPropertyAbsences)) {
    for (const property of complexScriptPropertyAbsences) {
      if (attrs[property] !== undefined && attrs[property] !== null) {
        issues.push({
          path: `runFormattingOverride.attrs.${property}`,
          message:
            "Expected a property to be either present or explicitly absent, not both.",
        });
      }
    }
  }
  for (const provenanceKey of ["_authoredOn", "_authoredOff"] as const) {
    const properties = attrs[provenanceKey];
    if (
      Array.isArray(properties) &&
      new Set(properties).size !== properties.length
    ) {
      issues.push({
        path: `runFormattingOverride.attrs.${provenanceKey}`,
        message: "Expected unique authored formatting properties.",
      });
    }
  }
  const authoredOn = attrs["_authoredOn"];
  const authoredOff = attrs["_authoredOff"];
  if (Array.isArray(authoredOn) && Array.isArray(authoredOff)) {
    const off = new Set(authoredOff);
    for (const property of authoredOn) {
      if (off.has(property)) {
        issues.push({
          path: "runFormattingOverride.attrs._authoredOff",
          message:
            "Expected authored formatting to be either on or off, not both.",
        });
      }
    }
  }

  return attrsResult(attrs, issues);
};

export const expectRunFormattingOverrideMarkAttrs = (
  mark: Mark,
): RunFormattingOverrideAttrs =>
  expectCachedMarkAttrs(
    mark,
    runFormattingOverrideAttrsCache,
    readRunFormattingOverrideMarkAttrs,
    "run formatting override attrs",
  );

export const readHyperlinkMarkAttrs = (
  mark: Mark,
): ReadProseMirrorAttrsResult<HyperlinkAttrs> => {
  const attrs = attrsRecord(mark.attrs);
  const issues: ProseMirrorAttrIssue[] = [];
  expectMarkType(mark, "hyperlink", issues);

  requiredString(attrs, "href", "hyperlink.attrs.href", issues);
  optionalString(attrs, "anchor", "hyperlink.attrs.anchor", issues);
  optionalString(attrs, "tooltip", "hyperlink.attrs.tooltip", issues);
  optionalString(attrs, "rId", "hyperlink.attrs.rId", issues);
  optionalString(attrs, "target", "hyperlink.attrs.target", issues);
  optionalBoolean(attrs, "history", "hyperlink.attrs.history", issues);
  optionalString(attrs, "docLocation", "hyperlink.attrs.docLocation", issues);
  validateNonNegativeInteger(
    attrs["_docxHyperlinkIndex"],
    "hyperlink.attrs._docxHyperlinkIndex",
    issues,
  );

  return attrsResult(attrs, issues);
};

export const expectHyperlinkMarkAttrs = (mark: Mark): HyperlinkAttrs =>
  expectCachedMarkAttrs(
    mark,
    hyperlinkAttrsCache,
    readHyperlinkMarkAttrs,
    "hyperlink attrs",
  );

type NodeAttrReader<T extends object> = (
  node: PMNode,
) => ReadProseMirrorAttrsResult<T>;

type NodeAttrPatch<T extends object> = {
  [K in keyof T]?: T[K] | undefined;
};

const mergeNodeAttrs = <T extends object>(
  node: PMNode,
  readAttrs: NodeAttrReader<T>,
  label: string,
  patch: NodeAttrPatch<T>,
): T => {
  const currentAttrs = expectAttrs(readAttrs(node), label);
  const mergedAttrs: Record<string, unknown> = { ...currentAttrs, ...patch };
  const nextAttrs: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(mergedAttrs)) {
    if (value !== undefined) {
      nextAttrs[key] = value;
    }
  }

  // SAFETY: `currentAttrs` has been validated by the node-specific reader, and
  // `patch` is typed against the same attr shape. Undefined patch values are
  // treated as deletions so ProseMirror can restore schema defaults.
  return nextAttrs as T;
};

const IMAGE_RESOURCE_ATTRS: ReadonlySet<string> = new Set([
  "rId",
  "_docxRawXml",
  "_docxRawXmlMode",
  "_docxRawImageFingerprint",
  "_docxLiftedTextBoxes",
  "_docxObjectPreview",
]);

const imageAttrValuesEqual = (left: unknown, right: unknown): boolean => {
  if (left === right) {
    return true;
  }
  if (
    (left === undefined || left === null) &&
    (right === undefined || right === null)
  ) {
    return true;
  }
  return canonicalJson(left) === canonicalJson(right);
};

export const mergeImageAttrs = (
  node: PMNode,
  patch: NodeAttrPatch<ImageAttrs>,
): ImageAttrs => {
  const current = expectImageAttrs(node);
  const merged = mergeNodeAttrs(node, readImageAttrs, "image attrs", patch);
  const changesEditableProjection = Object.entries(patch).some(
    ([key, value]) =>
      !IMAGE_RESOURCE_ATTRS.has(key) &&
      !imageAttrValuesEqual(Reflect.get(current, key), value),
  );
  if (!changesEditableProjection || current._docxRawXml === undefined) {
    return merged;
  }

  // One seam, two consequences. An editable drawing drops its raw XML and
  // regenerates faithfully from the model. A classified drawing must keep its
  // raw XML — it is the only faithful representation — so it drops the capture
  // marker instead, and the missing marker is what blocks the next save.
  if (!allowsDirectDrawingEdit(current._docxRawXmlMode)) {
    const { _docxRawImageFingerprint: _discardedFingerprint, ...editedAttrs } =
      merged;
    return editedAttrs;
  }

  const { _docxRawXml: _discardedRawXml, ...editableAttrs } = merged;
  return editableAttrs;
};

export const mergeParagraphAttrs = (
  node: PMNode,
  patch: NodeAttrPatch<ParagraphAttrs>,
): ParagraphAttrs =>
  mergeNodeAttrs(node, readParagraphAttrs, "paragraph attrs", patch);

export const mergeTableAttrs = (
  node: PMNode,
  patch: NodeAttrPatch<TableAttrs>,
): TableAttrs => mergeNodeAttrs(node, readTableAttrs, "table attrs", patch);

export const mergeTableRowAttrs = (
  node: PMNode,
  patch: NodeAttrPatch<TableRowAttrs>,
): TableRowAttrs =>
  mergeNodeAttrs(node, readTableRowAttrs, "table row attrs", patch);

/**
 * A command that moves a cell's width states one.
 *
 * `width` is also where the table's resolved grid width lands for a cell that
 * declares no `w:tcW`, so the save leg reads `_authoredWidth` instead. Deriving
 * it here rather than at each command keeps the two from drifting: a command
 * cannot set a width without recording that the cell now states it, and one
 * that clears the width clears the record with it.
 */
export const mergeTableCellAttrs = (
  node: PMNode,
  patch: NodeAttrPatch<TableCellAttrs>,
): TableCellAttrs => {
  const merged = mergeNodeAttrs(
    node,
    readTableCellAttrs,
    "table cell attrs",
    patch,
  );
  if (!("width" in patch) && !("widthType" in patch)) {
    return merged;
  }
  if (merged.width === undefined) {
    const { _authoredWidth: _cleared, ...withoutStatedWidth } = merged;
    return withoutStatedWidth;
  }
  return {
    ...merged,
    _authoredWidth: { value: merged.width, type: merged.widthType ?? "dxa" },
  };
};

function expectCachedMarkAttrs<T extends object>(
  mark: Mark,
  cache: WeakMap<Mark, T>,
  reader: (mark: Mark) => ReadProseMirrorAttrsResult<T>,
  label: string,
): T {
  const cached = cache.get(mark);
  if (cached) {
    return cached;
  }

  const value = expectAttrs(reader(mark), label);
  cache.set(mark, value);
  return value;
}

const expectNodeTypeOneOf = (
  node: PMNode,
  expected: readonly string[],
  issues: ProseMirrorAttrIssue[],
): void => {
  if (!expected.includes(node.type.name)) {
    issues.push({
      path: "node.type.name",
      message: `Expected one of ${expected.join(", ")}, got ${node.type.name}.`,
    });
  }
};

const expectMarkType = (
  mark: Mark,
  expected: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  if (mark.type.name !== expected) {
    issues.push({
      path: "mark.type.name",
      message: `Expected ${expected}, got ${mark.type.name}.`,
    });
  }
};

const expectMarkTypeOneOf = (
  mark: Mark,
  expected: readonly string[],
  issues: ProseMirrorAttrIssue[],
): void => {
  if (!expected.includes(mark.type.name)) {
    issues.push({
      path: "mark.type.name",
      message: `Expected one of ${expected.join(", ")}, got ${mark.type.name}.`,
    });
  }
};

const requiredString = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  if (typeof attrs[key] !== "string") {
    issues.push({ path, message: "Expected a string." });
  }
};

const requiredStringOrNumber = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (typeof value !== "string" && typeof value !== "number") {
    issues.push({ path, message: "Expected a string or number." });
  }
};

const optionalString = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value !== undefined && value !== null && typeof value !== "string") {
    issues.push({ path, message: "Expected a string." });
  }
};

const optionalTextBoxTransform = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (typeof value !== "string") {
    issues.push({ path, message: "Expected a string." });
    return;
  }
  if (!TEXT_BOX_TRANSFORM_PATTERN.test(value)) {
    issues.push({
      path,
      message:
        "Expected DrawingML rotation and/or horizontal or vertical flips.",
    });
  }
};

const optionalSdtListItems = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }

  if (typeof value !== "string") {
    issues.push({ path, message: "Expected a JSON string." });
    return;
  }

  const parsed = parseJson(value, path, issues);
  if (!parsed.ok) {
    return;
  }

  if (!Array.isArray(parsed.value)) {
    issues.push({ path, message: "Expected a JSON array." });
    return;
  }

  for (const [index, item] of parsed.value.entries()) {
    if (!isRecord(item)) {
      issues.push({
        path: `${path}[${index}]`,
        message: "Expected a list item object.",
      });
      continue;
    }
    if (typeof item["displayText"] !== "string") {
      issues.push({
        path: `${path}[${index}].displayText`,
        message: "Expected a string.",
      });
    }
    if (typeof item["value"] !== "string") {
      issues.push({
        path: `${path}[${index}].value`,
        message: "Expected a string.",
      });
    }
  }
};

const optionalGradientStops = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }

  if (typeof value !== "string") {
    issues.push({ path, message: "Expected a JSON string." });
    return;
  }

  const parsed = parseJson(value, path, issues);
  if (!parsed.ok) {
    return;
  }

  if (!Array.isArray(parsed.value)) {
    issues.push({ path, message: "Expected a JSON array." });
    return;
  }

  for (const [index, item] of parsed.value.entries()) {
    if (!isRecord(item)) {
      issues.push({
        path: `${path}[${index}]`,
        message: "Expected a gradient stop object.",
      });
      continue;
    }
    if (typeof item["position"] !== "number") {
      issues.push({
        path: `${path}[${index}].position`,
        message: "Expected a number.",
      });
    }
    if (typeof item["color"] !== "string") {
      issues.push({
        path: `${path}[${index}].color`,
        message: "Expected a string.",
      });
    }
  }
};

const parseJson = (
  value: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): { ok: true; value: unknown } | { ok: false } => {
  try {
    return { ok: true, value: JSON.parse(value) as unknown };
  } catch {
    issues.push({ path, message: "Expected valid JSON." });
    return { ok: false };
  }
};

const optionalFalse = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value !== undefined && value !== null && value !== false) {
    issues.push({ path, message: "Expected false." });
  }
};

const optionalOneOf = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
  allowed: readonly string[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }

  if (typeof value !== "string") {
    issues.push({ path, message: "Expected a string." });
    return;
  }

  if (!allowed.includes(value)) {
    issues.push({
      path,
      message: `Expected one of ${allowed.join(", ")}.`,
    });
  }
};

const LINE_SPACING_PROVENANCE_VALUES = ["value", "rule", "both"] as const;

const optionalLineSpacingProvenance = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null || typeof value === "boolean") {
    return;
  }
  optionalOneOf(attrs, key, path, issues, LINE_SPACING_PROVENANCE_VALUES);
};

const optionalShapeLineEnd = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }

  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  optionalOneOf(value, "type", `${path}.type`, issues, SHAPE_LINE_END_TYPES);
  optionalOneOf(value, "width", `${path}.width`, issues, SHAPE_LINE_END_SIZES);
  optionalOneOf(
    value,
    "length",
    `${path}.length`,
    issues,
    SHAPE_LINE_END_SIZES,
  );
};

const requiredOneOf = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
  allowed: readonly string[],
): void => {
  const value = attrs[key];
  if (typeof value !== "string") {
    issues.push({ path, message: "Expected a string." });
    return;
  }

  if (!allowed.includes(value)) {
    issues.push({
      path,
      message: `Expected one of ${allowed.join(", ")}.`,
    });
  }
};

const optionalTextColor = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }

  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  optionalTextColorFields(value, path, issues);
};

const optionalTextColorFields = (
  attrs: Record<string, unknown>,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  optionalString(attrs, "rgb", `${path}.rgb`, issues);
  optionalOneOf(
    attrs,
    "themeColor",
    `${path}.themeColor`,
    issues,
    THEME_COLORS,
  );
  optionalString(attrs, "themeTint", `${path}.themeTint`, issues);
  optionalString(attrs, "themeShade", `${path}.themeShade`, issues);
};

const requiredNumber = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  if (typeof attrs[key] !== "number") {
    issues.push({ path, message: "Expected a number." });
  }
};

const optionalNumber = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value !== undefined && value !== null && typeof value !== "number") {
    issues.push({ path, message: "Expected a number." });
  }
};

const optionalBoolean = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value !== undefined && value !== null && typeof value !== "boolean") {
    issues.push({ path, message: "Expected a boolean." });
  }
};

/**
 * `outlineLevel` is a union, and a bare number is the shape a pre-union
 * snapshot carries. Rejecting it is what keeps that snapshot from being read
 * as if it were this one: ProseMirror's `computeAttrs` copies a stored value
 * into the node without validating, so an unrecognised shape would otherwise
 * reach every consumer as an outline level none of them can read and all of
 * them ignore.
 */
const optionalOutlineLevel = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (outlineLevelFromAttrValue(value) === null) {
    issues.push({
      path,
      message:
        'Expected { kind: "bodyText" } or { kind: "heading", level: 0-8 }.',
    });
  }
};

/**
 * Strict, field by field, per arm. An object with no known `kind` is refused
 * rather than read as the arm it is not: the pre-union shape (the two
 * `<w:numPr>` slots) is exactly such an object, ProseMirror copies a stored
 * attr into the node without validating, and every consumer switches on `kind`.
 */
const optionalParagraphNumbering = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (paragraphNumberingFromAttrValue(value) === null) {
    issues.push({
      path,
      message:
        'Expected { kind: "none" }, { kind: "reference", numId: 1+, ilvl?: 0+ } or { kind: "levelOnly", ilvl: 0+ }.',
    });
  }
};

const optionalRecord = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value !== undefined && value !== null && !isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
  }
};

/** `TableCellAttrs._authoredWidth`: a measurement, or absent. */
const optionalAuthoredWidth = (
  attrs: Record<string, unknown>,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs["_authoredWidth"];
  if (value === undefined || value === null) {
    return;
  }
  const path = "tableCell.attrs._authoredWidth";
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  requiredNumber(value, "value", `${path}.value`, issues);
  requiredOneOf(value, "type", `${path}.type`, issues, TABLE_WIDTH_TYPE_VALUES);
};

const optionalTableRowRevision = (
  attrs: Record<string, unknown>,
  key: "trIns" | "trDel",
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  const path = `tableRow.attrs.${key}`;
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  requiredNumber(value, "revisionId", `${path}.revisionId`, issues);
  requiredString(value, "author", `${path}.author`, issues);
  optionalString(value, "date", `${path}.date`, issues);
  optionalString(value, "utcDate", `${path}.utcDate`, issues);
  optionalString(value, "initials", `${path}.initials`, issues);
  optionalOneOf(
    value,
    "provenance",
    `${path}.provenance`,
    issues,
    TRACKED_CHANGE_PROVENANCE_VALUES,
  );
  optionalString(value, "suggestionId", `${path}.suggestionId`, issues);
};

const optionalTableCellRevision = (
  attrs: Record<string, unknown>,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs["cellMarker"];
  if (value === undefined || value === null) {
    return;
  }
  const path = "tableCell.attrs.cellMarker";
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  requiredOneOf(value, "kind", `${path}.kind`, issues, [
    "ins",
    "del",
    "merge",
  ] as const);
  const info = value["info"];
  if (!isRecord(info)) {
    issues.push({ path: `${path}.info`, message: "Expected an object." });
    return;
  }
  requiredNumber(info, "revisionId", `${path}.info.revisionId`, issues);
  requiredString(info, "author", `${path}.info.author`, issues);
  optionalString(info, "date", `${path}.info.date`, issues);
  optionalString(info, "utcDate", `${path}.info.utcDate`, issues);
  optionalString(info, "initials", `${path}.info.initials`, issues);
  if (value["kind"] === "merge") {
    // Merge markers never carry suggestion provenance: cell merge/split cannot
    // run in suggested mode, so the fields are structurally excluded.
    if (info["provenance"] !== undefined) {
      issues.push({
        path: `${path}.info.provenance`,
        message: "Not allowed on a merge marker.",
      });
    }
    if (info["suggestionId"] !== undefined) {
      issues.push({
        path: `${path}.info.suggestionId`,
        message: "Not allowed on a merge marker.",
      });
    }
    optionalOneOf(value, "verticalMerge", `${path}.verticalMerge`, issues, [
      "continue",
      "rest",
    ] as const);
    optionalOneOf(
      value,
      "verticalMergeOriginal",
      `${path}.verticalMergeOriginal`,
      issues,
      ["continue", "rest"] as const,
    );
  } else {
    optionalOneOf(
      info,
      "provenance",
      `${path}.info.provenance`,
      issues,
      TRACKED_CHANGE_PROVENANCE_VALUES,
    );
    optionalString(info, "suggestionId", `${path}.info.suggestionId`, issues);
  }
};

const optionalTextBoxTrackedChange = (
  attrs: Record<string, unknown>,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs["_docxTrackedChange"];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({
      path: "textBox.attrs._docxTrackedChange",
      message: "Expected an object.",
    });
    return;
  }

  requiredOneOf(
    value,
    "type",
    "textBox.attrs._docxTrackedChange.type",
    issues,
    TEXT_BOX_TRACKED_CHANGE_TYPES,
  );
  const info = value["info"];
  if (!isRecord(info)) {
    issues.push({
      path: "textBox.attrs._docxTrackedChange.info",
      message: "Expected an object.",
    });
    return;
  }
  requiredNumber(
    info,
    "id",
    "textBox.attrs._docxTrackedChange.info.id",
    issues,
  );
  requiredString(
    info,
    "author",
    "textBox.attrs._docxTrackedChange.info.author",
    issues,
  );
  optionalString(
    info,
    "date",
    "textBox.attrs._docxTrackedChange.info.date",
    issues,
  );
};

/** `_docxAlternateContent`: a captured element and its node fingerprint, or absent. */
const optionalAlternateContent = (
  attrs: Record<string, unknown>,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs["_docxAlternateContent"];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  requiredString(value, "xml", `${path}.xml`, issues);
  requiredString(value, "fingerprint", `${path}.fingerprint`, issues);
};

const requiredTextBoxBodyContentState = (
  attrs: Record<string, unknown>,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs["_docxTextBodyContentState"];
  if (!isRecord(value)) {
    issues.push({
      path: "textBox.attrs._docxTextBodyContentState",
      message: "Expected an object.",
    });
    return;
  }
  requiredOneOf(
    value,
    "type",
    "textBox.attrs._docxTextBodyContentState.type",
    issues,
    TEXT_BOX_TEXT_BODY_CONTENT_STATE_TYPES,
  );
};

const optionalTextBoxInlineSdts = (
  attrs: Record<string, unknown>,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs["_docxInlineSdts"];
  if (value === undefined || value === null) {
    return;
  }
  if (!Array.isArray(value)) {
    issues.push({
      path: "textBox.attrs._docxInlineSdts",
      message: "Expected an array.",
    });
    return;
  }
  for (const [index, item] of value.entries()) {
    const path = `textBox.attrs._docxInlineSdts[${index}]`;
    if (!isRecord(item)) {
      issues.push({ path, message: "Expected an object." });
      continue;
    }
    validateSdtAttrsRecord(item, path, issues);
  }
};

const validateSdtAttrsRecord = (
  attrs: Record<string, unknown>,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  requiredOneOf(attrs, "sdtType", `${path}.sdtType`, issues, SDT_TYPE_VALUES);
  optionalString(attrs, "alias", `${path}.alias`, issues);
  optionalString(attrs, "tag", `${path}.tag`, issues);
  optionalNumber(attrs, "id", `${path}.id`, issues);
  optionalOneOf(attrs, "lock", `${path}.lock`, issues, SDT_LOCK_VALUES);
  optionalString(attrs, "placeholder", `${path}.placeholder`, issues);
  optionalBoolean(
    attrs,
    "showingPlaceholder",
    `${path}.showingPlaceholder`,
    issues,
  );
  optionalString(attrs, "dateFormat", `${path}.dateFormat`, issues);
  optionalString(attrs, "dateValueISO", `${path}.dateValueISO`, issues);
  optionalSdtListItems(attrs, "listItems", `${path}.listItems`, issues);
  optionalString(
    attrs,
    "dropdownLastValue",
    `${path}.dropdownLastValue`,
    issues,
  );
  optionalBoolean(attrs, "checked", `${path}.checked`, issues);
  optionalPreservedMarkup(attrs, "_preserved", `${path}._preserved`, issues);
  optionalString(
    attrs,
    "rawEndPropertiesXml",
    `${path}.rawEndPropertiesXml`,
    issues,
  );
  optionalSdtEndProperties(attrs, `${path}.endProperties`, issues);
  optionalNumberArray(
    attrs,
    "_docxEnclosingRevisionIds",
    `${path}._docxEnclosingRevisionIds`,
    issues,
  );
};

/**
 * The attribute remainder an authored element's record carries.
 *
 * Every entry is a resolved name and a string value; nothing here is a
 * spelling, which is why the namespace is a URI and optional rather than a
 * prefix. See `docx/attributeRemainder.ts`.
 */
/**
 * The stack of row- or cell-level content controls a table node carries.
 *
 * Only `sdtType` is required: the rest of `SdtProperties` is an optional
 * projection over a `w:sdtPr` whose bytes the record also carries, and a
 * reader that demanded more would reject a control folio itself built.
 */
const optionalContentControls = (
  attrs: Record<string, unknown>,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs["contentControls"];
  if (value === undefined || value === null) {
    return;
  }
  if (!Array.isArray(value)) {
    issues.push({ path, message: "Expected an array." });
    return;
  }
  for (const [index, entry] of value.entries()) {
    const entryPath = `${path}[${index}]`;
    if (!isRecord(entry)) {
      issues.push({ path: entryPath, message: "Expected an object." });
      continue;
    }
    requiredString(entry, "sdtType", `${entryPath}.sdtType`, issues);
  }
};

const optionalTableContentCarriers = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) return;
  if (!Array.isArray(value)) {
    issues.push({ path, message: "Expected an array." });
    return;
  }
  for (const [index, carrier] of value.entries()) {
    const carrierPath = `${path}[${index}]`;
    if (!isRecord(carrier)) {
      issues.push({ path: carrierPath, message: "Expected an object." });
      continue;
    }
    if (carrier["type"] === "customXml") {
      const wrapper = carrier["wrapper"];
      if (!isRecord(wrapper)) {
        issues.push({
          path: `${carrierPath}.wrapper`,
          message: "Expected an object.",
        });
        continue;
      }
      requiredNumber(wrapper, "id", `${carrierPath}.wrapper.id`, issues);
      requiredString(
        wrapper,
        "openingXml",
        `${carrierPath}.wrapper.openingXml`,
        issues,
      );
      requiredString(
        wrapper,
        "closingXml",
        `${carrierPath}.wrapper.closingXml`,
        issues,
      );
      continue;
    }
    if (carrier["type"] === "sdt") {
      const properties = carrier["properties"];
      if (!isRecord(properties)) {
        issues.push({
          path: `${carrierPath}.properties`,
          message: "Expected an object.",
        });
        continue;
      }
      requiredString(
        properties,
        "sdtType",
        `${carrierPath}.properties.sdtType`,
        issues,
      );
      continue;
    }
    issues.push({
      path: `${carrierPath}.type`,
      message: 'Expected "customXml" or "sdt".',
    });
  }
};

/** A table sink entry may itself sit inside a row- or cell-level control. */
const optionalTablePreservedMarkup = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  optionalPreservedMarkup(attrs, key, path, issues);
  const value = attrs[key];
  if (!isRecord(value) || !Array.isArray(value["children"])) {
    return;
  }
  for (const [index, child] of value["children"].entries()) {
    if (!isRecord(child)) {
      continue;
    }
    if (child["sourceOrder"] !== undefined)
      validateNonNegativeSafeInteger(
        child["sourceOrder"],
        `${path}.children[${index}].sourceOrder`,
        issues,
      );
    optionalContentControls(
      child,
      `${path}.children[${index}].contentControls`,
      issues,
    );
  }
};

/**
 * `w:sdtEndPr` as a record: an object whose presence is the element's, with
 * optional run properties inside. `optionalTextFormatting` owns the shape of
 * those, so the reader stays one line rather than a second copy of `w:rPr`.
 */
const optionalSdtEndProperties = (
  attrs: Record<string, unknown>,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs["endProperties"];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  optionalTextFormatting(
    value,
    "runProperties",
    `${path}.runProperties`,
    issues,
  );
};

const FOREIGN_NAMESPACE_COMPATIBILITIES: ReadonlySet<unknown> = new Set<
  ForeignNamespace["compatibility"]
>(["ignorable", "required"]);

/**
 * An entry's `foreignNamespace`, `undefined` when it has none, and `null`
 * once an issue says it is malformed.
 */
const foreignNamespaceOf = (
  value: unknown,
  path: string,
  issues: ProseMirrorAttrIssue[],
): ForeignNamespace | undefined | null => {
  if (value === undefined) return undefined;
  if (
    !isRecord(value) ||
    typeof value["preferredPrefix"] !== "string" ||
    !FOREIGN_NAMESPACE_COMPATIBILITIES.has(value["compatibility"])
  ) {
    issues.push({
      path,
      message: 'Expected a preferredPrefix and "ignorable" or "required".',
    });
    return null;
  }
  return {
    preferredPrefix: value["preferredPrefix"],
    compatibility:
      value["compatibility"] === "ignorable" ? "ignorable" : "required",
  };
};

const optionalPreservedAttributes = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!Array.isArray(value)) {
    issues.push({ path, message: "Expected an array." });
    return;
  }
  for (const [index, entry] of value.entries()) {
    const entryPath = `${path}[${index}]`;
    if (!isRecord(entry)) {
      issues.push({ path: entryPath, message: "Expected an object." });
      continue;
    }
    requiredString(entry, "name", `${entryPath}.name`, issues);
    requiredString(entry, "value", `${entryPath}.value`, issues);
    optionalString(entry, "namespace", `${entryPath}.namespace`, issues);
    const name = entry["name"];
    const namespace = entry["namespace"];
    const foreignNamespace = foreignNamespaceOf(
      entry["foreignNamespace"],
      `${entryPath}.foreignNamespace`,
      issues,
    );
    if (
      typeof name === "string" &&
      (namespace === undefined || typeof namespace === "string") &&
      foreignNamespace !== null &&
      !isWritablePreservedAttribute({
        name,
        ...(namespace === undefined ? {} : { namespace }),
        ...(foreignNamespace === undefined ? {} : { foreignNamespace }),
      })
    ) {
      issues.push({
        path: `${entryPath}.name`,
        message:
          "Expected an XML local name in a namespace the serializer binds.",
      });
    }
  }
};

const optionalPreservedMarkup = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) return;
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  const children = value["children"];
  if (children === undefined || children === null) return;
  if (!Array.isArray(children)) {
    issues.push({ path: `${path}.children`, message: "Expected an array." });
    return;
  }
  if (!isWithinPreservedMarkupBudget(children)) {
    issues.push({
      path: `${path}.children`,
      message: "Preserved XML exceeds its aggregate count or character budget.",
    });
    return;
  }
  for (const [index, entry] of children.entries()) {
    const entryPath = `${path}.children[${index}]`;
    if (!isRecord(entry)) {
      issues.push({ path: entryPath, message: "Expected an object." });
      continue;
    }
    requiredNumber(entry, "index", `${entryPath}.index`, issues);
    requiredString(entry, "xml", `${entryPath}.xml`, issues);
    optionalTableContentCarriers(
      entry,
      "carrierStack",
      `${entryPath}.carrierStack`,
      issues,
    );
    const xml = entry["xml"];
    if (typeof xml === "string" && !isSafePreservedChildXml(xml)) {
      issues.push({
        path: `${entryPath}.xml`,
        message: "Expected one bounded, well-formed XML element.",
      });
    }
  }
};

/**
 * Bookmark markers a table or a row held beside its own children.
 *
 * Each entry is a position among those children and the marker that stood
 * there. The marker itself is the same shape the boundary node carries, so it
 * is validated the same way: an id, and a name when it is a start.
 */
const optionalPositionedRanges = ({
  value,
  path,
  kind,
  issues,
}: {
  value: unknown;
  path: string;
  kind: "bookmark" | "move";
  issues: ProseMirrorAttrIssue[];
}): void => {
  if (value === undefined || value === null) {
    return;
  }
  if (!Array.isArray(value)) {
    issues.push({ path, message: "Expected an array." });
    return;
  }
  for (const [index, entry] of value.entries()) {
    const entryPath = `${path}[${index}]`;
    if (!isRecord(entry)) {
      issues.push({ path: entryPath, message: "Expected an object." });
      continue;
    }
    validateNonNegativeSafeInteger(
      entry["index"],
      `${entryPath}.index`,
      issues,
    );
    if (entry["sourceOrder"] !== undefined)
      validateNonNegativeSafeInteger(
        entry["sourceOrder"],
        `${entryPath}.sourceOrder`,
        issues,
      );
    optionalTableContentCarriers(
      entry,
      "carrierStack",
      `${entryPath}.carrierStack`,
      issues,
    );
    const marker = entry["marker"];
    if (!isRecord(marker)) {
      issues.push({
        path: `${entryPath}.marker`,
        message: "Expected an object.",
      });
      continue;
    }
    const type = marker["type"];
    const start =
      kind === "bookmark"
        ? type === "bookmarkStart"
        : type === "moveFromRangeStart" || type === "moveToRangeStart";
    const end =
      kind === "bookmark"
        ? type === "bookmarkEnd"
        : type === "moveFromRangeEnd" || type === "moveToRangeEnd";
    if (!start && !end) {
      issues.push({
        path: `${entryPath}.marker.type`,
        message:
          kind === "bookmark"
            ? 'Expected "bookmarkStart" or "bookmarkEnd".'
            : "Expected a move range start or end.",
      });
      continue;
    }
    validateNonNegativeSafeInteger(
      marker["id"],
      `${entryPath}.marker.id`,
      issues,
    );
    if (start) {
      requiredString(marker, "name", `${entryPath}.marker.name`, issues);
      if (kind === "move") {
        requiredString(marker, "author", `${entryPath}.marker.author`, issues);
        const date = marker["date"];
        if (date !== undefined && typeof date !== "string")
          issues.push({
            path: `${entryPath}.marker.date`,
            message: "Expected a string.",
          });
      }
    }
    const copyOriginAncestors = marker["copyOriginAncestors"];
    if (
      copyOriginAncestors !== undefined &&
      !isCopyOriginAncestors(copyOriginAncestors)
    ) {
      issues.push({
        path: `${entryPath}.marker.copyOriginAncestors`,
        message:
          "Expected a sorted, unique list of safe non-negative ordinals.",
      });
    }
    optionalContentControls(entry, `${entryPath}.contentControls`, issues);
  }
};

const optionalAutospacingBase = (
  attrs: Record<string, unknown>,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs["_autospacingBase"];
  if (value === undefined || value === null) {
    return;
  }

  if (!isRecord(value)) {
    issues.push({
      path,
      message: "Expected an object.",
    });
    return;
  }

  optionalNumber(value, "before", `${path}.before`, issues);
  optionalNumber(value, "after", `${path}.after`, issues);
};

const optionalBorderMap = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
  sides: readonly string[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  for (const side of sides) {
    validateBorderSpec(value[side], `${path}.${side}`, issues);
  }
};

const validateBorderSpec = (
  value: unknown,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  optionalString(value, "style", `${path}.style`, issues);
  optionalNumber(value, "size", `${path}.size`, issues);
  optionalNumber(value, "space", `${path}.space`, issues);
  optionalBoolean(value, "shadow", `${path}.shadow`, issues);
  optionalBoolean(value, "frame", `${path}.frame`, issues);
  optionalColorValue(value, "color", `${path}.color`, issues);
  optionalPreservedAttributes(
    value,
    "preservedAttributes",
    `${path}.preservedAttributes`,
    issues,
  );
};

const optionalColorValue = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  optionalString(value, "rgb", `${path}.rgb`, issues);
  optionalBoolean(value, "auto", `${path}.auto`, issues);
  optionalOneOf(
    value,
    "themeColor",
    `${path}.themeColor`,
    issues,
    THEME_COLORS,
  );
  optionalString(value, "themeTint", `${path}.themeTint`, issues);
  optionalString(value, "themeShade", `${path}.themeShade`, issues);
};

const optionalShading = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  optionalColorValue(value, "color", `${path}.color`, issues);
  optionalColorValue(value, "fill", `${path}.fill`, issues);
  optionalOneOf(
    value,
    "pattern",
    `${path}.pattern`,
    issues,
    SHADING_PATTERN_VALUES,
  );
  optionalPreservedAttributes(
    value,
    "preservedAttributes",
    `${path}.preservedAttributes`,
    issues,
  );
};

const optionalTabStops = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!Array.isArray(value)) {
    issues.push({ path, message: "Expected an array." });
    return;
  }

  for (const [index, item] of value.entries()) {
    const itemPath = `${path}[${index}]`;
    if (!isRecord(item)) {
      issues.push({ path: itemPath, message: "Expected an object." });
      continue;
    }
    requiredNumber(item, "position", `${itemPath}.position`, issues);
    requiredOneOf(
      item,
      "alignment",
      `${itemPath}.alignment`,
      issues,
      TAB_STOP_ALIGNMENT_VALUES,
    );
    optionalOneOf(
      item,
      "leader",
      `${itemPath}.leader`,
      issues,
      TAB_LEADER_VALUES,
    );
    optionalPreservedAttributes(
      item,
      "preservedAttributes",
      `${itemPath}.preservedAttributes`,
      issues,
    );
  }
};

const optionalTextFormatting = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  validateTextFormatting(value, path, issues);
};

const validateTextFormatting = (
  value: Record<string, unknown>,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  for (const booleanKey of [
    "bold",
    "boldCs",
    "italic",
    "italicCs",
    "strike",
    "doubleStrike",
    "smallCaps",
    "allCaps",
    "hidden",
    "emboss",
    "imprint",
    "outline",
    "shadow",
    "rtl",
    "cs",
  ] as const) {
    optionalBoolean(value, booleanKey, `${path}.${booleanKey}`, issues);
  }

  optionalOneOf(value, "vertAlign", `${path}.vertAlign`, issues, [
    "baseline",
    "superscript",
    "subscript",
  ]);
  optionalNumber(value, "fontSize", `${path}.fontSize`, issues);
  optionalNumber(value, "fontSizeCs", `${path}.fontSizeCs`, issues);
  optionalNumber(value, "spacing", `${path}.spacing`, issues);
  optionalNumber(value, "position", `${path}.position`, issues);
  optionalNumber(value, "scale", `${path}.scale`, issues);
  optionalNumber(value, "kerning", `${path}.kerning`, issues);
  optionalString(value, "styleId", `${path}.styleId`, issues);
  optionalOneOf(value, "effect", `${path}.effect`, issues, TEXT_EFFECT_VALUES);
  optionalOneOf(
    value,
    "emphasisMark",
    `${path}.emphasisMark`,
    issues,
    EMPHASIS_MARK_VALUES,
  );
  optionalColorValue(value, "color", `${path}.color`, issues);
  optionalOneOf(
    value,
    "highlight",
    `${path}.highlight`,
    issues,
    HIGHLIGHT_COLOR_VALUES,
  );
  optionalShading(value, "shading", `${path}.shading`, issues);

  const underline = value["underline"];
  if (underline !== undefined && underline !== null) {
    if (!isRecord(underline)) {
      issues.push({
        path: `${path}.underline`,
        message: "Expected an object.",
      });
    } else {
      requiredOneOf(
        underline,
        "style",
        `${path}.underline.style`,
        issues,
        UNDERLINE_STYLE_VALUES,
      );
      optionalColorValue(underline, "color", `${path}.underline.color`, issues);
    }
  }

  const fontFamily = value["fontFamily"];
  if (fontFamily !== undefined && fontFamily !== null) {
    if (!isRecord(fontFamily)) {
      issues.push({
        path: `${path}.fontFamily`,
        message: "Expected an object.",
      });
    } else {
      for (const key of ["ascii", "hAnsi", "eastAsia", "cs"] as const) {
        optionalString(fontFamily, key, `${path}.fontFamily.${key}`, issues);
      }
      optionalOneOf(
        fontFamily,
        "hint",
        `${path}.fontFamily.hint`,
        issues,
        FONT_HINT_VALUES,
      );
      for (const key of [
        "asciiTheme",
        "hAnsiTheme",
        "eastAsiaTheme",
        "csTheme",
      ] as const) {
        optionalOneOf(
          fontFamily,
          key,
          `${path}.fontFamily.${key}`,
          issues,
          FONT_THEME_VALUES,
        );
      }
    }
  }

  const language = value["language"];
  if (language !== undefined && language !== null) {
    if (!isRecord(language)) {
      issues.push({ path: `${path}.language`, message: "Expected an object." });
    } else {
      for (const key of ["val", "eastAsia", "bidi"] as const) {
        optionalString(language, key, `${path}.language.${key}`, issues);
      }
    }
  }
};

const optionalInsetMap = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  optionalNumber(value, "top", `${path}.top`, issues);
  optionalNumber(value, "bottom", `${path}.bottom`, issues);
  optionalNumber(value, "left", `${path}.left`, issues);
  optionalNumber(value, "right", `${path}.right`, issues);
};

const optionalSectionProperties = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  for (const numberKey of [
    "pageWidth",
    "pageHeight",
    "marginTop",
    "marginBottom",
    "marginLeft",
    "marginRight",
    "headerDistance",
    "footerDistance",
    "gutter",
    "columnCount",
    "columnSpace",
  ]) {
    optionalNumber(value, numberKey, `${path}.${numberKey}`, issues);
  }
  optionalOneOf(
    value,
    "orientation",
    `${path}.orientation`,
    issues,
    SECTION_ORIENTATIONS,
  );
  optionalOneOf(
    value,
    "sectionStart",
    `${path}.sectionStart`,
    issues,
    SECTION_START_TYPES,
  );
  optionalOneOf(
    value,
    "verticalAlign",
    `${path}.verticalAlign`,
    issues,
    SECTION_VERTICAL_ALIGNMENTS,
  );
  optionalBoolean(value, "equalWidth", `${path}.equalWidth`, issues);
  optionalBoolean(value, "separator", `${path}.separator`, issues);
  optionalBoolean(value, "bidi", `${path}.bidi`, issues);
  optionalBoolean(value, "titlePg", `${path}.titlePg`, issues);
  optionalBoolean(
    value,
    "evenAndOddHeaders",
    `${path}.evenAndOddHeaders`,
    issues,
  );
};

const optionalPropertyChanges = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
  allowedTypes: readonly string[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!Array.isArray(value)) {
    issues.push({ path, message: "Expected an array." });
    return;
  }

  for (const [index, item] of value.entries()) {
    const itemPath = `${path}[${index}]`;
    if (!isRecord(item)) {
      issues.push({ path: itemPath, message: "Expected an object." });
      continue;
    }
    requiredOneOf(item, "type", `${itemPath}.type`, issues, allowedTypes);
    validatePropertyChangeInfo(item["info"], `${itemPath}.info`, issues);
    let validateFormatting:
      | ((
          value: Record<string, unknown>,
          path: string,
          issues: ProseMirrorAttrIssue[],
        ) => void)
      | undefined;
    if (allowedTypes.includes("paragraphPropertyChange")) {
      validateFormatting = validateParagraphFormatting;
    } else if (allowedTypes.includes("runPropertyChange")) {
      validateFormatting = validateTextFormatting;
    }
    if (validateFormatting) {
      optionalNestedRecord(
        item,
        "previousFormatting",
        `${itemPath}.previousFormatting`,
        issues,
        validateFormatting,
      );
      optionalNestedRecord(
        item,
        "currentFormatting",
        `${itemPath}.currentFormatting`,
        issues,
        validateFormatting,
      );
    } else {
      optionalRecord(
        item,
        "previousFormatting",
        `${itemPath}.previousFormatting`,
        issues,
      );
      optionalRecord(
        item,
        "currentFormatting",
        `${itemPath}.currentFormatting`,
        issues,
      );
    }
  }
};

const optionalNestedRecord = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
  validate: (
    value: Record<string, unknown>,
    path: string,
    issues: ProseMirrorAttrIssue[],
  ) => void,
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  validate(value, path, issues);
};

const optionalWordArt = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) return;
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  optionalString(value, "preset", `${path}.preset`, issues);
  optionalBoolean(value, "fromWordArt", `${path}.fromWordArt`, issues);
  const adjustments = value["adjustments"];
  if (adjustments === undefined || adjustments === null) return;
  if (!Array.isArray(adjustments)) {
    issues.push({ path: `${path}.adjustments`, message: "Expected an array." });
    return;
  }
  for (const [index, adjustment] of adjustments.entries()) {
    const adjustmentPath = `${path}.adjustments[${index}]`;
    if (!isRecord(adjustment)) {
      issues.push({ path: adjustmentPath, message: "Expected an object." });
      continue;
    }
    optionalString(adjustment, "name", `${adjustmentPath}.name`, issues);
    optionalString(adjustment, "formula", `${adjustmentPath}.formula`, issues);
  }
};

const PARAGRAPH_FORMATTING_BOOLEAN_KEYS = [
  "bidi",
  "kinsoku",
  "autoSpaceDE",
  "autoSpaceDN",
  "overflowPunctuation",
  "suppressAutoHyphens",
  "suppressLineNumbers",
  "snapToGrid",
  "beforeAutospacing",
  "afterAutospacing",
  "hangingIndent",
  "keepNext",
  "keepLines",
  "widowControl",
  "pageBreakBefore",
  "contextualSpacing",
  "runInWithNext",
] as const satisfies readonly RecordField<ParagraphFormatting>[];

const PARAGRAPH_FORMATTING_NUMBER_KEYS = [
  "spaceBefore",
  "spaceAfter",
  "lineSpacing",
  "indentLeft",
  "indentRight",
  "indentFirstLine",
] as const satisfies readonly RecordField<ParagraphFormatting>[];

type ValidatedParagraphFormattingKey =
  | (typeof PARAGRAPH_FORMATTING_BOOLEAN_KEYS)[number]
  | (typeof PARAGRAPH_FORMATTING_NUMBER_KEYS)[number]
  | "alignment"
  | "lineSpacingRule"
  | "outlineLevel"
  | "styleId"
  | "numPr"
  | "numPrFromStyle"
  | "numberingStyleIndentOverrides"
  | "numberingChangeXml"
  | "numberingInsertionXml"
  | "spacingExplicit"
  | "borders"
  | "shading"
  | "tabs"
  | "runProperties"
  | "frame"
  | "preserved"
  | "indentPreservedAttributes"
  | "spacingPreservedAttributes";

const paragraphFormattingValidationIsTotal: Record<
  Exclude<RecordField<ParagraphFormatting>, ValidatedParagraphFormattingKey>,
  never
> = {};
void paragraphFormattingValidationIsTotal;

const validateParagraphFormatting = (
  value: Record<string, unknown>,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  optionalOneOf(
    value,
    "alignment",
    `${path}.alignment`,
    issues,
    PARAGRAPH_ALIGNMENT_VALUES,
  );
  for (const key of PARAGRAPH_FORMATTING_BOOLEAN_KEYS) {
    optionalBoolean(value, key, `${path}.${key}`, issues);
  }
  optionalLineSpacingProvenance(
    value,
    "lineSpacingExplicit",
    `${path}.lineSpacingExplicit`,
    issues,
  );
  for (const key of [
    "listIsBullet",
    "listIsLegal",
    "listMarkerHidden",
    "listMarkerAllCaps",
  ] as const) {
    optionalBoolean(value, key, `${path}.${key}`, issues);
  }
  for (const key of PARAGRAPH_FORMATTING_NUMBER_KEYS) {
    optionalNumber(value, key, `${path}.${key}`, issues);
  }
  optionalOutlineLevel(value, "outlineLevel", `${path}.outlineLevel`, issues);
  for (const key of [
    "listImplicitChildLevelAdvances",
    "listMarkerSecondSlotOffsetTwips",
    "listAbstractNumId",
    "listStartOverride",
  ] as const) {
    optionalNumber(value, key, `${path}.${key}`, issues);
  }
  optionalOneOf(
    value,
    "lineSpacingRule",
    `${path}.lineSpacingRule`,
    issues,
    LINE_SPACING_RULE_VALUES,
  );
  optionalString(value, "styleId", `${path}.styleId`, issues);
  optionalString(
    value,
    "numberingChangeXml",
    `${path}.numberingChangeXml`,
    issues,
  );
  optionalString(
    value,
    "numberingInsertionXml",
    `${path}.numberingInsertionXml`,
    issues,
  );
  optionalOneOf(
    value,
    "listNumFmt",
    `${path}.listNumFmt`,
    issues,
    COUNTER_FORMAT_VALUES,
  );
  optionalString(value, "listMarker", `${path}.listMarker`, issues);
  optionalString(
    value,
    "listMarkerTemplate",
    `${path}.listMarkerTemplate`,
    issues,
  );
  optionalString(
    value,
    "listFoldedMarkerSuffix",
    `${path}.listFoldedMarkerSuffix`,
    issues,
  );
  optionalTextFormatting(
    value,
    "listMarkerFormatting",
    `${path}.listMarkerFormatting`,
    issues,
  );
  optionalOneOf(
    value,
    "listMarkerAlignment",
    `${path}.listMarkerAlignment`,
    issues,
    ["left", "center", "right"],
  );
  optionalOneOf(value, "listMarkerSuffix", `${path}.listMarkerSuffix`, issues, [
    "tab",
    "space",
    "nothing",
  ]);
  optionalOneOfArray(
    value,
    "listLevelNumFmts",
    `${path}.listLevelNumFmts`,
    issues,
    COUNTER_FORMAT_VALUES,
  );
  optionalNumberArray(
    value,
    "listLevelStarts",
    `${path}.listLevelStarts`,
    issues,
  );
  optionalTabStops(value, "listLevelTabs", `${path}.listLevelTabs`, issues);
  optionalAutospacingBase(value, `${path}._autospacingBase`, issues);
  for (const key of ["numPr", "numPrFromStyle"] as const) {
    optionalParagraphNumbering(value, key, `${path}.${key}`, issues);
  }
  const indentOverrides = value["numberingStyleIndentOverrides"];
  if (
    indentOverrides !== undefined &&
    (!isRecord(indentOverrides) ||
      typeof indentOverrides["left"] !== "boolean" ||
      typeof indentOverrides["firstLine"] !== "boolean")
  ) {
    issues.push({
      path: `${path}.numberingStyleIndentOverrides`,
      message: "Expected indent override flags.",
    });
  }
  const direction = value["direction"];
  if (
    direction !== undefined &&
    direction !== null &&
    !isParagraphDirection(direction)
  ) {
    issues.push({
      path: `${path}.direction`,
      message: "Expected a ParagraphDirection.",
    });
  }

  for (const key of [
    "spacingExplicit",
    "spacingFromDocDefaults",
    "spacingFromImplicitDefaultStyle",
  ] as const) {
    const nested = value[key];
    if (nested === undefined || nested === null) {
      continue;
    }
    if (!isRecord(nested)) {
      issues.push({ path: `${path}.${key}`, message: "Expected an object." });
      continue;
    }
    optionalBoolean(nested, "before", `${path}.${key}.before`, issues);
    optionalBoolean(nested, "after", `${path}.${key}.after`, issues);
  }

  optionalBorderMap(value, "borders", `${path}.borders`, issues, [
    "top",
    "bottom",
    "left",
    "right",
    "between",
    "bar",
  ]);
  optionalShading(value, "shading", `${path}.shading`, issues);
  optionalTabStops(value, "tabs", `${path}.tabs`, issues);
  optionalPreservedMarkup(value, "preserved", `${path}.preserved`, issues);
  for (const key of [
    "indentPreservedAttributes",
    "spacingPreservedAttributes",
  ] as const) {
    optionalPreservedAttributes(value, key, `${path}.${key}`, issues);
  }
  optionalNestedRecord(
    value,
    "runProperties",
    `${path}.runProperties`,
    issues,
    validateTextFormatting,
  );

  const frame = value["frame"];
  if (frame !== undefined && frame !== null) {
    if (!isRecord(frame)) {
      issues.push({ path: `${path}.frame`, message: "Expected an object." });
    } else {
      optionalOneOf(frame, "dropCap", `${path}.frame.dropCap`, issues, [
        "none",
        "drop",
        "margin",
      ]);
      optionalOneOf(frame, "hAnchor", `${path}.frame.hAnchor`, issues, [
        "text",
        "margin",
        "page",
      ]);
      optionalOneOf(frame, "vAnchor", `${path}.frame.vAnchor`, issues, [
        "text",
        "margin",
        "page",
      ]);
      optionalOneOf(frame, "xAlign", `${path}.frame.xAlign`, issues, [
        "left",
        "center",
        "right",
        "inside",
        "outside",
      ]);
      optionalOneOf(frame, "yAlign", `${path}.frame.yAlign`, issues, [
        "top",
        "center",
        "bottom",
        "inside",
        "outside",
        "inline",
      ]);
      optionalOneOf(frame, "wrap", `${path}.frame.wrap`, issues, [
        "around",
        "auto",
        "none",
        "notBeside",
        "through",
        "tight",
      ]);
      for (const key of [
        "lines",
        "width",
        "height",
        "hSpace",
        "vSpace",
        "x",
        "y",
      ] as const) {
        optionalNumber(frame, key, `${path}.frame.${key}`, issues);
      }
      optionalPreservedAttributes(
        frame,
        "preservedAttributes",
        `${path}.frame.preservedAttributes`,
        issues,
      );
    }
  }
};

const validatePropertyChangeInfo = (
  value: unknown,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  requiredNumber(value, "id", `${path}.id`, issues);
  requiredString(value, "author", `${path}.author`, issues);
  optionalString(value, "date", `${path}.date`, issues);
  const utcDate = value["utcDate"];
  if (utcDate !== undefined) {
    if (!isRecord(utcDate)) {
      issues.push({ path: `${path}.utcDate`, message: "Expected an object." });
    } else {
      requiredString(utcDate, "attribute", `${path}.utcDate.attribute`, issues);
      requiredString(utcDate, "value", `${path}.utcDate.value`, issues);
    }
  }
  optionalString(value, "rsid", `${path}.rsid`, issues);
  optionalOneOf(
    value,
    "provenance",
    `${path}.provenance`,
    issues,
    TRACKED_CHANGE_PROVENANCE_VALUES,
  );
  optionalString(value, "suggestionId", `${path}.suggestionId`, issues);
};

/**
 * The authored-EMU carrier: a sparse record of finite numbers keyed by the
 * pixel attribute each one was projected into. The keys are the node's own, so
 * they are checked against the list the caller passes rather than a shared one.
 */
const optionalAuthoredEmu = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
  allowed: readonly string[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }

  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  for (const name of Object.keys(value)) {
    if (!allowed.includes(name)) {
      issues.push({
        path: `${path}.${name}`,
        message: "Not a pixel attribute of this node.",
      });
      continue;
    }
    optionalNumber(value, name, `${path}.${name}`, issues);
  }
};

const WRAP_DISTANCE_ATTRS = [
  "distTop",
  "distBottom",
  "distLeft",
  "distRight",
] as const;

/** The inset keys the model names them by, which the slot records are keyed on. */
const WRAP_DISTANCE_MODEL_KEYS = ["distT", "distB", "distL", "distR"] as const;

/** The `wp:effectExtent` sides the model names them by, keyed as the slots are. */
const EFFECT_EXTENT_MODEL_KEYS = ["top", "right", "bottom", "left"] as const;

const TEXT_BOX_MARGIN_ATTRS = [
  "marginTop",
  "marginBottom",
  "marginLeft",
  "marginRight",
] as const;

const IMAGE_AUTHORED_EMU_ATTRS = [
  "width",
  "height",
  "borderWidth",
  ...WRAP_DISTANCE_ATTRS,
];
const SHAPE_AUTHORED_EMU_ATTRS = [
  "width",
  "height",
  "outlineWidth",
  ...WRAP_DISTANCE_ATTRS,
];
const TEXT_BOX_AUTHORED_EMU_ATTRS = [
  ...SHAPE_AUTHORED_EMU_ATTRS,
  ...TEXT_BOX_MARGIN_ATTRS,
];

const optionalImageFrameLocks = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }

  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  for (const lock of GRAPHIC_FRAME_LOCK_KEYS) {
    optionalBoolean(value, lock, `${path}.${lock}`, issues);
  }
};

/**
 * `wp:anchor`'s own attributes, carried through the editor as one record.
 *
 * The walk is over {@link DRAWING_ANCHOR_FLAG_KEYS}, which the serializer's own
 * total map produces, so a flag added to the model is validated here without a
 * second list to keep in step.
 */
const optionalDrawingAnchor = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }

  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  for (const flag of DRAWING_ANCHOR_FLAG_KEYS) {
    optionalBoolean(value, flag, `${path}.${flag}`, issues);
  }
  optionalNumber(value, "relativeHeight", `${path}.relativeHeight`, issues);

  const simplePosition = value["simplePosition"];
  if (simplePosition === undefined || simplePosition === null) {
    return;
  }
  if (!isRecord(simplePosition)) {
    issues.push({
      path: `${path}.simplePosition`,
      message: "Expected an object.",
    });
    return;
  }
  optionalNumber(simplePosition, "x", `${path}.simplePosition.x`, issues);
  optionalNumber(simplePosition, "y", `${path}.simplePosition.y`, issues);
};

/** The EMU insets one of the two elements that can carry them stated. */
const readWrapDistances = (
  slots: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = slots[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  for (const inset of WRAP_DISTANCE_MODEL_KEYS) {
    optionalNumber(value, inset, `${path}.${inset}`, issues);
  }
};

/**
 * Which element stated each wrap inset, carried so a rebuild writes it back
 * there. The insets themselves reach the editor twice over — in pixels, and in
 * EMU on the authored carrier — and neither says which element they came from.
 */
const optionalWrapDistanceSlots = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  readWrapDistances(value, "drawing", `${path}.drawing`, issues);
  readWrapDistances(value, "wrapChild", `${path}.wrapChild`, issues);
};

/** The EMU sides one of the two elements that can carry a reservation stated. */
const readEffectExtent = (
  slots: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = slots[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  for (const side of EFFECT_EXTENT_MODEL_KEYS) {
    optionalNumber(value, side, `${path}.${side}`, issues);
  }
};

/**
 * Which element stated a `wp:effectExtent`, carried so a rebuild writes each
 * back there. The drawing's reaches the editor a second time as `padding*`;
 * the wrap child's has no other carrier at all.
 */
const optionalEffectExtentSlots = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  readEffectExtent(value, "drawing", `${path}.drawing`, issues);
  readEffectExtent(value, "wrapChild", `${path}.wrapChild`, issues);
};

/** A `CT_Point2D` on a wrap polygon: both coordinates, in the path's own units. */
const readWrapPolygonPoint = (
  value: unknown,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  requiredNumber(value, "x", `${path}.x`, issues);
  requiredNumber(value, "y", `${path}.y`, issues);
};

/** `wp:wrapPolygon` as authored, in the path's own units rather than EMU. */
const optionalWrapPolygon = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  optionalBoolean(value, "edited", `${path}.edited`, issues);
  readWrapPolygonPoint(value["start"], `${path}.start`, issues);

  const lineTo = value["lineTo"];
  if (!Array.isArray(lineTo)) {
    issues.push({ path: `${path}.lineTo`, message: "Expected an array." });
    return;
  }
  lineTo.forEach((point, index) => {
    readWrapPolygonPoint(point, `${path}.lineTo[${index}]`, issues);
  });
};

/** A text box's gradient fill: the model's `ShapeFill`, and only its gradient arm. */
const optionalGradientFill = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  if (value["type"] !== "gradient") {
    issues.push({ path: `${path}.type`, message: 'Expected "gradient".' });
  }
  optionalString(value, "rawXml", `${path}.rawXml`, issues);
  const gradient = value["gradient"];
  if (!isRecord(gradient)) {
    issues.push({ path: `${path}.gradient`, message: "Expected an object." });
    return;
  }
  optionalOneOf(
    gradient,
    "type",
    `${path}.gradient.type`,
    issues,
    SHAPE_GRADIENT_TYPES,
  );
  optionalNumber(gradient, "angle", `${path}.gradient.angle`, issues);
  optionalBoolean(gradient, "scaled", `${path}.gradient.scaled`, issues);
  const stops = gradient["stops"];
  if (!Array.isArray(stops)) {
    issues.push({
      path: `${path}.gradient.stops`,
      message: "Expected an array.",
    });
    return;
  }
  stops.forEach((stop, index) => {
    const stopPath = `${path}.gradient.stops[${index}]`;
    if (!isRecord(stop)) {
      issues.push({
        path: stopPath,
        message: "Expected a gradient stop object.",
      });
      return;
    }
    if (typeof stop["position"] !== "number") {
      issues.push({
        path: `${stopPath}.position`,
        message: "Expected a number.",
      });
    }
    optionalColorValue(stop, "color", `${stopPath}.color`, issues);
  });
};

/** Where a text box sits inside a DrawingML group: its element path and two fingerprints. */
/** The `path` and `text` of a text box read out of a group drawing. */
const liftedGroupTextBoxIssues = (
  value: Record<string, unknown>,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const childPath = value["path"];
  if (
    !Array.isArray(childPath) ||
    childPath.length === 0 ||
    !childPath.every((index) => Number.isInteger(index) && index >= 0)
  ) {
    issues.push({
      path: `${path}.path`,
      message: "Expected a non-empty array of indices.",
    });
  }
  requiredString(value, "text", `${path}.text`, issues);
};

const optionalDrawingGroupChild = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  liftedGroupTextBoxIssues(value, path, issues);
  requiredString(value, "content", `${path}.content`, issues);
};

const optionalLiftedGroupTextBoxes = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!Array.isArray(value) || value.length === 0) {
    issues.push({ path, message: "Expected a non-empty array." });
    return;
  }
  for (const [index, box] of value.entries()) {
    if (isRecord(box))
      liftedGroupTextBoxIssues(box, `${path}.${index}`, issues);
    else
      issues.push({ path: `${path}.${index}`, message: "Expected an object." });
  }
};

/** `a:hlinkClick` as captured: its own bytes, plus the target it named. */
const optionalDocPrLink = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }
  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }
  requiredString(value, "xml", `${path}.xml`, issues);
  optionalString(value, "rId", `${path}.rId`, issues);
};

const optionalImagePosition = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }

  if (!isRecord(value)) {
    issues.push({ path, message: "Expected an object." });
    return;
  }

  validateImagePositionAxis(value, {
    key: "horizontal",
    path,
    relativeTo: IMAGE_HORIZONTAL_RELATIVE_TO_VALUES,
    align: IMAGE_HORIZONTAL_ALIGNMENT_VALUES,
    issues,
  });
  validateImagePositionAxis(value, {
    key: "vertical",
    path,
    relativeTo: IMAGE_VERTICAL_RELATIVE_TO_VALUES,
    align: IMAGE_VERTICAL_ALIGNMENT_VALUES,
    issues,
  });
};

type ImagePositionAxisValidation = {
  key: "horizontal" | "vertical";
  path: string;
  relativeTo: readonly string[];
  align: readonly string[];
  issues: ProseMirrorAttrIssue[];
};

const validateImagePositionAxis = (
  attrs: Record<string, unknown>,
  options: ImagePositionAxisValidation,
): void => {
  const value = attrs[options.key];
  if (value === undefined || value === null) {
    return;
  }

  const path = `${options.path}.${options.key}`;
  if (!isRecord(value)) {
    options.issues.push({ path, message: "Expected an object." });
    return;
  }

  optionalOneOf(
    value,
    "relativeTo",
    `${path}.relativeTo`,
    options.issues,
    options.relativeTo,
  );
  optionalNumber(value, "posOffset", `${path}.posOffset`, options.issues);
  optionalOneOf(value, "align", `${path}.align`, options.issues, options.align);
};

type OptionalNumberArrayOptions = {
  allowNull?: boolean;
};

const optionalNumberArray = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
  options: OptionalNumberArrayOptions = {},
): void => {
  const value = attrs[key];
  if (value === null && options.allowNull === true) {
    return;
  }

  if (value === undefined || value === null) {
    return;
  }

  if (!Array.isArray(value)) {
    issues.push({ path, message: "Expected an array of numbers." });
    return;
  }

  for (const [index, item] of value.entries()) {
    if (typeof item !== "number") {
      issues.push({
        path: `${path}[${index}]`,
        message: "Expected a number.",
      });
    }
  }
};

const optionalStringArray = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }

  if (!Array.isArray(value)) {
    issues.push({ path, message: "Expected an array of strings." });
    return;
  }

  for (const [index, item] of value.entries()) {
    if (typeof item !== "string") {
      issues.push({
        path: `${path}[${index}]`,
        message: "Expected a string.",
      });
    }
  }
};

const optionalOneOfArray = (
  attrs: Record<string, unknown>,
  key: string,
  path: string,
  issues: ProseMirrorAttrIssue[],
  allowed: readonly string[],
): void => {
  const value = attrs[key];
  if (value === undefined || value === null) {
    return;
  }

  if (!Array.isArray(value)) {
    issues.push({ path, message: "Expected an array." });
    return;
  }

  for (const [index, item] of value.entries()) {
    if (typeof item !== "string" || !allowed.includes(item)) {
      issues.push({
        path: `${path}[${index}]`,
        message: `Expected one of ${allowed.join(", ")}.`,
      });
    }
  }
};

const validateNonNegativeInteger = (
  value: unknown,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  if (value === undefined || value === null) {
    return;
  }

  if (typeof value !== "number") {
    issues.push({ path, message: "Expected a number." });
    return;
  }

  if (!Number.isSafeInteger(value) || value < 0) {
    issues.push({ path, message: "Expected a non-negative integer." });
  }
};

const validateNonNegativeSafeInteger = (
  value: unknown,
  path: string,
  issues: ProseMirrorAttrIssue[],
): void => {
  if (typeof value !== "number" || !Number.isSafeInteger(value) || value < 0) {
    issues.push({ path, message: "Expected a non-negative safe integer." });
  }
};

const optionalBookmarkArray = (
  value: unknown,
  issues: ProseMirrorAttrIssue[],
): void => {
  if (value === undefined || value === null) {
    return;
  }

  if (!Array.isArray(value)) {
    issues.push({
      path: "paragraph.attrs.bookmarks",
      message: "Expected an array of bookmarks.",
    });
    return;
  }

  for (const [index, bookmark] of value.entries()) {
    if (!bookmark || typeof bookmark !== "object" || Array.isArray(bookmark)) {
      issues.push({
        path: `paragraph.attrs.bookmarks[${index}]`,
        message: "Expected a bookmark object.",
      });
      continue;
    }

    const attrs = bookmark as Record<string, unknown>;
    if (typeof attrs["id"] !== "number") {
      issues.push({
        path: `paragraph.attrs.bookmarks[${index}].id`,
        message: "Expected a number.",
      });
    }
    if (typeof attrs["name"] !== "string") {
      issues.push({
        path: `paragraph.attrs.bookmarks[${index}].name`,
        message: "Expected a string.",
      });
    }
  }
};

const optionalEmptyHyperlinkArray = (
  value: unknown,
  issues: ProseMirrorAttrIssue[],
): void => {
  if (value === undefined || value === null) {
    return;
  }

  if (!Array.isArray(value)) {
    issues.push({
      path: "paragraph.attrs._emptyHyperlinks",
      message: "Expected an array of empty hyperlinks.",
    });
    return;
  }

  for (const [index, item] of value.entries()) {
    const itemPath = `paragraph.attrs._emptyHyperlinks[${index}]`;
    if (!isRecord(item)) {
      issues.push({ path: itemPath, message: "Expected an object." });
      continue;
    }
    validateNonNegativeInteger(item["offset"], `${itemPath}.offset`, issues);
    optionalString(item, "href", `${itemPath}.href`, issues);
    optionalString(item, "anchor", `${itemPath}.anchor`, issues);
    optionalString(item, "tooltip", `${itemPath}.tooltip`, issues);
    optionalString(item, "rId", `${itemPath}.rId`, issues);
    optionalString(item, "target", `${itemPath}.target`, issues);
    optionalBoolean(item, "history", `${itemPath}.history`, issues);
    optionalString(item, "docLocation", `${itemPath}.docLocation`, issues);
    const wrapperStacks = item["_docxEmptyWrapperStacks"];
    if (wrapperStacks === undefined || wrapperStacks === null) {
      continue;
    }
    if (!Array.isArray(wrapperStacks)) {
      issues.push({
        path: `${itemPath}._docxEmptyWrapperStacks`,
        message: "Expected an array of inline wrapper stacks.",
      });
      continue;
    }
    if (
      !isWithinPreservedMarkupBudget(
        emptyHyperlinkWrapperProperties(wrapperStacks),
      )
    ) {
      issues.push({
        path: `${itemPath}._docxEmptyWrapperStacks`,
        message:
          "Empty inline wrapper stacks exceed their aggregate resource budget.",
      });
      continue;
    }
    for (const [stackIndex, stack] of wrapperStacks.entries()) {
      validateInlineWrapperStack(
        stack,
        `${itemPath}._docxEmptyWrapperStacks[${stackIndex}]`,
        issues,
      );
    }
  }
};
