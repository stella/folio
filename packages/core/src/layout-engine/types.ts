/**
 * Layout Engine Types
 *
 * Core types for the paginated layout engine.
 * Converts document blocks + measurements into positioned fragments on pages.
 */

import type {
  ImagePosition,
  ImageWrap,
  InlineWrapper,
  NumberFormat,
  OutlineLevel,
  ParagraphNumberingOverride,
  PresetLineDashVal,
  PreviewDescriptor,
  SdtProperties,
  SdtType,
  SectionStart,
  ShapeGeometryAdjustment,
  ShapeTextBody,
  ShapeType,
  TableCellFormatting,
  TableWidthType,
  UnderlineStyle,
  VerticalAlign,
} from "@stll/docx-core/model";

import type { DocumentFontFacts } from "../fonts/documentFontFacts";
import type { OutlineStyleAttr } from "../types/documentEnumValues";
import type { NoteStoryKey } from "../types/editor-story";
import type { MathLayoutNode } from "../types/mathLayout";
import { readTableWidthKind } from "../types/tableWidthKind";
import { isFloatingWrapType, isWrapNone } from "../types/wrap";
import type { CssBorderStyle } from "../utils/borderCss";
import { MAX_PAGE_DIMENSION_TWIPS, twipsToPixels } from "../utils/units";
import type {
  AutomaticTextSpacingPolicy,
  TableFragmentOpening,
} from "./measure/measureTypes";

/**
 * Unique identifier for a block in the document.
 * Format: typically `${index}-${type}` or just the block index.
 */
export type BlockId = string | number;

// =============================================================================
// FLOW BLOCKS - Input to layout engine
// =============================================================================

/**
 * Common run formatting properties applied to text runs.
 */
export type RunFormatting = {
  automaticTextSpacing?: AutomaticTextSpacingPolicy;
  /** Embedded families owned by this editor, never ambient process state. */
  embeddedFontFamilyMap?: ReadonlyMap<string, string>;
  /** Authored font-table facts owned by this document. */
  documentFontFacts?: DocumentFontFacts;
  bold?: boolean;
  italic?: boolean;
  /**
   * `w:u`: `true` for a plain underline, or the authored `ST_Underline` member
   * and colour. The style is the model's union, not a CSS
   * `text-decoration-style`: the painter translates it.
   */
  underline?: boolean | { style?: UnderlineStyle; color?: string };
  strike?: boolean;
  color?: string;
  textColorSource?: "direct" | "paragraphDefault";
  // Cannot tighten to NonNullable<TextFormatting["highlight"]> (the OOXML
  // named-color union). The bridge stores a *resolved CSS* color here via
  // `resolveHighlightToCss` (named color → hex, or raw `#hex`), so values like
  // `#FFFF00` are not union members. Either keep a separate CSS field or move
  // resolution to the painter before this can become the named-color union.
  highlight?: string;
  /**
   * Run-level shading (w:shd) used as a background, stored as a *resolved CSS*
   * color (like `highlight`). Painted only when there is no `highlight` (an
   * explicit highlight wins). eigenpal #722 (#712).
   */
  shading?: string;
  fontFamily?: string;
  /** OOXML `w:altName` fallback for `fontFamily`, used only when the primary face is absent. */
  alternateFontFamily?: string;
  /** Resolved `w:hAnsi` face for non-ASCII western text and unhinted punctuation. */
  hAnsiFontFamily?: string;
  /** OOXML `w:altName` fallback for `hAnsiFontFamily`. */
  hAnsiAlternateFontFamily?: string;
  /**
   * Resolved East-Asian font (`w:eastAsia` / `eastAsiaTheme`). CJK code points
   * in this run measure and paint with this font; non-CJK keeps `fontFamily`
   * (ascii/hAnsi). Both the measurer and the painter segment identically (see
   * `segmentByScript`) so wrapping stays correct. Absent means CJK falls back
   * to `fontFamily`.
   */
  eastAsiaFontFamily?: string;
  /** OOXML alternate-name fallback for `eastAsiaFontFamily`. */
  eastAsiaAlternateFontFamily?: string;
  /**
   * `w:rFonts/@w:hint="eastAsia"`: the symbols and punctuation shared with East
   * Asian text also take `eastAsiaFontFamily` (see `isEastAsiaHintCodePoint`).
   */
  eastAsiaHint?: boolean;
  /**
   * Resolved complex-script font (`w:cs` / `cstheme`). Arabic, Hebrew, Indic
   * and South-East Asian code points in this run measure and paint with this
   * font; the rest keeps `fontFamily` (ascii/hAnsi). Mirrors
   * `eastAsiaFontFamily` exactly, including the shared segmentation. Absent
   * means complex-script text falls back to `fontFamily`, which is what Word
   * does NOT do and is why this slot has to reach layout at all.
   */
  complexScriptFontFamily?: string;
  /** OOXML alternate-name fallback for `complexScriptFontFamily`. */
  complexScriptAlternateFontFamily?: string;
  /** Independent complex-script size (`w:szCs`), in points. */
  complexScriptFontSize?: number;
  /** Independent complex-script weight (`w:bCs`). */
  complexScriptBold?: boolean;
  /** Independent complex-script slant (`w:iCs`). */
  complexScriptItalic?: boolean;
  /** Force the complex-script formatting slot for every character (`w:cs`). */
  forceComplexScript?: boolean;
  /** Run language metadata resolved from `w:lang`. */
  language?: { val?: string; eastAsia?: string; bidi?: string };
  fontSize?: number;
  /** The imported deletion already resolved its pre-change style hierarchy. */
  usesHistoricalFormatting?: true;
  letterSpacing?: number;
  superscript?: boolean;
  subscript?: boolean;
  /** Render glyphs as uppercase regardless of source case. */
  allCaps?: boolean;
  /** Render lowercase glyphs as small uppercase. */
  smallCaps?: boolean;
  /** Vertical baseline shift in CSS pixels. */
  positionPx?: number;
  /** Horizontal text scale as a percentage. */
  horizontalScale?: number;
  /** Minimum font size in points at which kerning is enabled. */
  kerningMinPt?: number;
  imprint?: boolean;
  emboss?: boolean;
  textShadow?: boolean;
  textOutline?: boolean;
  emphasisMark?: "dot" | "comma" | "circle" | "underDot";
  /**
   * Hidden run (OOXML w:vanish, §17.3.2.41). Word's print/normal view
   * suppresses it entirely, but the editing view dims it with a dotted
   * underline so the author can navigate to and edit it. The painter
   * mirrors the editing-view treatment so PM cursor traversal works.
   */
  hidden?: boolean;
  /**
   * Per-run right-to-left direction (w:rtl). When true the painter sets
   * `dir="rtl"` on the run span; the browser's bidi algorithm handles
   * reordering. `false` means an explicit override that disables inherited
   * RTL; the painter sets `dir="ltr"` so style/paragraph RTL does not leak in.
   */
  rtl?: boolean;
  /**
   * The bidirectional wrapper (`w:bdo` / `w:dir`) the run was authored inside,
   * when it was inside one. An override switches the bidirectional algorithm
   * off for its content, which is what makes a Latin word inside an `rtl`
   * override read backwards; an embedding opens a level and leaves the
   * algorithm on. `direction` is the wrapper's own `w:val`, absent when the
   * wrapper states none.
   *
   * Distinct from `rtl`, which is the run's own `w:rtl` property: the wrapper
   * is a container the author wrote around the run, not a property of it.
   */
  bidiWrapper?: Omit<
    Extract<InlineWrapper, { kind: "bidi" }>,
    "type" | "kind" | "content"
  >;
  /**
   * Text effect animation hint (w:effect). Word 2013+ no longer animates,
   * but the painter emits `docx-text-effect-<name>` plus `data-effect` so
   * host CSS can opt in.
   */
  textEffect?:
    | "blinkBackground"
    | "lights"
    | "antsBlack"
    | "antsRed"
    | "shimmer"
    | "sparkle";
  /** Hyperlink info if this run is a link */
  hyperlink?: HyperlinkInfo;
  /** Footnote reference ID (if this run contains a footnote reference) */
  footnoteRefId?: number;
  /** Endnote reference ID (if this run contains an endnote reference) */
  endnoteRefId?: number;
  /**
   * Set on a note reference whose sign is the text after it
   * (`w:customMarkFollows`); absent when the reference shows the note's number.
   */
  noteMarkSource?: "custom";
  /** Comment IDs if this run is within a comment range */
  commentIds?: number[];
  /** Whether this run is a tracked insertion */
  isInsertion?: boolean;
  /** Whether this run is a tracked deletion */
  isDeletion?: boolean;
  /** Author of the tracked change */
  changeAuthor?: string;
  /** Date of the tracked change */
  changeDate?: string;
  /** Revision ID of the tracked change (for sidebar matching) */
  changeRevisionId?: number;
  /**
   * Whether this tracked insertion/deletion is an AI-proposed *suggestion*
   * rather than a user change. Suggestions render with the same grammar but a
   * dotted stroke and a dedicated hue; they are stripped from serialized DOCX
   * until accepted.
   */
  isSuggestion?: boolean;
  /** Groups a suggestion's runs for accept/reject and scroll-to. */
  suggestionId?: string;
};

export type ListMarkerFormatting = Pick<
  RunFormatting,
  | "embeddedFontFamilyMap"
  | "documentFontFacts"
  | "fontFamily"
  | "alternateFontFamily"
  | "hAnsiFontFamily"
  | "hAnsiAlternateFontFamily"
  | "eastAsiaFontFamily"
  | "eastAsiaAlternateFontFamily"
  | "complexScriptFontFamily"
  | "complexScriptAlternateFontFamily"
  | "fontSize"
  | "complexScriptFontSize"
  | "bold"
  | "complexScriptBold"
  | "italic"
  | "complexScriptItalic"
  | "rtl"
  | "forceComplexScript"
  | "color"
>;

/**
 * Hyperlink information for a run.
 */
export type HyperlinkInfo = {
  href: string;
  tooltip?: string;
  /**
   * When true, the painter must not apply Word-default link styling
   * (blue + underline) to this run. Set by the bridge for TOC entries —
   * Word renders TOCx hyperlinks in the paragraph's own colour, not in
   * the Hyperlink character style. The PM doc keeps the original marks
   * so copy/paste out of a TOC still carries Hyperlink styling.
   */
  noDefaultStyle?: boolean;
};

/**
 * A text run within a paragraph.
 */
export type TextRun = RunFormatting & {
  kind: "text";
  text: string;
  /** Hyperlink information if this run is a link. */
  hyperlink?: HyperlinkInfo;
  /** Absolute ProseMirror position (inclusive) of first character. */
  pmStart?: number;
  /** Absolute ProseMirror position (exclusive) after last character. */
  pmEnd?: number;
  /**
   * Set when this run is a template fill-preview substitution: the text is
   * the typed value while [pmStart, pmEnd) still addresses the source
   * `{{marker}}` range, so `text.length` may differ from the PM span. The
   * painter adds the preview classes from this (`highlighted` paints the
   * accent chip); pm↔char mappers must use the run's own pm bounds instead
   * of assuming one PM position per character.
   */
  templatePreview?: "highlighted" | "plain";
};

/**
 * A tab character run.
 */
export type TabRun = RunFormatting & {
  kind: "tab";
  width?: number;
  pmStart?: number;
  pmEnd?: number;
};

/**
 * Position data for floating/anchored images.
 */
// OOXML drawing anchors (`ST_RelFromH`/`ST_RelFromV`, `ST_AlignH`/`ST_AlignV`).
// Mirrors the typed `ImagePositionAttrs` (schema/nodes.ts) rather than widening
// to `string`, so band/anchor resolution can switch exhaustively over the
// finite value set. The DOCX parser already narrows raw XML to these unions via
// `narrowEnum`, so no runtime validation is needed here.
export type ImageRunPosition = {
  horizontal?: {
    relativeTo?: NonNullable<ImagePosition["horizontal"]["relativeTo"]>;
    posOffset?: number;
    align?: NonNullable<ImagePosition["horizontal"]["alignment"]>;
  };
  vertical?: {
    relativeTo?: NonNullable<ImagePosition["vertical"]["relativeTo"]>;
    posOffset?: number;
    align?: NonNullable<ImagePosition["vertical"]["alignment"]>;
  };
};

/**
 * A straight line from the top left to the bottom right corner of its box,
 * which the drawing's transform turns and flips. Without a stroke it takes its
 * place and paints nothing.
 */
export type DrawnLine = {
  kind: "line";
  stroke?: {
    /** CSS color. */
    color: string;
    /** In pixels. */
    width: number;
    dash: PresetLineDashVal;
  };
};

/** What a drawing with no image data paints. */
export type DrawnPreview = PreviewDescriptor | DrawnLine;

/**
 * An inline image run.
 */
export type ImageRun = {
  kind: "image";
  src: string;
  /** Set instead of `src` for a drawing with no image data; see {@link ImageBlock.preview}. */
  preview?: DrawnPreview;
  width: number;
  height: number;
  alt?: string;
  /** CSS transform string (rotation, flip) */
  transform?: string;
  /**
   * Opacity in [0, 1] from `<a:alphaModFix amt>`. Undefined or `1` means
   * fully opaque; the painter emits no CSS `opacity` in that case.
   * eigenpal #424 (opacity render pipeline).
   */
  opacity?: number;
  /** DrawingML picture brightness as a signed percentage. */
  brightness?: number;
  /** DrawingML picture contrast as a signed percentage. */
  contrast?: number;
  /** Position for floating/anchored images */
  position?: ImageRunPosition;
  /** Inline picture displacement from the text baseline in CSS pixels. Positive values raise it. */
  baselineOffsetPx?: number;
  /** Whether a table-cell anchor uses the cell as its positioning scope. Undefined defaults true. */
  layoutInCell?: boolean;
  /** Wrap type from DOCX (inline, square, tight, through, topAndBottom, etc.) */
  wrapType?: ImageWrap["type"];
  /** Display mode for CSS rendering */
  displayMode?: "inline" | "block" | "float";
  /** CSS float direction */
  cssFloat?: "left" | "right" | "none";
  /** Wrap distances in pixels */
  distTop?: number;
  distBottom?: number;
  distLeft?: number;
  distRight?: number;
  /** Use the image box as the exact line height for an embedded-object preview. */
  exactLineHeight?: boolean;
  /**
   * wp:srcRect crop fractions in [0, 1]; emit as CSS `clip-path: inset(...)`
   * to match Word's visible region. eigenpal #424 (image-crop subset).
   */
  cropTop?: number;
  cropRight?: number;
  cropBottom?: number;
  cropLeft?: number;
  /** CSS border width in pixels. eigenpal #1096. */
  borderWidth?: number;
  /** CSS border color. eigenpal #1096. */
  borderColor?: string;
  /** CSS border style. eigenpal #1096. */
  borderStyle?: CssBorderStyle;
  /** Whether this picture is itself a tracked insertion (`<w:ins>`). eigenpal #641. */
  isInsertion?: boolean;
  /** Whether this picture is itself a tracked deletion (`<w:del>`). eigenpal #641. */
  isDeletion?: boolean;
  /** Author of the tracked change wrapping the picture. eigenpal #641. */
  changeAuthor?: string;
  /** Date of the tracked change wrapping the picture. eigenpal #641. */
  changeDate?: string;
  /** Revision id of the tracked change wrapping the picture. eigenpal #641. */
  changeRevisionId?: number;
  pmStart?: number;
  pmEnd?: number;
};

/**
 * A line break run. Its formatting sizes the line it ends when nothing else
 * on that line has a height.
 */
export type LineBreakRun = RunFormatting & {
  kind: "lineBreak";
  /** Text-wrapping break clearance (`w:br/@w:clear`, ECMA-376 §17.3.3.1). */
  clear?: "none" | "left" | "right" | "all";
  pmStart?: number;
  pmEnd?: number;
};

/** Zero-width cached page boundary inside a paragraph. */
export type RenderedPageBreakRun = RunFormatting & {
  kind: "renderedPageBreak";
  pmStart?: number;
  pmEnd?: number;
};

/**
 * One piece of an `=` formula field's code (ECMA-376 Part 1, 17.16.3): the
 * formula's own instruction text, or a field nested in that code through
 * `w:fldChar`, which is an operand of the expression.
 */
export type FieldFormulaPart =
  { kind: "text"; text: string } | { kind: "field"; instruction: string };

/**
 * A field run (PAGE, NUMPAGES, etc.) that gets substituted at render time.
 */
export type FieldRun = RunFormatting & {
  kind: "field";
  /** Coarse render category, kept for cache keys and caret-width fast paths. */
  fieldType: "PAGE" | "NUMPAGES" | "DATE" | "TIME" | "OTHER";
  /** Full OOXML field instruction (e.g. `PAGE \* ROMAN`, `PAGEREF _Ref1 \h`)
   *  for live evaluation; falls back to `fieldType` when absent. */
  instruction?: string;
  /** Fallback text if field can't be resolved */
  fallback?: string;
  /**
   * The saved result with its hidden runs (`w:vanish`), set when only some of
   * it is hidden: `fallback` then holds the rest.
   */
  partlyHiddenResult?: string;
  /** Resultless legacy checkbox painted as a square inline object. */
  resultShape?: "checkbox";
  /** Whether OOXML marked this field as locked (`w:fldLock`). */
  fldLock?: boolean;
  /**
   * An `=` field's code in source order, with each nested field kept apart
   * from the formula's own text, so a nested `{ PAGE }` operand is not read
   * as a bookmark named `PAGE`. Absent for every other field.
   */
  formula?: readonly FieldFormulaPart[];
  pmStart?: number;
  pmEnd?: number;
};

/**
 * A native math equation run. The painter converts `ommlXml` to MathML
 * and injects a `<math>` element inline; `plainText` supplies the text fallback.
 *
 * The raw OMML XML lives on the run so the painter can re-convert when
 * markup changes; it is never modified on save (round-trip happens via
 * the document model, not the layout layer).
 */
export type MathRun = RunFormatting & {
  kind: "math";
  /** `inline` = `<m:oMath>`, `block` = `<m:oMathPara>`. */
  display: "inline" | "block";
  /** Raw OMML XML for conversion + round-trip. */
  ommlXml: string;
  /** Plain-text fallback used when MathML rendering is unavailable. */
  plainText: string;
  /** Visible equation structure, when projected from the source markup. */
  mathLayout?: MathLayoutNode | undefined;
  pmStart?: number;
  pmEnd?: number;
};

/**
 * Union of all run types.
 */
export type Run =
  | TextRun
  | TabRun
  | ImageRun
  | LineBreakRun
  | RenderedPageBreakRun
  | FieldRun
  | MathRun;

/**
 * Paragraph spacing configuration.
 */
export type ParagraphSpacing = {
  /** w:doNotUseHTMLParagraphAutoSpacing adds the surviving sides of a paragraph boundary. */
  adjacent?: "add";
  preserveExactBaseline?: true;
  before?: number;
  after?: number;
  line?: number;
  lineUnit?: "px" | "multiplier";
  lineRule?: "auto" | "exact" | "atLeast";
};

/**
 * Paragraph indentation configuration.
 */
export type ParagraphIndent = {
  left?: number;
  right?: number;
  firstLine?: number;
  hanging?: number;
};

/**
 * Tab stop alignment types
 */
export type TabAlignment =
  "start" | "end" | "center" | "decimal" | "bar" | "clear";

/**
 * Tab stop definition
 */
export type TabStop = {
  /** Tab alignment mode */
  val: TabAlignment;
  /** Position in twips from left margin */
  pos: number;
  /** Optional leader character */
  leader?: "none" | "dot" | "hyphen" | "underscore" | "heavy" | "middleDot";
};

/**
 * Border specification for paragraphs.
 */
export type BorderStyle = {
  // A *CSS* `border-style`, not the OOXML `ST_Border` member: the bridge maps
  // `BorderSpec.style` through `cssBorderStyle` before a border reaches the
  // layout engine, and a border that paints nothing arrives as `undefined`
  // rather than as `none`/`nil`. Typing it keeps the two vocabularies apart —
  // a painter cannot ask whether a laid-out border is `"nil"`.
  style?: CssBorderStyle;
  width?: number; // in pixels
  color?: string; // CSS color
  space?: number; // spacing from text in pixels (from w:space, converted from pt)
};

/**
 * Paragraph borders.
 */
export type ParagraphBorders = {
  top?: BorderStyle;
  bottom?: BorderStyle;
  left?: BorderStyle;
  right?: BorderStyle;
  between?: BorderStyle;
  bar?: BorderStyle;
};

/**
 * Whether a paragraph states numbering at all.
 *
 * `null` is the ProseMirror attr's absent state and `undefined` the model's,
 * so both mean the same thing here. It says nothing about what the statement
 * resolves to: a cancellation is a statement, and which arm it is belongs to
 * a `switch`, not to this one.
 *
 * Stated equality has one owner too, and it is
 * {@link sameStatedParagraphNumbering}: the marker tier and the layout tier
 * used to hold byte-identical copies under different names, and an equality
 * that drifts is how a list silently renumbers.
 */
export const isListNumPr = (
  value: ParagraphNumberingOverride | null | undefined,
): value is ParagraphNumberingOverride => value !== undefined && value !== null;

/**
 * Paragraph block attributes.
 */
export type ParagraphAttrs = {
  embeddedFontFamilyMap?: ReadonlyMap<string, string>;
  documentFontFacts?: DocumentFontFacts;
  alignment?: "left" | "center" | "right" | "justify";
  /**
   * `w:jc="distribute"`: a justified paragraph whose final line stretches to
   * both edges like its other lines, instead of staying at the start edge.
   */
  stretchesFinalLine?: true;
  /** Document-generation policy for justified line fitting. */
  justificationCompatibility?: { type: "legacy" };
  /** East Asian first/last-character restrictions (`w:kinsoku`). */
  kinsoku?: boolean;
  autoSpaceDE?: boolean;
  autoSpaceDN?: boolean;
  /** Hanging punctuation (`w:overflowPunct`); defaults to enabled when omitted. */
  overflowPunctuation?: boolean;
  defaultEastAsiaFontFamily?: string;
  /** Exempt this paragraph from document automatic hyphenation. */
  suppressAutoHyphens?: boolean;
  /** Document-wide automatic hyphenation controls retained for line layout. */
  automaticHyphenation?: {
    enabled: true;
    doNotHyphenateCaps?: boolean;
    consecutiveLineLimit?: number;
    /** Maximum tolerated line-end whitespace before hyphenation, in twips. */
    hyphenationZoneTwips?: number;
  };
  /** Document-wide custom line-edge characters and compatibility behavior. */
  lineBreakRules?: {
    noLineBreaksBefore?: { language?: string; characters: string };
    noLineBreaksAfter?: { language?: string; characters: string };
    useLegacyEthiopicAmharicRules?: boolean;
    /**
     * What offers no line break beside a no-break space, by
     * `compatibilityMode` (see `noBreakSpaceJoins.ts`): `spaces` from mode 14
     * on, hyphens and dashes before it too from mode 15 on.
     */
    noBreakSpaceJoins?: "spaces" | "spacesAndDashes";
  };
  /** The stated OOXML outline level (`w:outlineLvl`), heading or body text. */
  outlineLevel?: OutlineLevel;
  spacing?: ParagraphSpacing;
  /** Whether this paragraph participates in the active section line grid. */
  snapToGrid?: boolean;
  /** Active section line pitch in pixels; present only on top-level body paragraphs. */
  documentGridLinePitch?: number;
  /** Spacing sides resolved from OOXML automatic paragraph spacing. */
  automaticSpacing?: { before?: boolean; after?: boolean };
  /**
   * Tracks which `spacing` sides came from inline (`<w:pPr><w:spacing>`)
   * formatting versus inherited via paragraph style. Word collapses
   * style-inherited spacing on empty paragraphs (only direct formatting
   * survives), so the layout engine consults this flag in
   * `getSpacingBefore`/`getSpacingAfter`. Both sides default to false (style
   * inheritance assumed) when the field is absent.
   */
  spacingExplicit?: { before?: boolean; after?: boolean };
  /**
   * Whether an empty paragraph carries direct paragraph formatting in its
   * source `w:pPr`. Word treats such a blank as authored and keeps its
   * inherited spacing; a bare empty paragraph still collapses that spacing.
   */
  hasDirectParagraphFormatting?: boolean;
  /** Whether an empty paragraph carries direct formatting on its paragraph mark. */
  hasDirectParagraphMarkFormatting?: boolean;
  indent?: ParagraphIndent;
  keepNext?: boolean;
  keepLines?: boolean;
  widowControl?: boolean;
  pageBreakBefore?: boolean;
  /** Cached OOXML pagination hint (`w:lastRenderedPageBreak`). */
  renderedPageBreakBefore?: boolean;
  styleId?: string;
  contextualSpacing?: boolean;
  /**
   * Run-in heading: paragraph mark carries `<w:specVanish/>` and the
   * next paragraph should flow inline on the same line. The layout
   * stage merges the next paragraph's runs into this paragraph's
   * fragment (keeping pmStart/pmEnd intact for editing).
   */
  runInWithNext?: boolean;
  /** Right-to-left paragraph direction */
  bidi?: boolean;
  borders?: ParagraphBorders;
  shading?: string; // CSS background color
  tabs?: TabStop[]; // Custom tab stops
  /** Render structural empty paragraphs as zero-height anchors. */
  suppressEmptyParagraphHeight?: boolean;
  collapsedHiddenMark?: true;
  /** Reserve the reference extra line advance for a story-leading empty level-0 outline paragraph. */
  reserveEmptyOutlineHeight?: boolean;
  // List properties
  numPr?: ParagraphNumberingOverride;
  /**
   * Effective list membership: the stated `w:numPr` merged over the style
   * chain's (§17.3.1.19), resolved by the bridge. Absent when not in a list.
   */
  listNumbering?: { numId: number; ilvl: number };
  listMarker?: string; // Pre-computed marker text (e.g., "1.", "•", "a)")
  listIsBullet?: boolean;
  listMarkerHidden?: boolean; // w:vanish on numbering level rPr
  /** Canonical numbering-level marker typography, resolved for layout. */
  listMarkerFormatting?: ListMarkerFormatting;
  /**
   * Effective paragraph-mark size used only to measure a visible list
   * paragraph's final line. Word lets the inherited complex-script size raise
   * that line box without enlarging the marker or Western text glyphs.
   */
  listParagraphMarkFontSize?: number;
  /** Horizontal alignment of the marker around the paragraph's list anchor. */
  listMarkerAlignment?: "left" | "center" | "right";
  /**
   * `w:suff` (§17.9.25) — what follows the marker before body text.
   * `tab` (default) grows the marker to the next tab stop; `space` adds
   * one space glyph; `nothing` lets body text butt against the marker.
   */
  listMarkerSuffix?: "tab" | "space" | "nothing";
  /**
   * `w:doNotUseIndentAsNumberingTabStop` (§17.15.3): the hanging indent is
   * not an implicit stop for the tab after the number, so the first custom
   * stop past the marker wins wherever it is.
   */
  listNumberingTabIgnoresIndent?: boolean;
  /**
   * Tracked-change state of the list numbering itself. When a list is applied
   * (or removed) under suggesting mode, the marker paints in the insertion /
   * deletion color so an inserted list item's number reads as part of the
   * suggestion, matching Word. `undefined` = numbering is not a pending change.
   */
  listMarkerRevision?: {
    kind: "ins" | "del";
    author?: string;
    date?: string;
    revisionId?: number;
  };
  /**
   * Set when the paragraph holds a pending formatting change: of its own
   * properties (`w:pPrChange`) or of a run in it (`w:rPrChange`). The text
   * paints with its current formatting, so the change bar is what shows it.
   */
  formattingRevision?: true;
  /**
   * When the marker text contains a TAB character (\t), the marker is
   * rendered as a flex layout with two slots; this is the column offset
   * (in twips, from the marker zone's left edge) where the second slot
   * lands. Used to align an inline LISTNUM "(a)" with the deeper level's
   * marker column.
   */
  listMarkerSecondSlotOffsetTwips?: number;
  /**
   * The paragraph mark's own resolved font, apart from the default font of the
   * body runs: it sizes an empty paragraph and a blank last line.
   */
  paragraphMarkFont?: {
    /** In points. */
    fontSize?: number;
    fontFamily?: string;
    /** OOXML alternate-name fallback for `fontFamily`. */
    alternateFontFamily?: string;
  };
  // Default font of the paragraph's runs (from the style cascade)
  defaultFontSize?: number; // in points
  defaultFontFamily?: string;
  /** OOXML alternate-name fallback for `defaultFontFamily`. */
  defaultAlternateFontFamily?: string;
  /**
   * Document-wide `w:defaultTabStop` (§17.6.13) in twips. Read by the list
   * marker tab-stop math so long markers align body text at the document's
   * configured grid. Stamped onto every paragraph block by `toFlowBlocks`
   * so paragraph-local helpers stay decoupled from `Document`.
   */
  defaultTabStopTwips?: number;
};

/**
 * A paragraph block containing runs.
 */
export type ParagraphBlock = {
  kind: "paragraph";
  id: BlockId;
  /**
   * Set on a block that exists only in layout: its text is in no ProseMirror
   * node, so a click anywhere in it resolves to this position.
   */
  fixedPosition?: number;
  /** Stable Word `w14:paraId` / PM `paraId`, when available. */
  paraId?: string;
  runs: Run[];
  attrs?: ParagraphAttrs;
  /** Names of bookmarks anchored to this paragraph; used to map a bookmark to
   *  the page it lands on for PAGEREF/REF resolution. */
  bookmarks?: string[];
  /** ProseMirror start position for this block. */
  pmStart?: number;
  /** ProseMirror end position for this block. */
  pmEnd?: number;
  /**
   * Outer→inner SDT wrappers enclosing this block. Empty / undefined when
   * the block sits at the body root. The painter stamps `data-sdt-*` from
   * the innermost group and draws boundary chrome per outer→inner level.
   */
  sdtGroups?: SdtGroup[];
  /**
   * Set by a review view that lays out resolved text (Simple Markup) on a
   * paragraph whose authored text carries a revision the view resolved: the
   * painter marks it with the change bar its runs no longer show.
   */
  reviewIndicator?: "change-bar";
};

/**
 * Cell border specification for rendering.
 */
export type CellBorderSpec = {
  width?: number; // pixels
  color?: string; // CSS color
  // CSS `border-style`, mapped from OOXML by the bridge; see BorderStyle.style.
  style?: CssBorderStyle;
  /** Authored OOXML variants whose geometry the CSS keyword cannot express. */
  authoredStyle?:
    | "double"
    | "thinThickSmallGap"
    | "thickThinSmallGap"
    | "thinThickLargeGap"
    | "thickThinLargeGap"
    | "dotDash"
    | "dashSmallGap"
    | "dotDotDash"
    | "dashed"
    | "dashDotStroked";
};

/**
 * Cell borders (all four sides).
 */
export type CellBorders = {
  top?: CellBorderSpec;
  bottom?: CellBorderSpec;
  left?: CellBorderSpec;
  right?: CellBorderSpec;
  topLeftToBottomRight?: CellBorderSpec;
  topRightToBottomLeft?: CellBorderSpec;
};

/**
 * A table cell with content.
 */
export type TableCell = {
  id: BlockId;
  blocks: FlowBlock[];
  colSpan?: number;
  rowSpan?: number;
  width?: number;
  /** The cell's directly authored w:tcW, before falling back to its grid width. */
  preferredWidth?: { type: TableWidthType; value: number };
  verticalAlign?: "top" | "center" | "bottom";
  textDirection?: NonNullable<TableCellFormatting["textDirection"]>;
  background?: string;
  borders?: CellBorders;
  /**
   * Per-member-row resolved borders for a vertically merged cell (`w:vMerge`),
   * indexed from the restart row (`0`) through the last spanned row
   * (`rowSpan - 1`). Top comes from index `0`, side borders beside each row
   * come from that row's member, and bottom comes from the last member.
   */
  rowBorders?: readonly (CellBorders | undefined)[];
  /** Per-cell padding in pixels (from w:tcMar or table-level w:tblCellMar) */
  padding?: { top: number; right: number; bottom: number; left: number };
  /** `w:tcFitText` fits text to the cell rather than flowing it into a narrower column. */
  fitText?: true;
  /**
   * `w:noWrap` (§17.4.30): when true, the cell forbids soft-wrapping inside
   * it. The painter emits `white-space: nowrap` on the cell box so content
   * stays on a single line and the cell expands horizontally instead.
   */
  noWrap?: boolean;
};

type TableCellPadding = NonNullable<TableCell["padding"]>;

const DEFAULT_TABLE_CELL_PADDING = {
  top: 0,
  right: 7,
  bottom: 0,
  left: 7,
} as const satisfies TableCellPadding;

const MAX_TABLE_CELL_MARGIN_PX = twipsToPixels(MAX_PAGE_DIMENSION_TWIPS);

const cellMarginOrDefault = (value: number | undefined, fallback: number) =>
  value !== undefined && Math.abs(value) <= MAX_TABLE_CELL_MARGIN_PX
    ? value
    : fallback;

/** Resolve authored cell margins against the TableNormal defaults. */
export const resolveTableCellPadding = (
  cell: Pick<TableCell, "padding"> | undefined,
): TableCellPadding => ({
  top: cellMarginOrDefault(cell?.padding?.top, DEFAULT_TABLE_CELL_PADDING.top),
  right: cellMarginOrDefault(
    cell?.padding?.right,
    DEFAULT_TABLE_CELL_PADDING.right,
  ),
  bottom: cellMarginOrDefault(
    cell?.padding?.bottom,
    DEFAULT_TABLE_CELL_PADDING.bottom,
  ),
  left: cellMarginOrDefault(
    cell?.padding?.left,
    DEFAULT_TABLE_CELL_PADDING.left,
  ),
});

/**
 * A table row containing cells.
 */
export type TableRow = {
  id: BlockId;
  cells: TableCell[];
  /**
   * Set when the row's first cell continues a vertical merge (`w:vMerge`), so
   * it is not in `cells`: whether its first paragraph carries `w:keepNext`.
   */
  continuedFirstCell?: { keepNext: boolean };
  gridBefore?: number;
  gridAfter?: number;
  height?: number;
  heightRule?: "auto" | "atLeast" | "exact";
  /** Effective row-level table justification after OOXML precedence. */
  justification?: "left" | "center" | "right";
  isHeader?: boolean;
  /** `w:cantSplit`: keep this row in one flow region. */
  cantSplit?: boolean;
  hidden?: boolean;
  /**
   * The colour of this row's `w:tblCellSpacing` gaps: the table's `w:shd`, or
   * the row's `w:tblPrEx/w:shd`. Cells keep their own fill.
   */
  gapFill?: string;
};

/**
 * Floating table positioning info (pixel values).
 */
export type FloatingTablePosition = {
  horzAnchor?: "margin" | "page" | "text";
  vertAnchor?: "margin" | "page" | "text";
  tblpX?: number;
  tblpXSpec?: "left" | "center" | "right" | "inside" | "outside";
  tblpY?: number;
  tblpYSpec?: "top" | "center" | "bottom" | "inside" | "outside" | "inline";
  topFromText?: number;
  bottomFromText?: number;
  leftFromText?: number;
  rightFromText?: number;
};

/**
 * A table block containing rows.
 */
export type TableBlock = {
  kind: "table";
  id: BlockId;
  rows: TableRow[];
  columnWidths?: number[];
  /** Table width value (twips for dxa, 50ths of percent for pct). */
  width?: number;
  /** Table width type ('auto', 'pct', 'dxa', 'nil'). */
  widthType?: TableWidthType;
  /**
   * Table layout algorithm (`w:tblLayout`). "fixed" pins columns to their grid
   * widths; "autofit" (the default when absent) lets Word size columns to
   * content. Consulted alongside `widthType` to decide whether `w:noWrap` cells
   * can be honored (see `tableColumnsArePinned`).
   */
  layout?: "fixed" | "autofit";
  /** Table horizontal alignment */
  justification?: "left" | "center" | "right";
  /** Table indent from the leading margin (in pixels, from w:tblInd). */
  indent?: number;
  /**
   * Default cell spacing in pixels (`w:tblCellSpacing`, §17.4.43). Each cell
   * box sits this far inside its grid slot on every side, so adjacent cells
   * stand twice this apart, and the table edge adds one more unit around the
   * outermost cells. Borders then follow the separated model: every cell
   * paints its own four edges.
   */
  cellSpacing?: number;
  /**
   * Pre-Word-2013 `w:tblInd` semantics: the indent measures to the leading
   * cell's text edge instead of the table border. Derived from the document's
   * `compatibilityMode` (see `resolveTableIndentCompatibility`).
   */
  indentCompatibility?: { type: "legacy" };
  /**
   * When `"gridCenter"`, simple collapsed vertical cell borders on `dxa`/`auto`
   * tables center on column grid lines (`compatibilityMode >= 15`).
   */
  sideBorderAlignment?: "gridCenter";
  /** Right-to-left column order (w:bidiVisual): logical column 0 paints on the right. */
  bidi?: boolean;
  /** Floating table properties (pixel values). */
  floating?: FloatingTablePosition;
  pmStart?: number;
  pmEnd?: number;
  /** Outer→inner SDT wrappers enclosing this table (see ParagraphBlock). */
  sdtGroups?: SdtGroup[];
};

/**
 * An anchored/floating image block.
 */
export type ImageBlock = {
  kind: "image";
  id: BlockId;
  src: string;
  /**
   * Set instead of `src` for a drawing with no image data: the display list
   * draws it as primitives and the legacy painter as an SVG source. `src` is
   * then empty, and a block with neither paints nothing.
   */
  preview?: DrawnPreview;
  width: number;
  height: number;
  alt?: string;
  /** CSS transform string (rotation, flip) */
  transform?: string;
  /**
   * Opacity in [0, 1] from `<a:alphaModFix amt>`. Undefined or `1` means
   * fully opaque; the painter emits no CSS `opacity` in that case.
   * eigenpal #424 (opacity render pipeline).
   */
  opacity?: number;
  /** DrawingML picture brightness as a signed percentage. */
  brightness?: number;
  /** DrawingML picture contrast as a signed percentage. */
  contrast?: number;
  anchor?: {
    isAnchored?: boolean;
    offsetH?: number;
    offsetV?: number;
    behindDoc?: boolean;
  };
  /** Hyperlink URL for clickable image */
  hlinkHref?: string;
  /**
   * wp:srcRect crop fractions in [0, 1]; emit as CSS `clip-path: inset(...)`.
   * eigenpal #424 (image-crop subset).
   */
  cropTop?: number;
  cropRight?: number;
  cropBottom?: number;
  cropLeft?: number;
  /** CSS border width in pixels. eigenpal #1096. */
  borderWidth?: number;
  /** CSS border color. eigenpal #1096. */
  borderColor?: string;
  /** CSS border style. eigenpal #1096. */
  borderStyle?: CssBorderStyle;
  pmStart?: number;
  pmEnd?: number;
};

/**
 * Section break block defining page layout changes.
 */
export type SectionBreakBlock = {
  kind: "sectionBreak";
  id: BlockId;
  /**
   * How the section starting at this boundary begins (`w:sectPr/w:type`,
   * §17.6.22). `SectionStart` is `ST_SectionMark` in full, so the bridge hands
   * the parsed value straight through: a member the layout does not model
   * fails the paginator's exhaustiveness check instead of being cast in.
   * Absent means `nextPage`; `normalizeSectionBreakType` owns that reading.
   */
  type?: SectionStart;
  pageSize?: { w: number; h: number };
  orientation?: "portrait" | "landscape";
  margins?: PageMargins;
  columns?: ColumnLayout;
  /** Authored page-number continuation or restart policy for the section ending here. */
  pageNumbering?: SectionPageNumbering;
  /** Line pitch authored by the section properties that end at this boundary, in twips. */
  documentGridLinePitchTwips?: number;
};

/** Normalized section page-number policy. An omitted OOXML start continues numbering. */
export type SectionPageNumbering =
  | { type: "continue"; format?: NumberFormat }
  | { type: "restart"; start: number; format?: NumberFormat };

export type PageHeaderFooterRefs = {
  titlePg?: boolean;
  evenAndOddHeaders?: boolean;
  headerDefault?: string;
  headerFirst?: string;
  headerEven?: string;
  footerDefault?: string;
  footerFirst?: string;
  footerEven?: string;
};

/**
 * Explicit page break block.
 */
export type PageBreakBlock = {
  kind: "pageBreak";
  id: BlockId;
  /**
   * The break is the first content of a paragraph whose text follows it on
   * the new page, so it starts that paragraph there like w:pageBreakBefore.
   */
  startsParagraph?: boolean;
  /** Revision metadata when the structural boundary is newly authored. */
  isInsertion?: boolean;
  changeAuthor?: string;
  changeDate?: string;
  changeRevisionId?: number;
  isSuggestion?: boolean;
  suggestionId?: string;
  pmStart?: number;
  pmEnd?: number;
};

/**
 * Column break block.
 */
export type ColumnBreakBlock = {
  kind: "columnBreak";
  id: BlockId;
  pmStart?: number;
  pmEnd?: number;
};

/** Default internal margins for text boxes (OOXML defaults in pixels) */
export const DEFAULT_TEXTBOX_MARGINS = { top: 4, bottom: 4, left: 7, right: 7 };

/** Default text box width in pixels when no width is specified */
export const DEFAULT_TEXTBOX_WIDTH = 200;

/**
 * A linear DrawingML gradient fill with its colors resolved (ECMA-376
 * §20.1.8.33, §20.1.8.41). It runs along `angle`, in degrees clockwise from
 * the positive x axis; when `scaled`, that angle is stated in the unit square
 * and stretched with the box.
 */
export type TextBoxGradientFill = {
  angle: number;
  scaled: boolean;
  /** Stops in ascending order; `offset` runs 0 to 1. */
  stops: { offset: number; color: string }[];
};

/**
 * Text box block — positioned container with block content.
 */
export type TextBoxBlock = {
  kind: "textBox";
  id: BlockId;
  /** Width in pixels */
  width: number;
  /** Whether width is authored or derived from the live rendered content. */
  widthMode?: "intrinsic";
  /** Height in pixels (may be auto-calculated) */
  height?: number;
  /** Text fitting behavior */
  autoFit?: ShapeTextBody["autoFit"];
  /** Horizontal text wrapping inside the box */
  textWrap?: ShapeTextBody["textWrap"];
  /** Vertical text alignment inside the box */
  verticalAlign?: ShapeTextBody["anchor"];
  /** Fill/background color */
  fillColor?: string;
  /** Gradient fill, painted when no `fillColor` states a solid one. */
  fillGradient?: TextBoxGradientFill;
  /** Border width in pixels */
  outlineWidth?: number;
  /** Border color */
  outlineColor?: string;
  /** Outline dash style, or `"none"` for an explicit no-outline. */
  outlineStyle?: OutlineStyleAttr;
  /** DrawingML preset geometry (e.g. `roundRect`) when not a plain rectangle. */
  shapeType?: Exclude<ShapeType, "textBox">;
  /** DrawingML preset geometry adjustment values (`a:avLst/a:gd`). */
  geometryAdjustments?: ShapeGeometryAdjustment[];
  /** DrawingML rotation and/or flips, serialized as CSS transform functions. */
  transform?: string;
  /** Internal padding */
  margins?: { top: number; bottom: number; left: number; right: number };
  /**
   * An inline box's `wp:effectExtent`, in pixels. The line reserves these
   * beyond the box's own extent on each side, so the box sits `left`/`top`
   * inside the space it occupies (ECMA-376 §20.4.2.6).
   */
  effectExtent?: { top: number; bottom: number; left: number; right: number };
  /**
   * The paragraph an inline box is the only content of. The box is run
   * content of that paragraph, so its spacing surrounds the box and its
   * indentation and alignment place it on the line.
   */
  hostParagraph?: ParagraphAttrs;
  /** Flow blocks inside the text box */
  content: (ParagraphBlock | TableBlock)[];
  /** Display mode copied from the ProseMirror text box node. */
  displayMode?: "inline" | "float" | "block";
  /** CSS float direction copied from the ProseMirror text box node. */
  cssFloat?: "left" | "right" | "none";
  /** OOXML wrap type for anchored text boxes. */
  wrapType?: ImageWrap["type"];
  /** OOXML wrapText direction for anchored text boxes. */
  wrapText?: "bothSides" | "left" | "right" | "largest";
  /** Position for floating/anchored text boxes (OOXML EMU offsets). */
  position?: ImageRunPosition;
  /** Wrap distances in pixels. */
  distTop?: number;
  distBottom?: number;
  distLeft?: number;
  distRight?: number;
  pmStart?: number;
  pmEnd?: number;
};

/**
 * Block-level content-control (OOXML `w:sdt`) projection attached to flow
 * blocks that fall inside an SDT wrapper. The painter stamps `data-sdt-*`
 * attributes from this so CSS / interactive widgets can find the group.
 *
 * `id` is a per-document, monotonically assigned identifier so nested SDTs
 * stay disambiguated even when alias/tag/sdtId collide.
 */
export type SdtGroup = {
  /** Folio-local identifier (stable within one toFlowBlocks call). */
  id: string;
  /**
   * ProseMirror position of the blockSdt's open token in the source doc.
   * Stable across renders for the same control and unique per instance —
   * the addressing API uses this to disambiguate SDTs that share a tag.
   */
  pmPos: number;
  sdtType: SdtType;
  /** OOXML `w:alias` (friendly display name). */
  alias?: string;
  /** OOXML `w:tag` (developer identifier — anchor for addressing API). */
  tag?: string;
  /** OOXML numeric `w:id`. */
  sdtId?: number;
  /** OOXML `w:lock` setting. */
  lock?: NonNullable<SdtProperties["lock"]>;
  /** True if `w:showingPlcHdr` is set. */
  showingPlaceholder?: boolean;
  /** Modeled checkbox state, when the control is `w14:checkbox`. */
  checked?: boolean;
  /** Modeled `w:date/w:dateFormat`. */
  dateFormat?: string;
  /** Modeled `w:dropDownList`/`w:comboBox` items (JSON-encoded). */
  listItemsJson?: string;
  /**
   * Position of the carrying block within its SDT group (`first`/`middle`/
   * `last`/`only`). The painter stamps `data-sdt-position` from this so the
   * CSS chrome can draw a continuous outline across the block sequence —
   * top edge on `first`, bottom edge on `last`, only side edges in
   * between. Without this, every block painted its own closed box and a
   * multi-paragraph SDT looked like several stacked rectangles.
   */
  position?: "first" | "middle" | "last" | "only";
};

/**
 * Union of all flow block types (input to layout engine).
 */
export type FlowBlock =
  | ParagraphBlock
  | TableBlock
  | ImageBlock
  | TextBoxBlock
  | SectionBreakBlock
  | PageBreakBlock
  | ColumnBreakBlock;

// =============================================================================
// MEASURES - Measurement results for blocks
// =============================================================================

/**
 * A measured line within a paragraph.
 */
export type MeasuredLine = {
  /** Starting run index (inclusive). */
  fromRun: number;
  /** Starting character index within fromRun. */
  fromChar: number;
  /** Ending run index (inclusive). */
  toRun: number;
  /** Ending character index within toRun (exclusive). */
  toChar: number;
  /** Total width of the line in pixels. */
  width: number;
  /** Terminal punctuation advance that may sit beyond the right edge. */
  hangingPunctuationWidth?: number;
  /** Ascent (height above baseline) in pixels. */
  ascent: number;
  /** Descent (height below baseline) in pixels. */
  descent: number;
  /** Total line height in pixels. */
  lineHeight: number;
  /** Text box height when automatic spacing trails the baseline, in pixels. */
  textHeight?: number;
  /** Shift relative to a centered text box. Does not change the line advance. */
  baselineShiftPx?: number;
  /** Line-relative band shared by character highlight and shading, in pixels. */
  characterFillBand?: { topPx: number; heightPx: number };
  /** Paint adjustment admitted by measurement for this line. */
  justificationPaint?: { type: "space-contraction"; contractionPx: number };
  /** Left offset from floating images (pixels from content left edge). */
  leftOffset?: number;
  /** Right offset from floating images (pixels from content right edge). */
  rightOffset?: number;
  /**
   * Vertical space inserted before this line to skip past floats that leave
   * no usable horizontal room at the natural line Y. Painters render this
   * as marginTop on the line element; measurement adds it to totalHeight.
   */
  floatSkipBefore?: number;
  /** Decorative hyphen inserted at a dictionary break without changing source text. */
  discretionaryHyphen?: { runIndex: number };
  /** A cached pagination boundary occurs immediately before this line. */
  renderedPageBreakBefore?: boolean;
  /**
   * Run index -> the text each field run on the line was measured at. Every
   * painter paints a field from here, so it draws exactly what was measured.
   * Measurement sets it on every line that holds a field run.
   */
  fieldText?: ReadonlyMap<number, MeasuredFieldText>;
};

/**
 * A field's text, evaluated once when its story is measured. A `fixed` field
 * paints exactly that text: every body and note field, evaluated for the page
 * its line lands on. A `perPage` field is a header or footer page number, page
 * formula or running style reference, painted on many pages: it paints its own
 * page's value and is measured at `measureText`, the widest any page shows.
 *
 * `piece` marks a `fixed` text laid out as a run of text, which breaks across
 * lines: it says what the line shows of it. Without one the field is a box.
 */
export type MeasuredFieldText =
  | {
      readonly type: "fixed";
      readonly text: string;
      readonly piece?: {
        /** Where the piece starts in the field's whole text. */
        readonly from: number;
        /** Absent on a line that shows the whole text. */
        readonly shownEnd?: ShownEnd;
      };
    }
  | { readonly type: "perPage"; readonly measureText: string };

/** The end of a value a piece of it shows, where several pieces show one value. */
export type ShownEnd = "start" | "end" | "none";

/** Field run `pmStart` -> its text, as one story's measurement is given it. */
export type FieldTextValues = ReadonlyMap<number, MeasuredFieldText>;

/**
 * Measurement result for a paragraph block.
 */
export type ParagraphMeasure = {
  kind: "paragraph";
  lines: MeasuredLine[];
  totalHeight: number;
};

/**
 * Measurement result for an image block.
 */
export type ImageMeasure = {
  kind: "image";
  width: number;
  height: number;
  /**
   * Leading space (px) layout inserts before the block to clear a page-pinned
   * topAndBottom band on the same page. Paragraphs absorb this per line via
   * `floatSkipBefore`; non-paragraph blocks reserve it here. eigenpal #694.
   */
  bandSkipBefore?: number;
};

/**
 * Measurement result for a table cell.
 */
export type TableCellMeasure = {
  blocks: Measure[];
  width: number;
  height: number;
  colSpan?: number;
  rowSpan?: number;
};

/**
 * Measurement result for a table row.
 */
export type TableRowMeasure = {
  cells: TableCellMeasure[];
  height: number;
  /** The explicit floor determines the base height before spanning cells expand the band. */
  heightSource?: "minimum";
};

/**
 * Measurement result for a table block.
 */
export type TableMeasure = {
  kind: "table";
  rows: TableRowMeasure[];
  columnWidths: number[];
  totalWidth: number;
  totalHeight: number;
  /** Leading space (px) before the table to clear a page-pinned band on the
   * same page; applied to the table's first fragment. See {@link ImageMeasure}. */
  bandSkipBefore?: number;
};

/**
 * Measurement result for section break (no visual size).
 */
export type SectionBreakMeasure = {
  kind: "sectionBreak";
};

/**
 * Measurement result for page break (no visual size).
 */
export type PageBreakMeasure = {
  kind: "pageBreak";
};

/**
 * Measurement result for column break (no visual size).
 */
export type ColumnBreakMeasure = {
  kind: "columnBreak";
};

/**
 * Measurement result for a text box block.
 */
export type TextBoxMeasure = {
  kind: "textBox";
  width: number;
  height: number;
  /** Corner radius of the box in px, 0 for square corners. */
  cornerRadius: number;
  /** Distance from each edge to the content the lines were measured with. */
  contentInsets: { top: number; right: number; bottom: number; left: number };
  /** Pre-measured inner content (avoids re-measuring during render) */
  innerMeasures: (ParagraphMeasure | TableMeasure)[];
};

/**
 * Union of all measurement types.
 */
export type Measure =
  | ParagraphMeasure
  | ImageMeasure
  | TableMeasure
  | TextBoxMeasure
  | SectionBreakMeasure
  | PageBreakMeasure
  | ColumnBreakMeasure;

// =============================================================================
// FRAGMENTS - Positioned content on pages
// =============================================================================

/**
 * Base fragment properties common to all fragment types.
 */
export type FragmentBase = {
  /** Block ID this fragment belongs to. */
  blockId: BlockId;
  /** X position on page (relative to page left). */
  x: number;
  /** Y position on page (relative to page top). */
  y: number;
  /** Width of the fragment. */
  width: number;
  /** ProseMirror start position (for click mapping). */
  pmStart?: number;
  /** ProseMirror end position (for click mapping). */
  pmEnd?: number;
  /**
   * Outer→inner SDT wrappers enclosing the originating block. Copied
   * verbatim from the FlowBlock so the painter can stamp `data-sdt-*`
   * attributes per fragment.
   */
  sdtGroups?: SdtGroup[];
};

/**
 * A paragraph fragment positioned on a page.
 * May span only part of the paragraph's lines if split across pages.
 */
export type ParagraphFragment = FragmentBase & {
  kind: "paragraph";
  /** Paper/gap clip bounds captured from the section active when this fragment was placed. */
  inlinePictureViewport?: { left: number; right: number };
  /** Structural PM carrier that must not make an otherwise blank page visible. */
  paginationRole?: "empty-carrier";
  /** Logical group position survives a column or page boundary with no visible neighbor. */
  borderGroup?: "first" | "interior" | "last";
  /** First line index (inclusive) from the measure. */
  fromLine: number;
  /** Last line index (exclusive) from the measure. */
  toLine: number;
  /** Height of this fragment. */
  height: number;
  /** True if this continues from a previous page. */
  continuesFromPrev?: boolean;
  /** True if this continues onto the next page. */
  continuesOnNext?: boolean;
  /** What this shows of a field that it starts inside, its range's first. */
  openingFieldText?: string;
  /** What this shows of a field that goes on after it, its range's last. */
  closingFieldText?: string;
};

/**
 * A table fragment positioned on a page.
 * May span only part of the table's rows if split across pages.
 */
export type TableFragment = FragmentBase & {
  kind: "table";
  /** First row index (inclusive). */
  fromRow: number;
  /** Last row index (exclusive). */
  toRow: number;
  /** Height of this fragment. */
  height: number;
  /** True if this is a floating table. */
  isFloating?: boolean;
  /** True if this continues from a previous page. */
  continuesFromPrev?: boolean;
  /** True if this continues onto the next page. */
  continuesOnNext?: boolean;
  /** Number of header rows prepended to this continuation fragment (0 or undefined for first fragment). */
  headerRowCount?: number;
  /**
   * Set on a continuation that opens with a whole row, and where the table's
   * last row ends with its page; every reader takes the fragment's rows through `tableFragmentMeasure`.
   */
  opening?: TableFragmentOpening;
  /**
   * Mid-content break: a row, or the rows a vertical merge ties into one
   * band, split across pages between whole text lines. Such a fragment holds
   * exactly that band, and its visible part is `[topClip, bottomClip)` in the
   * coordinates of the band, whose origin is the top of `fromRow`. `topClip`
   * is the px already shown on the previous page (the continuation fragment
   * starts here); `bottomClip` is where this fragment cuts the band. Undefined
   * on fragments that break only at band boundaries. Read them per row through
   * `tableFragmentRowClips`.
   */
  topClip?: number;
  bottomClip?: number;
  /**
   * Set when no line boundary is shared by every cell within a page, so the
   * cut above or below runs per cell: what the fragment shows of each cell,
   * by row (from `fromRow`) then cell index, in the band's coordinates. Each
   * band ends at a break of its own cell, and the cell's next one starts
   * there, so a cell shows nothing twice and loses nothing, at the cost of a
   * gap of up to one line beside a shorter cell.
   */
  cellBands?: readonly (readonly { top: number; bottom: number }[])[];
};

/**
 * An image fragment positioned on a page.
 */
export type ImageFragment = FragmentBase & {
  kind: "image";
  /** Height of the image. */
  height: number;
  /** True if this is an anchored/floating image. */
  isAnchored?: boolean;
  /** Z-index for layering. */
  zIndex?: number;
};

/**
 * A text box fragment positioned on a page.
 */
export type TextBoxFragment = FragmentBase & {
  kind: "textBox";
  /** Height of the text box. */
  height: number;
  /** True if this text box is positioned outside normal body flow. */
  isPositioned?: true;
};

/**
 * Union of all fragment types.
 */
export type Fragment =
  ParagraphFragment | TableFragment | ImageFragment | TextBoxFragment;

// =============================================================================
// PAGES AND LAYOUT - Output of layout engine
// =============================================================================

/**
 * Page margin configuration.
 */
export type PageMargins = {
  top: number;
  right: number;
  bottom: number;
  left: number;
  /** Distance from page top to header content. */
  header?: number;
  /** Distance from page bottom to footer content. */
  footer?: number;
};

/**
 * A rendered page containing positioned fragments.
 */
export type Page = {
  /** Physical page number (1-indexed), used for navigation and page counts. */
  number: number;
  /** Authored page number shown by PAGE fields. */
  logicalNumber: number;
  /** OOXML number format for this page's section. */
  logicalNumberFormat?: NumberFormat;
  /** Fragments positioned on this page. */
  fragments: Fragment[];
  /** Page margins. */
  margins: PageMargins;
  /**
   * Authored section margins before header/footer clearance expands the body
   * content box insets. Page-margin-relative anchors use these page-setup
   * landmarks instead of furniture-expanded content insets.
   */
  authoredMargins?: PageMargins;
  /** Page size (width, height). */
  size: { w: number; h: number };
  /** Page orientation. */
  orientation?: "portrait" | "landscape";
  /** Section index this page belongs to. */
  sectionIndex?: number;
  /** 1-based page number within the active section. */
  sectionPageNumber?: number;
  /** Header/footer references for this page. */
  headerFooterRefs?: PageHeaderFooterRefs;
  /** Footnote IDs that appear on this page (for rendering). */
  footnoteIds?: number[];
  /** Endnote IDs whose content fragments appear on this page. */
  endnoteIds?: number[];
  /** Height reserved for the footnote area at page bottom (pixels). */
  footnoteReservedHeight?: number;
  /**
   * The separator story the footnote area opens with, when the document's was
   * measured; absent, {@link DEFAULT_FOOTNOTE_SEPARATOR_BAND}.
   */
  footnoteSeparator?: FootnoteSeparatorBand;
  /**
   * The part of a note this page shows, for a note too tall for its page. A
   * note listed in `footnoteIds` with no window shows whole.
   */
  footnoteWindows?: readonly FootnoteWindow[];
  /**
   * Rules drawn for the `w:separator` / `w:continuationSeparator` marks of a
   * note area that flows with the body (endnotes), in page coordinates.
   */
  noteSeparators?: NoteSeparatorRule[];
  /** Column layout for this page (if multi-column). */
  columns?: ColumnLayout;
};

/**
 * One separator rule of a flowed note area: the top-left corner of a
 * `NOTE_SEPARATOR_RULE_THICKNESS`-high rule and its width, in page pixels.
 */
export type NoteSeparatorRule = {
  x: number;
  y: number;
  width: number;
};

/**
 * Column layout configuration.
 */
export type ColumnLayout = {
  count: number;
  gap: number;
  equalWidth?: boolean;
  /** Authored widths for unequal-width section columns. */
  widths?: number[];
  /** Authored space after each column except the last. */
  gaps?: number[];
  /** Draw vertical separator line between columns (w:sep). */
  separator?: boolean;
};

/**
 * Header/footer layout for a specific type.
 */
export type HeaderFooterLayout = {
  height: number;
  fragments: Fragment[];
};

/**
 * Final layout output ready for rendering/painting.
 */
export type Layout = {
  /** Default page size for the document. */
  pageSize: { w: number; h: number };
  /** All rendered pages with positioned fragments. */
  pages: Page[];
  /** Column configuration (if multi-column). */
  columns?: ColumnLayout;
  /** Header layouts by type (default, first, even). */
  headers?: Record<string, HeaderFooterLayout>;
  /** Footer layouts by type (default, first, even). */
  footers?: Record<string, HeaderFooterLayout>;
  /** Gap between pages in pixels (for rendering). */
  pageGap?: number;
};

// =============================================================================
// LAYOUT OPTIONS - Configuration for layout engine
// =============================================================================

/**
 * Header/footer content heights by variant type.
 */
export type HeaderFooterContentHeights = Partial<
  Record<"default" | "first" | "even" | "odd", number>
>;

/**
 * Pre-calculated footnote content for layout and rendering.
 */
/** The part of a footnote's content one page shows, in the note's own heights. */
export type FootnoteWindow = {
  noteId: number;
  from: number;
  to: number;
};

export type FootnoteContent = {
  /** Footnote ID. */
  id: number;
  /** The reference mark the body shows, empty for a note with a sign of its own. */
  displayNumber: string;
  /** FlowBlocks for rendering the footnote content. */
  blocks: FlowBlock[];
  /** Measurements for the blocks. */
  measures: Measure[];
  /** Total height in pixels. */
  height: number;
};

/**
 * Options for the layout engine.
 */
export type LayoutOptions = {
  /** Initial page size. */
  pageSize: { w: number; h: number };
  /** Initial page margins. */
  margins: PageMargins;
  /**
   * Margins applied only to page 1 (the title page) when the first
   * section has `<w:titlePg/>`. Used to extend the top margin for an
   * overflowing first-page header without forcing pages 2+ to inherit the
   * same extension.
   */
  firstPageMargins?: PageMargins;
  /** Per-section body margins used on even authored page numbers. */
  sectionEvenPageMargins?: (PageMargins | undefined)[];
  /** Per-section body margins used on the first page of a `w:titlePg` section. */
  sectionFirstPageMargins?: (PageMargins | undefined)[];
  /** Page-number policy for the initial section. */
  pageNumbering?: SectionPageNumbering;
  /** Body-level final section page size. */
  finalPageSize?: { w: number; h: number };
  /** Body-level final section margins. */
  finalMargins?: PageMargins;
  /** Body-level final section column configuration. */
  finalColumns?: ColumnLayout;
  /** Body-level final section page-number policy. */
  finalPageNumbering?: SectionPageNumbering;
  /** Vertical body alignment for each section, indexed by section ordinal. */
  sectionVerticalAlignments?: readonly (VerticalAlign | undefined)[];
  /** Column configuration. */
  columns?: ColumnLayout;
  /** Column balancing policy after applying document compatibility settings. */
  columnBalancing?: "balanced" | "natural";
  /** Admission policy for a leading group of table header rows. */
  tableHeaderGroupStart?: "keep-together" | "allow-breaks";
  /**
   * How a `w:keepNext` group that does not fit leaves the page, after document
   * compatibility settings: "split-nearest" gives the last lines of the member
   * nearest the overflow that may split to the next page; "move-chain" (the
   * default) moves the group whole from its first member.
   */
  keepNextOverflow?: "split-nearest" | "move-chain";
  /**
   * Whether a paragraph that a page break starts on a new page
   * (`w:pageBreakBefore`, or a page break before all of its content) keeps
   * its `w:spacing/@w:before`, after applying document compatibility settings.
   */
  paragraphStartBreakSpacing?: "keep" | "drop";
  /** Remove excess leading from the first fixed or minimum line on each page. */
  suppressTopSpacing?: true;
  /** Gap between rendered pages (for UI). */
  pageGap?: number;
  /** Default line height multiplier. */
  defaultLineHeight?: number;
  /** Header content heights by variant. */
  headerContentHeights?: HeaderFooterContentHeights;
  /** Footer content heights by variant. */
  footerContentHeights?: HeaderFooterContentHeights;
  /** Whether section has different first page header/footer. */
  titlePage?: boolean;
  /** Whether section has different even/odd headers/footers. */
  evenAndOddHeaders?: boolean;
  /** Swap left/right margins on even physical pages. */
  mirrorMargins?: boolean;
  /**
   * Per-page footnote reserved heights (pageNumber → height in pixels).
   * When `footnoteHeightById` is also supplied, a value is a retry floor only
   * while that page has assigned footnote IDs; without the dynamic height map,
   * the value remains a static reservation.
   */
  footnoteReservedHeights?: Map<number, number>;
  /**
   * The rest of a note continued from an earlier page, as the note demand a
   * page starts with (pageNumber → height in pixels, separator included). The
   * page's own notes add to it. Set by `footnoteContinuation` layouts.
   */
  footnoteCarriedHeights?: Map<number, number>;
  /**
   * The document's measured `w:separator` footnote story. Absent, the
   * footnote area opens with {@link DEFAULT_FOOTNOTE_SEPARATOR_BAND}.
   */
  footnoteSeparator?: FootnoteSeparatorBand;
  /**
   * Footnote content heights keyed by internal footnote id (the OOXML
   * `<w:footnoteReference w:id>`). When provided, the layout engine
   * tracks footnote demand per body line: each line carrying a fn ref
   * grows its page's reservation by that fn's height before the next
   * line is fitted. Multi-column pages may retry with the observed
   * reservation as a shared floor when a later column invalidates
   * earlier-column placement.
   */
  footnoteHeightById?: Map<number, number>;
  /**
   * The least of each note, keyed like `footnoteHeightById`, that must fit
   * below its reference for the reference line to keep its page when the
   * whole note does not: its first lines up to the first allowed cut. Read
   * only with `footnoteContinuation`.
   */
  footnoteHeadHeightById?: Map<number, number>;
  /**
   * Set when a note taller than its page's room continues on the next pages.
   * A reference then reserves at most a share of its section's page, and a
   * reference line whose note does not fit whole keeps its page while the
   * note's head (`footnoteHeadHeightById`) fits. The layout ends with
   * `trailingPages` pages for what passes the last body page.
   */
  footnoteContinuation?: { trailingPages: number };
  /** Header/footer references for each document section, by section index. */
  sectionHeaderFooterRefs?: PageHeaderFooterRefs[];
  /** Note areas (endnotes) whose blocks flow with the body blocks. */
  noteAreas?: NoteAreaLayout;
};

/** Which separator story a flowed note-area block renders. */
export type NoteSeparatorKind = "separator" | "continuationSeparator";

/**
 * Note areas laid out in the body flow (ECMA-376 §17.11): endnotes collected
 * at the end of the document or of a section. Their blocks sit in the body's
 * block list; this names the ones the paginator treats specially.
 */
export type NoteAreaLayout = {
  /**
   * Separator-story paragraphs that carry a `w:separator` mark, keyed by block
   * id. A rule is drawn across the first line of each of their fragments.
   */
  separatorBlockIds: ReadonlyMap<string, NoteSeparatorKind>;
  /**
   * Note identities keyed by content block. A page opened while one is laid out
   * continues the area, so it starts with the continuation separator.
   */
  noteStoryByBlockId: ReadonlyMap<string, NoteStoryKey>;
  /** The `w:continuationSeparator` story's first paragraph, already measured. */
  continuationSeparator?: {
    block: ParagraphBlock;
    measure: ParagraphMeasure;
  };
};

// =============================================================================
// UTILITY TYPES
// =============================================================================

/**
 * Result of hit-testing a click position.
 */
export type HitTestResult = {
  /** Page index (0-based). */
  pageIndex: number;
  /** Fragment that was hit, if any. */
  fragment?: Fragment;
  /** Local X coordinate within the fragment. */
  localX?: number;
  /** Local Y coordinate within the fragment. */
  localY?: number;
};

/**
 * Position within the document model.
 */
export type DocumentPosition = {
  /** Block index. */
  blockIndex: number;
  /** Run index within the block (for paragraphs). */
  runIndex?: number;
  /** Character offset within the run. */
  charOffset?: number;
  /** ProseMirror position. */
  pmPos?: number;
};

// =============================================================================
// SHARED CONSTANTS, PREDICATES, AND RENDER-INPUT CONTRACTS
//
// Symbols below are imported by both the bridge (which builds FlowBlocks /
// Measures / footnote stacks) and the painter (which consumes them). They live
// here, in the engine's shared-types module, so neither side has to reach
// across the layer boundary. See `__tests__/layer-boundaries.test.ts` and the
// `folio-layer-boundaries` lint rule for the enforcement.
// =============================================================================

/**
 * Height of the horizontal separator line drawn above the footnote stack when
 * the document gives no `w:separator` story to measure (see
 * {@link FootnoteSeparatorBand}).
 */
export const FOOTNOTE_SEPARATOR_HEIGHT = 12;

/**
 * Extra bottom margin applied to every rendered footnote entry, in CSS pixels.
 *
 * Word footnotes are separate paragraphs in the footnote story, so their
 * own paragraph spacing already describes the vertical gap between notes.
 * Keep the wrapper margin at zero to avoid adding whitespace that is not
 * present in the source DOCX.
 */
export const FOOTNOTE_ENTRY_MARGIN_BOTTOM = 0;

/** Thickness of a note separator rule, in the footnote band and in flowed endnotes. */
export const NOTE_SEPARATOR_RULE_THICKNESS = 0.5;

/** Width of a `w:separator` rule as a fraction of its column. */
export const NOTE_SEPARATOR_WIDTH_FRACTION = 0.33;

/**
 * The `w:separator` footnote story (§17.11.23) as a page's footnote area opens
 * with it: an ordinary paragraph, so its lines and its spacing (§17.3.1.33)
 * from the paragraph cascade decide where the first note starts.
 */
export type FootnoteSeparatorBand = {
  /** Height above the first note: the story's lines and spacing. */
  readonly height: number;
  /** Top of the separator rule, from the top of the band. */
  readonly ruleTop: number;
};

/** The band of a footnote area whose separator story was not measured. */
export const DEFAULT_FOOTNOTE_SEPARATOR_BAND: FootnoteSeparatorBand = {
  height: FOOTNOTE_SEPARATOR_HEIGHT,
  ruleTop: (FOOTNOTE_SEPARATOR_HEIGHT - NOTE_SEPARATOR_RULE_THICKNESS) / 2,
};

/** The separator band a page's footnote area opens with. */
export const footnoteSeparatorBandOf = (page: {
  readonly footnoteSeparator?: FootnoteSeparatorBand;
}): FootnoteSeparatorBand =>
  page.footnoteSeparator ?? DEFAULT_FOOTNOTE_SEPARATOR_BAND;

/**
 * Line height used when a footnote entry has no measured line height yet.
 * Conservative fallback so a missing measure does not collapse the entry.
 */
export const FOOTNOTE_FALLBACK_LINE_HEIGHT = 13;

/**
 * Header / footer content prepared by the bridge for the painter. Lives here
 * because both layers reference the shape; the painter must not import it from
 * the bridge and the bridge must not import it from the painter.
 */
export type HeaderFooterContent = {
  /** Flow blocks for the header/footer content. */
  blocks: FlowBlock[];
  /** Measurements for the blocks. */
  measures: Measure[];
  /** Total height of the content. */
  height: number;
  /** Top-most visual extent relative to the nominal flow origin. */
  visualTop?: number;
  /** Bottom-most visual extent relative to the nominal flow origin. */
  visualBottom?: number;
  /**
   * Flow-only bounds for consumers that need to distinguish normal
   * header/footer flow from floating or `behindDoc` artwork.
   */
  marginPushTop?: number;
  marginPushBottom?: number;
  /** Page-coordinate lower edge of a header wrap band overlapping the body top. */
  bodyTopClearance?: number;
  /**
   * Relationship id (`rId`) of the source HF part. Emitted as `data-rid`
   * on the painted `.layout-page-header` / `.layout-page-footer` so the
   * pointer pipeline can resolve clicks to the matching hidden HF
   * EditorView.
   */
  rId?: string;
  /**
   * Cheap text fingerprint of the rendered blocks. Used to invalidate
   * cached options hashes so same-height in-place HF edits force the
   * painter to re-render shells.
   */
  textSig?: string;
};

/**
 * `true` when the image run is anchored at page-level coordinates instead of
 * participating in inline flow. Covers the OOXML floating wrap types
 * (`square`, `tight`, `through`, `behind`, `inFront`), explicitly positioned
 * `topAndBottom` artwork, and the legacy
 * `displayMode === "float"` escape hatch used by ProseMirror nodes that
 * pre-date the wrap-type round-trip.
 *
 * Pure predicate over `ImageRun` — no DOM, no measurement state. Lives here
 * so the bridge can call it without importing from the painter.
 */
export const isFloatingImageRun = (run: ImageRun): boolean => {
  const wrapType = run.wrapType;
  if (wrapType === "topAndBottom" && run.position !== undefined) {
    return true;
  }
  if (
    wrapType === "square" ||
    wrapType === "tight" ||
    wrapType === "through" ||
    wrapType === "behind" ||
    wrapType === "inFront"
  ) {
    return true;
  }
  return run.displayMode === "float";
};

/**
 * `true` when a floating image should also shrink surrounding line widths.
 * `behind` / `inFront` (wrapNone) and `topAndBottom` do not — text either
 * paints over/under them or flows above/below as a block — only
 * `square` / `tight` / `through` carve a horizontal exclusion. The legacy
 * `displayMode === "float"` path is treated as wrapping when a CSS float
 * direction is set.
 */
export const isTextWrappingFloatingImageRun = (run: ImageRun): boolean => {
  const wrapType = run.wrapType;
  if (
    wrapType === "behind" ||
    wrapType === "inFront" ||
    wrapType === "topAndBottom"
  ) {
    return false;
  }
  if (wrapType === "square" || wrapType === "tight" || wrapType === "through") {
    return true;
  }
  return run.displayMode === "float" && run.cssFloat !== "none";
};

export type TextBoxFlowAttrs = Pick<TextBoxBlock, "displayMode" | "wrapType">;

/**
 * `true` when the text box is anchored outside normal block flow — either
 * via the `float` display mode or via an OOXML floating wrap type (which
 * includes `topAndBottom`; see {@link floatingTextBoxReservesBand}).
 */
export function isFloatingTextBoxBlock(block: TextBoxFlowAttrs): boolean {
  return block.displayMode === "float" || isFloatingWrapType(block.wrapType);
}

/**
 * `true` when a floating text box should also reduce surrounding text
 * line widths. Excludes wrapNone (`behind`/`inFront`) and `topAndBottom`
 * which are positioned floats but do not carve a horizontal exclusion.
 */
export function floatingTextBoxWrapsText(block: TextBoxFlowAttrs): boolean {
  return (
    isFloatingTextBoxBlock(block) &&
    !isWrapNone(block.wrapType) &&
    block.wrapType !== "topAndBottom"
  );
}

/**
 * `true` when a floating text box reserves a full-width vertical band rather
 * than a side exclusion. `topAndBottom` boxes break the text above and below
 * the box (no text beside it), so surrounding lines flow past the band.
 * Ported from eigenpal #694.
 */
export function floatingTextBoxReservesBand(block: TextBoxFlowAttrs): boolean {
  return isFloatingTextBoxBlock(block) && block.wrapType === "topAndBottom";
}

/**
 * A table's columns are pinned when the layout engine cannot widen a column to
 * fit content that overflows it: either the layout is explicitly fixed
 * (`w:tblLayout w:type="fixed"`) or an explicit total width (`w:tblW` `dxa`/
 * `pct`) is fully consumed by the grid.
 *
 * In OOXML, `w:noWrap` (§17.4.30) asks Word not to soft-wrap a cell, but Word
 * can only honor it by widening the column. When the columns are pinned it
 * cannot, so overflowing content wraps despite `w:noWrap`. An auto-width table
 * (`w:tblW` `auto`/`nil`/absent with autofit layout) lets Word widen the column
 * instead, so there `w:noWrap` genuinely keeps content on one line. Measurement
 * and the painter both consult this so their line count and `white-space` agree.
 */
export function tableColumnsArePinned(table: TableBlock): boolean {
  if (table.layout === "fixed") {
    return true;
  }
  const kind = readTableWidthKind(table.widthType);
  return kind === "twips" || kind === "percentage";
}

const TWIPS_PER_INCH = 1440;
const PIXELS_PER_INCH = 96;
/** `w:type="pct"` measures in fiftieths of a percent, so 5000 is 100 %. */
const PERCENT_DENOMINATOR = 5000;

/**
 * Resolve a `w:tblW`/`w:tcW` pair to pixels. The single reader: measurement and
 * the footnote layout bridge both go through it so a table cannot be pinned in
 * one and autofitted in the other.
 */
export function resolveTableWidthPx(
  width: number | undefined,
  widthType: TableWidthType | undefined,
  containerWidth: number,
): number | undefined {
  if (width === undefined || width <= 0) return undefined;
  const kind = readTableWidthKind(widthType);
  if (kind === "percentage") {
    return (width / PERCENT_DENOMINATOR) * containerWidth;
  }
  return kind === "twips"
    ? (width / TWIPS_PER_INCH) * PIXELS_PER_INCH
    : undefined;
}

const tableRowOwnsNestedGrid = (row: TableRow): boolean => {
  const cell = row.cells.length === 1 ? row.cells.at(0) : undefined;
  if (!cell?.blocks.some((block) => block.kind === "table")) {
    return false;
  }

  return cell.blocks.every(
    (block) =>
      block.kind === "table" ||
      (block.kind === "paragraph" && block.runs.length === 0),
  );
};

/** Return the leading visual offset for a row with omitted grid columns. */
export const getTableRowLeadingWidth = (
  row: TableRow,
  columnWidths: readonly number[],
): number => {
  if (tableRowOwnsNestedGrid(row)) {
    return 0;
  }

  return columnWidths
    .slice(0, row.gridBefore ?? 0)
    .reduce((sum, columnWidth) => sum + columnWidth, 0);
};

/**
 * A copy of a block that an edit before it moved by `delta`: every
 * ProseMirror anchor it holds, nested ones included, moves with it, and
 * everything else is shared. Ids stay, so the copy is the same block moved.
 * The anchors are exactly the fields {@link FlowBlockAnchorKeys} lists.
 */
export function shiftFlowBlockPmAnchors(
  block: FlowBlock,
  delta: number,
): FlowBlock {
  switch (block.kind) {
    case "paragraph":
      return shiftParagraphPmAnchors(block, delta);
    case "table":
      return shiftTablePmAnchors(block, delta);
    case "image":
    case "pageBreak":
    case "columnBreak":
      return { ...block, ...shiftedRange(block, delta) };
    case "textBox":
      return {
        ...block,
        ...shiftedRange(block, delta),
        content: block.content.map((contentBlock) =>
          contentBlock.kind === "table"
            ? shiftTablePmAnchors(contentBlock, delta)
            : shiftParagraphPmAnchors(contentBlock, delta),
        ),
      };
    case "sectionBreak":
      return block;
    default: {
      const exhaustive: never = block;
      return exhaustive;
    }
  }
}

/** The anchor field names any flow block holds, nested ones included. */
export type FlowBlockAnchorKeys =
  "pmStart" | "pmEnd" | "pmPos" | "fixedPosition";

const shiftedRange = (
  anchored: { pmStart?: number; pmEnd?: number },
  delta: number,
): { pmStart?: number; pmEnd?: number } => ({
  ...(anchored.pmStart === undefined
    ? {}
    : { pmStart: anchored.pmStart + delta }),
  ...(anchored.pmEnd === undefined ? {} : { pmEnd: anchored.pmEnd + delta }),
});

const shiftedSdtGroups = (
  groups: SdtGroup[] | undefined,
  delta: number,
): { sdtGroups?: SdtGroup[] } =>
  groups === undefined
    ? {}
    : {
        sdtGroups: groups.map((group) => ({
          ...group,
          pmPos: group.pmPos + delta,
        })),
      };

function shiftTablePmAnchors(block: TableBlock, delta: number): TableBlock {
  return {
    ...block,
    ...shiftedRange(block, delta),
    ...shiftedSdtGroups(block.sdtGroups, delta),
    rows: block.rows.map((row) => ({
      ...row,
      cells: row.cells.map((cell) => ({
        ...cell,
        blocks: cell.blocks.map((cellBlock) =>
          shiftFlowBlockPmAnchors(cellBlock, delta),
        ),
      })),
    })),
  };
}

/** {@link shiftFlowBlockPmAnchors} for a paragraph. */
export function shiftParagraphPmAnchors(
  block: ParagraphBlock,
  delta: number,
): ParagraphBlock {
  return {
    ...block,
    ...shiftedRange(block, delta),
    ...shiftedSdtGroups(block.sdtGroups, delta),
    ...(block.fixedPosition === undefined
      ? {}
      : { fixedPosition: block.fixedPosition + delta }),
    runs: block.runs.map((run) => ({ ...run, ...shiftedRange(run, delta) })),
  };
}

/**
 * A copy of a block with every ProseMirror anchor removed. A note story's
 * blocks carry positions in the note's own document; painted beside the body
 * they must not resolve a click, a selection or a caret into the body.
 */
export function stripFlowBlockPmAnchors(block: FlowBlock): FlowBlock {
  switch (block.kind) {
    case "paragraph":
      return stripParagraphPmAnchors(block);
    case "table":
      return stripTablePmAnchors(block);
    case "image": {
      const { pmStart: _pmStart, pmEnd: _pmEnd, ...image } = block;
      return image;
    }
    case "textBox": {
      const { pmStart: _pmStart, pmEnd: _pmEnd, ...textBox } = block;
      return {
        ...textBox,
        content: textBox.content.map((contentBlock) =>
          contentBlock.kind === "table"
            ? stripTablePmAnchors(contentBlock)
            : stripParagraphPmAnchors(contentBlock),
        ),
      };
    }
    case "pageBreak":
    case "columnBreak": {
      const { pmStart: _pmStart, pmEnd: _pmEnd, ...breakBlock } = block;
      return breakBlock;
    }
    case "sectionBreak":
      return block;
    default: {
      const exhaustive: never = block;
      return exhaustive;
    }
  }
}

function stripTablePmAnchors(block: TableBlock): TableBlock {
  const { pmStart: _pmStart, pmEnd: _pmEnd, ...table } = block;
  return {
    ...table,
    rows: table.rows.map(stripTableRowPmAnchors),
  };
}

function stripTableRowPmAnchors(row: TableRow): TableRow {
  return {
    ...row,
    cells: row.cells.map(stripTableCellPmAnchors),
  };
}

function stripTableCellPmAnchors(cell: TableCell): TableCell {
  return {
    ...cell,
    blocks: cell.blocks.map(stripFlowBlockPmAnchors),
  };
}

function stripParagraphPmAnchors(block: ParagraphBlock): ParagraphBlock {
  const { pmStart: _pmStart, pmEnd: _pmEnd, ...paragraph } = block;
  return {
    ...paragraph,
    runs: paragraph.runs.map(stripRunPmAnchors),
  };
}

function stripRunPmAnchors(run: Run): Run {
  switch (run.kind) {
    case "text": {
      const { pmStart: _pmStart, pmEnd: _pmEnd, ...textRun } = run;
      return textRun;
    }
    case "tab": {
      const { pmStart: _pmStart, pmEnd: _pmEnd, ...tabRun } = run;
      return tabRun;
    }
    case "image": {
      const { pmStart: _pmStart, pmEnd: _pmEnd, ...imageRun } = run;
      return imageRun;
    }
    case "lineBreak": {
      const { pmStart: _pmStart, pmEnd: _pmEnd, ...lineBreakRun } = run;
      return lineBreakRun;
    }
    case "field": {
      const { pmStart: _pmStart, pmEnd: _pmEnd, ...fieldRun } = run;
      return fieldRun;
    }
    case "math": {
      const { pmStart: _pmStart, pmEnd: _pmEnd, ...mathRun } = run;
      return mathRun;
    }
    case "renderedPageBreak": {
      const { pmStart: _pmStart, pmEnd: _pmEnd, ...breakRun } = run;
      return breakRun;
    }
    default: {
      const exhaustive: never = run;
      return exhaustive;
    }
  }
}
