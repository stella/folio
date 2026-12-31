/**
 * Comprehensive TypeScript types for full DOCX document representation
 *
 * This barrel file re-exports all types from the split modules.
 * Existing imports from './types/document' continue to work unchanged.
 *
 * Module structure:
 * - colors.ts      — Color primitives, borders, shading
 * - formatting.ts  — Text, paragraph, and table formatting properties
 * - lists.ts       — Numbering and list definitions
 * - content.ts     — Content model (runs, images, shapes, tables, paragraphs, sections)
 * - styles.ts      — Styles, theme, fonts, relationships, media
 */

import { TaggedError, type TaggedErrorClass } from "better-result";

export { getSingularRunPropertyChange } from "./runPropertyReview";
export { activeNestedTableRevisionHandoffs } from "./nestedTableRevisionHandoffs";
export {
  GRID_COLUMN_KINDS,
  gridColumnOf,
  gridColumnWidth,
  MAX_TABLE_GEOMETRY_HISTORY_LENGTH,
  MAX_TABLE_PICTURE_ID,
} from "./formatting";
export {
  paragraphMarkDeletionRecords,
  paragraphMarkOf,
  paragraphMarkRecords,
} from "./paragraphMarkRecords";
export { tableCellHasMeaningfulContent } from "./tableCellContent";
export {
  TABLE_CELL_VERTICAL_MERGES,
  tableCellVerticalMerge,
} from "./tableCellVerticalMerge";
export {
  gridColumnsInRows,
  gridSpanInColumns,
  MAX_TABLE_GRID_COLUMNS,
  MAX_WIDE_TABLE_GRID_SLOTS,
  WORD_MAX_TABLE_COLUMNS,
  tableGridIsOversized,
} from "./tableGridLimits";
export {
  defaultSectionProperties,
  sectionBreaks,
  sectionGroups,
  updateSectionBreaks,
} from "./sectionGroups";
export type { SectionBreak, SectionEnd, SectionGroup } from "./sectionGroups";
export { isTableGeometryChange } from "./tableGeometryChange";
export { tableFormattingForNewRecord } from "./tablePropertySource";
export {
  tableReviewGeometry,
  tableWithPhysicalColumns,
} from "./tableReviewGeometry";
export {
  CONTENT_CONTROL_LOCK,
  contentControlLockAllows,
  firstLockedControlViolation,
  lockedControlMessage,
  lockedControlViolation,
  locksContent,
  locksControl,
} from "./contentControlLock";
export type {
  ContentControlChange,
  ContentControlLock,
  LockedControlSpan,
  LockedControlTouch,
  LockedControlViolation,
} from "./contentControlLock";
export {
  finalizeParagraphFormatting,
  isCanonicallyEmptyParagraphFormatting,
  paragraphSpacingExplicit,
  setDocumentBodyComments,
} from "./canonical";

import type {
  DocumentBody,
  Endnote,
  EndnoteProperties,
  Footnote,
  HeaderFooter,
  ReaderCaptures,
} from "./content";

export {
  declaredUnmeasuredColumnCount,
  inferredTableColumnCount,
  statedTableColumnWidths,
  tableColumnWidthFields,
} from "./tableColumnWidths";
import type { WritableRecord } from "./deepReadonly";
import type { ForeignNamespaces } from "./foreignNamespaces";
import type { NumberingDefinitions } from "./lists";
import type { ParseWarning } from "./parseWarning";
import type {
  CopiedPackagePart,
  FontTable,
  MediaFile,
  RelationshipMap,
  StyleDefinitions,
  Theme,
} from "./styles";
import type { ClrSchemeMapping } from "./themeColor";

export {
  MAX_RETAINED_PARSE_WARNINGS_PER_CODE,
  PARSE_WARNING_CODES,
  IMPORTED_ID_COLLISION_KINDS,
  type ImportedIdCollisionKind,
  type ParseWarning,
  type ParseWarningCode,
  type ParseWarningLocation,
} from "./parseWarning";

// Field-level totality gate shared by the serializers and the reserved-value
// registry.
export type { DeepReadonly, RecordField, WritableRecord } from "./deepReadonly";
export type { ExhaustiveFields } from "./exhaustiveFields";

// `w:numPr`: the stated and resolved unions, the cascade fold, and the one
// mapping between the element's two slots and an arm.
export {
  isNumberingReference,
  mergeParagraphNumbering,
  NO_NUMBERING_NUM_ID,
  NO_PARAGRAPH_NUMBERING,
  paragraphNumberingFromSlots,
  paragraphNumberingLevel,
  paragraphNumberingReference,
  paragraphNumberingReferenceId,
  paragraphNumberingSlots,
  resolveParagraphNumbering,
  sameEffectiveParagraphNumbering,
  sameStatedParagraphNumbering,
  type ParagraphNumberingOverride,
  type ParagraphNumberingReference,
  type ParagraphNumberingSlots,
  type ResolvedParagraphNumbering,
} from "./paragraphNumbering";

export { isNumberingLevel } from "./numberingLevel";

// `w:outlineLvl`: the union, its constructors, and the one reader over a
// stated value.
export {
  BODY_TEXT_OUTLINE_LEVEL,
  headingLevelOf,
  headingOutlineLevel,
  outlineLevelFromStatedValue,
  outlineLevelStatedValue,
  type HeadingOutlineLevel,
  type OutlineLevel,
} from "./outlineLevel";

// One prefix per foreign attribute namespace across a document.
export {
  type CanonicalNamespacePrefix,
  claimForeignNamespaces,
  type ForeignAttribute,
  foreignAttributesOf,
  type ForeignNamespaceBinding,
  type ForeignNamespacePrefixes,
  type ForeignNamespaces,
} from "./foreignNamespaces";

// The ordered verbatim sink every dispatched container carries.
export {
  type ForeignNamespace,
  isAdmissiblePreservedAttribute,
  isWritablePreservedAttribute,
  type PreservedAttribute,
  type PreservedChild,
  preservedChildGap,
  type PreservedMarkup,
} from "./preservedMarkup";

// How a drawing with no image data says what it looks like.
export type { PreviewDescriptor, PreviewShape } from "./preview";

// A relationship reference that names something, and the two ways to get one.
export {
  mintRelationshipId,
  relationshipIdOf,
  type RelationshipId,
} from "./relationshipId";

// Color & Styling Primitives
export type {
  BorderSpec,
  ColorValue,
  DrawingColorValue,
  ShadingProperties,
} from "./colors";

// Theme colour vocabularies, generated from the schema, and the one mapping
// between them.
export {
  CLR_SCHEME_MAPPING_KEYS,
  type ClrSchemeMappingKey,
  SCHEME_COLOR_SLOTS,
  type SchemeColorSlot,
  type SchemeColorValue,
  THEME_COLORS,
  type ThemeColor,
} from "./themeColor.gen";
export {
  type ClrSchemeMapping,
  isSchemeColorValue,
  isThemeColor,
  knownThemeColor,
  readClrSchemeMappingSlot,
  readThemeColor,
  SCHEME_COLOR_VALUE_BY_THEME_COLOR,
  THEME_COLOR_BY_SCHEME_COLOR_VALUE,
  type ThemeColorValue,
  themeColorSlot,
  themeColorToken,
  type UnrecognisedThemeColor,
} from "./themeColor";

// The model enumerations generated from an OOXML simple type, so a token the
// format declares cannot go unspelled.
export {
  NUMBER_FORMATS,
  PARAGRAPH_ALIGNMENTS,
  TABLE_ALIGNMENTS,
  TAB_STOP_ALIGNMENTS,
  TEXT_DIRECTION_FLOW_BY_TOKEN,
  TEXT_DIRECTION_FLOWS,
  TEXT_DIRECTIONS,
} from "./ooxmlEnumerations.gen";
export type { TextDirectionFlow } from "./ooxmlEnumerations.gen";

// `ST_Border`, derived from the committed schema graph, and the one reader of
// its two reserved members.
export { BORDER_STYLES, type BorderStyle } from "./borderStyle.gen";
export {
  borderStyleFrom,
  borderStyleToken,
  type BorderStyleValue,
  isBorderNil,
  isBorderNone,
  isBorderStyle,
  statesNoBorder,
  type UnrecognisedBorderStyle,
} from "./borderStyle";

// `ST_PresetLineDashVal`, derived from the same schema graph, and the reader
// for a shape or text-box outline's `a:prstDash@val`.
export {
  PRESET_LINE_DASH_VALS,
  type PresetLineDashVal,
} from "./presetLineDash.gen";
export {
  isPresetLineDashVal,
  presetLineDashFrom,
  type PresetLineDashValue,
  presetLineDashToken,
  type UnrecognisedPresetLineDash,
} from "./presetLineDash";

// Text & Paragraph Formatting
export type {
  UnderlineStyle,
  TextEffect,
  EmphasisMark,
  TextFormatting,
  TabStopAlignment,
  TabLeader,
  TabStop,
  LineSpacingRule,
  ParagraphAlignment,
  ParagraphFormatting,
  SpacingExplicit,
  TableAlignment,
  TextDirection,
  TableWidthType,
  TableMeasurement,
  TableBorders,
  TableCellBorders,
  CellMargins,
  TableLook,
  FloatingTableProperties,
  GridColumn,
  TableGridChange,
  TableFormatting,
  TablePropertyExceptionFormatting,
  TableRowFormatting,
  ConditionalFormatStyle,
  TableCellFormatting,
} from "./formatting";

// Lists & Numbering
export { COUNTER_FORMATS } from "./lists";
export type {
  CounterFormat,
  NumberFormat,
  LevelLegacy,
  LevelOverride,
  LevelSuffix,
  ListLevel,
  AbstractNumbering,
  NumberingInstance,
  ListMarkerFormatting,
  ListRendering,
  NumberingDefinitions,
} from "./lists";
export {
  levelShowsMarker,
  numberingLevelHasMarkerSlot,
  numberingInstanceResolves,
  numberingLevelEntries,
  resolveNumberingLevel,
  type NumberingLevelEntry,
  type NumberingLevelResolution,
} from "./numberingLevels";

// Content Model — shared values
export {
  BIDI_CONTROLS,
  DRAWING_RAW_XML_MODES,
  IMAGE_CAPTURED_MARKUP,
  IMAGE_MEDIA_FIELDS,
  isDeferredParagraphJoin,
  isOoxmlSymbolCharacter,
  isRevisionId,
  MAX_REVISION_ID,
  NO_READER_CAPTURES,
  normalizeRevisionId,
  PARAGRAPH_MARK_CHANGE_KINDS,
  PROPERTY_REVISION_KINDS,
  REVIEW_CARRIERS,
} from "./content";

export type {
  TextContent,
  PositionalTab,
  TabContent,
  BreakContent,
  SymbolContent,
  NoteReferenceContent,
  NoteMarkerContent,
  FieldCharContent,
  InstrTextContent,
  SoftHyphenContent,
  NoBreakHyphenContent,
  PreservedXmlContent,
  DrawingContent,
  DrawingRawXmlMode,
  ReviewCarrier,
  ShapeAlternateContent,
  ShapeContent,
  RunContent,
  Run,
  Hyperlink,
  DisplacedByCustomXml,
  MarkupRangeMarker,
  KeptCut,
  KeptCutHolders,
  BookmarkRangeMarker,
  MoveBookmarkMarker,
  BookmarkStart,
  BookmarkEnd,
  PositionedBookmarkMarker,
  PositionedMoveRangeMarker,
  PreservedBlock,
  PreservedInline,
  TableCellBlock,
  FieldType,
  FoldedListNumber,
  SimpleField,
  ComplexField,
  Field,
  ImageSize,
  ImageWrap,
  WrapDistances,
  WrapDistanceSlots,
  EffectExtentSlots,
  WrapPolygonPoint,
  ImageWrapPolygon,
  DrawingAnchor,
  NonVisualDrawingNames,
  ImagePosition,
  ImageTransform,
  ImagePadding,
  ImageCrop,
  ImageDocPrLink,
  ImageFrameLocks,
  Image,
  CapturedMarkupKind,
  ReaderCaptures,
  ShapeType,
  ShapeGeometryAdjustment,
  ShapeFill,
  ShapeOutline,
  ShapeStyleLine,
  LinePreview,
  ShapeTextBody,
  DrawingGroupChild,
  LiftedGroupTextBox,
  LiftedGroupTextBoxes,
  Shape,
  TextBox,
  TableCell,
  TableContentCarrier,
  TableCustomXmlWrapper,
  TablePreservedMarkup,
  TableRow,
  Table,
  Comment,
  CommentRangeStart,
  CommentRangeEnd,
  CommentReference,
  BidiControl,
  InlineWrapper,
  MathEquation,
  TrackedChangeInfo,
  TrackedRunContent,
  TrackedRunChange,
  PropertyChangeInfo,
  Insertion,
  Deletion,
  MoveFrom,
  MoveTo,
  MoveFromRangeStart,
  MoveFromRangeEnd,
  MoveToRangeStart,
  MoveToRangeEnd,
  RunPropertyChange,
  ParagraphPropertyChange,
  TablePropertyChange,
  TablePropertyExceptionChange,
  TableRowPropertyChange,
  TableCellPropertyChange,
  SectionPropertyChange,
  PropertyChange,
  PropertyRevisionKind,
  TableStructuralChangeInfo,
  TableRowStructuralChange,
  TableCellStructuralChange,
  SdtType,
  SdtProperties,
  SdtEndProperties,
  InlineSdt,
  BlockSdt,
  BlockCustomXml,
  CustomXmlMarkupRevision,
  ParagraphContent,
  Paragraph,
  ParagraphMarkFormatting,
  ParagraphMarkRecord,
  ParagraphMarkPropertyChange,
  ParagraphMarkChange,
  ParagraphMarkChangeKind,
  ParagraphMarkDeletion,
  HeaderFooterType,
  HeaderReference,
  FooterReference,
  HeaderFooter,
  Watermark,
  TextWatermark,
  PictureWatermark,
  FootnotePosition,
  EndnotePosition,
  NoteNumberRestart,
  FootnoteProperties,
  EndnoteProperties,
  Footnote,
  Endnote,
  PageOrientation,
  SectionStart,
  VerticalAlign,
  LineNumberRestart,
  Column,
  SectionProperties,
  BlockContent,
  Section,
  DocumentBackgroundDrawing,
  DocumentBackground,
  DocumentBody,
} from "./content";

// Styles, Theme, Fonts, Relationships & Media
export type {
  StyleType,
  Style,
  DocDefaults,
  StyleDefinitions,
  ThemeColorScheme,
  ThemeFont,
  ThemeFontScheme,
  ThemeLineStyle,
  Theme,
  EmbeddedFontRef,
  FontCharset,
  FontInfo,
  FontTable,
  RelationshipType,
  Relationship,
  RelationshipMap,
  MediaFile,
  CopiedPackagePart,
} from "./styles";

// ============================================================================
// DOCX PACKAGE & TOP-LEVEL DOCUMENT
// ============================================================================

/** OOXML default per §17.6.13 when `w:defaultTabStop` is absent. */
export const DEFAULT_TAB_STOP_TWIPS = 720;

/**
 * Document-wide settings parsed from `word/settings.xml`.
 * Extend as more settings.xml fields enter the layout pipeline.
 */
export type DocumentSettings = WritableRecord & {
  /** Enforced w:documentProtection with w:edit="trackedChanges". */
  enforcedReview?: "trackedChanges";
  /** Document protection (`w:documentProtection`, ECMA-376 §17.15.1.29). */
  documentProtection?: WritableRecord & {
    edit?: "none" | "readOnly" | "comments" | "trackedChanges" | "forms";
    enforcement?: boolean;
  };
  /** Document variables (`w:docVars`, ECMA-376 §17.15.1.30) keyed by name. */
  docVars?: WritableRecord & Record<string, string>;
  /**
   * Application compatibility generation from
   * `w:compat/w:compatSetting[@w:name="compatibilityMode"]`.
   */
  compatibilityMode?: number;
  /** The document’s compatibility setting for table styles (MS-DOCX §2.3.1). */
  overrideTableStyleFontSizeAndJustification?: boolean;
  /** `w:compat/w:noColumnBalance` requests natural fill-first columns in legacy modes. */
  noColumnBalance?: boolean;
  /**
   * `w:clrSchemeMapping` (§17.15.1.20) — document-level mapping from logical
   * theme colour names (`bg1`, `t1`, `bg2`, `t2`, …) to DrawingML theme slots.
   */
  clrSchemeMapping?: ClrSchemeMapping;
  /**
   * `w:defaultTabStop` (§17.6.13) — interval in twips between default
   * tab stops applied when a paragraph has no custom `w:tabs`. Word
   * defaults to 720 twips (½ inch) when absent.
   */
  defaultTabStop: number;
  /**
   * `w:evenAndOddHeaders` (§17.10.1) — when true, even pages use a distinct
   * even header/footer. Word stores this in `settings.xml` (not `sectPr`), so
   * it is a document-wide flag; absent means odd/even share one header.
   */
  evenAndOddHeaders?: boolean;
  /**
   * `w:mirrorMargins` (§17.15.1.57) — swap left and right section margins
   * on even physical pages so a bound document keeps its inside gutter.
   */
  mirrorMargins?: boolean;
  /**
   * `w:gutterAtTop` (§17.15.1.50) — every section's `w:pgMar/@w:gutter` is
   * added to the top margin instead of a side margin.
   */
  gutterAtTop?: boolean;
  /**
   * `w:adjustLineHeightInTable` (§17.15.3.1): apply the section line-grid
   * pitch to paragraphs inside table cells.
   */
  adjustLineHeightInTable?: true;
  /**
   * `w:doNotUseIndentAsNumberingTabStop` (§17.15.3): a hanging indent is not
   * an implicit tab stop for the tab that follows a list number.
   */
  doNotUseIndentAsNumberingTabStop?: true;
  /**
   * `w:doNotUseHTMLParagraphAutoSpacing` (§17.15.3): `w:beforeAutospacing`
   * and `w:afterAutospacing` give no automatic spacing, so each side keeps
   * the `w:before`/`w:after` measurement it states.
   */
  doNotUseHTMLParagraphAutoSpacing?: true;
  /** w:compat/w:suppressTopSpacing removes extra leading at the page start. */
  suppressTopSpacing?: true;
  noExtraLineSpacing?: true;
  /**
   * `w:updateFields` (§17.15.1.93) — ask the consuming application to
   * recompute every field when the document opens. Set by generators that
   * emit a TOC or cross-references without computed results.
   */
  updateFields?: boolean;
  /**
   * `w:themeFontLang` (§17.15.1.88) — language Word uses to fill empty
   * `<a:ea>`/`<a:cs>` theme font slots from the script-specific
   * `<a:font script="…">` entries. Absent for non-CJK/bidi docs.
   */
  themeFontLang?: WritableRecord & { eastAsia?: string; bidi?: string };
  /** Automatically hyphenate eligible paragraphs (`w:autoHyphenation`). */
  autoHyphenation?: boolean;
  /** Keep all-capital words unhyphenated (`w:doNotHyphenateCaps`). */
  doNotHyphenateCaps?: boolean;
  /** Maximum consecutive automatically hyphenated lines; zero means unlimited. */
  consecutiveHyphenLimit?: number;
  /** Legacy hyphenation zone (`w:hyphenationZone`) in twips; retained for compatibility tooling. */
  hyphenationZoneTwips?: number;
  /** Word/OOXML document-wide line-breaking overrides. */
  lineBreakRules?: WritableRecord & {
    noLineBreaksBefore?: WritableRecord & {
      language?: string;
      characters: string;
    };
    noLineBreaksAfter?: WritableRecord & {
      language?: string;
      characters: string;
    };
    useLegacyEthiopicAmharicRules?: boolean;
  };
  /** Move a break-only paragraph mark onto the page after its hard page break. */
  splitPageBreakAndParagraphMark?: boolean;
  /**
   * Document-wide endnote properties from `w:settings/w:endnotePr`
   * (§17.11.4). Layout reads where endnotes are placed (`w:pos`); their numbers
   * follow each section's own `w:endnotePr`.
   */
  endnotePr?: EndnoteProperties;
};

/** DOCX package conformance classes. */
export const DOCX_CONFORMANCE_CLASSES: Readonly<{
  readonly STRICT: "strict";
  readonly TRANSITIONAL: "transitional";
  readonly UNKNOWN: "unknown";
}> = Object.freeze({
  STRICT: "strict",
  TRANSITIONAL: "transitional",
  UNKNOWN: "unknown",
} as const);

/** Conformance class detected from a DOCX package. */
export type DocxConformanceClass =
  (typeof DOCX_CONFORMANCE_CLASSES)[keyof typeof DOCX_CONFORMANCE_CLASSES];

/** Complete DOCX package structure. */
export type DocxPackage = WritableRecord & {
  /** Conformance class detected from the main document namespace. */
  conformanceClass?: DocxConformanceClass;
  /**
   * The markup the reader captured in each part, filled once from the read
   * and never by an operation. Every peer of a room reads the same base
   * package, so every peer admits the same restored markup. Never saved. A
   * package built without a read states an explicit empty map; one that
   * states nothing cannot restore markup, and a room refuses it at setup
   * (`readerCapturesIn` in `@stll/docx-core/ops`).
   */
  readerCaptures?: ReaderCaptures;
  /**
   * The prefix each foreign attribute namespace is written under, one URI per
   * prefix across every part. A read derives it and an op extends it; an undo
   * leaves an entry nothing uses any more, which a save never declares.
   */
  foreignNamespaces?: ForeignNamespaces;
  /** Document body */
  document: DocumentBody;
  /** Document-wide settings (`word/settings.xml`). */
  settings?: DocumentSettings;
  /** Style definitions */
  styles?: StyleDefinitions | undefined;
  /** Theme */
  theme?: Theme;
  /** Numbering definitions */
  numbering?: NumberingDefinitions | undefined;
  /** Font table */
  fontTable?: FontTable;
  /** Footnotes */
  footnotes?: Footnote[];
  /**
   * The `w:separator` footnote (§17.11.23): the story each page's footnote
   * area opens with. Kept apart from `footnotes`, which holds normal notes
   * only, so it is read for layout and never edited or written back.
   */
  footnoteSeparator?: Footnote;
  /**
   * The `w:continuationSeparator` footnote (§17.11.23): the story a page's
   * footnote area opens with while a note continues onto that page. Read for
   * layout only, as `footnoteSeparator` is.
   */
  footnoteContinuationSeparator?: Footnote;
  /** Endnotes */
  endnotes?: Endnote[];
  /**
   * The `w:separator` endnote (§17.11.23): the story each endnote area opens
   * with. Read for layout only, as `footnoteSeparator` is.
   */
  endnoteSeparator?: Endnote;
  /**
   * The `w:continuationSeparator` endnote (§17.11.23): the story each page an
   * endnote area continues onto opens with. Read for layout only.
   */
  endnoteContinuationSeparator?: Endnote;
  /** Headers by relationship ID */
  headers?: Map<string, HeaderFooter>;
  /** Footers by relationship ID */
  footers?: Map<string, HeaderFooter>;
  /** Document relationships */
  relationships?: RelationshipMap | undefined;
  /** Media files */
  media?: Map<string, MediaFile> | undefined;
  /**
   * Parts copied in from another package with pasted content that names
   * them, by path, until a save writes them into the package.
   */
  copiedParts?: Map<string, CopiedPackagePart> | undefined;
  /**
   * The relationships of the footnotes, endnotes and comments parts, keyed
   * `footnotes`, `endnotes` and `comments`, and of each header and footer
   * part, keyed `header:<rId>` or `footer:<rId>` by the main document
   * relationship naming it: the ids kept markup in a note, a comment, a
   * header or a footer (an opaque drawing, an embedded object, kept block
   * markup) names its parts by.
   */
  annotationRelationships?: Map<string, RelationshipMap> | undefined;
  /** Document properties */
  properties?: WritableRecord & {
    title?: string;
    subject?: string;
    creator?: string;
    keywords?: string;
    description?: string;
    lastModifiedBy?: string;
    category?: string;
    company?: string;
    manager?: string;
    template?: string;
    revision?: number;
    created?: Date;
    modified?: Date;
    custom?: WritableRecord & Record<string, string>;
  };
};

/**
 * Complete parsed DOCX document
 */
export type Document = WritableRecord & {
  /** Runtime editor policy. Never sourced from or serialized into OOXML. */
  editorProtection?: "password";
  /** DOCX package with all parsed content */
  package: DocxPackage;
  /** Original ArrayBuffer for round-trip */
  originalBuffer?: ArrayBuffer;
  /** Detected template variables ({{...}}) */
  templateVariables?: string[];
  /** Font families referenced in the document (extracted during parsing for deferred loading) */
  requiredFonts?: string[];
  /** Parsing warnings/errors, each one rendered from `parseWarnings`. */
  warnings?: string[];
  /** The same warnings as data: a stable code, a location, and the value. */
  parseWarnings?: ParseWarning[];
};

/** Standard package relationships owned by semantic comment operations. */
export const COMMENT_PART_RELATIONSHIPS = {
  comments: {
    type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
    target: "comments.xml",
  },
  commentsExtended: {
    type: "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
    target: "commentsExtended.xml",
  },
} as const;

export const PROTECTED_READ_ONLY =
  "Password-protected documents open for reading only.";
const ProtectedDocumentErrorBase: TaggedErrorClass<"ProtectedDocumentError"> =
  TaggedError("ProtectedDocumentError");
export class ProtectedDocumentError extends ProtectedDocumentErrorBase<{
  message: string;
}> {}
type Protection = { readonly editorProtection?: Document["editorProtection"] };
export const isProtectedDocument = (document: Protection): boolean =>
  document.editorProtection === "password";
export const assertDocumentWritable = (document: Protection): void => {
  if (isProtectedDocument(document))
    throw new ProtectedDocumentError({ message: PROTECTED_READ_ONLY });
};
