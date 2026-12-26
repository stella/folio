/**
 * Document Content Model
 *
 * All content-bearing types: runs, hyperlinks, bookmarks, fields,
 * images, shapes, tables, lists, paragraphs, headers/footers,
 * footnotes/endnotes, and sections.
 *
 * These types form a deeply interrelated tree (Paragraph ↔ Table ↔ ShapeTextBody)
 * and are kept together to avoid circular import issues.
 */

import type { BorderSpec, ColorValue, DrawingColorValue } from "./colors";
import type { WritableRecord } from "./deepReadonly";
import type {
  ParagraphFormatting,
  TableCellFormatting,
  TableFormatting,
  TablePropertyExceptionFormatting,
  TableRowFormatting,
  TextDirection,
  TextFormatting,
} from "./formatting";
import type { ListRendering, NumberFormat } from "./lists";
import type {
  PreservedAttribute,
  PreservedChild,
  PreservedMarkup,
} from "./preservedMarkup";
import type { PresetLineDashValue } from "./presetLineDash";
import type { PreviewDescriptor } from "./preview";
import type { RelationshipId } from "./relationshipId";
import type { ThemeColorValue } from "./themeColor";

// ============================================================================
// RUN CONTENT TYPES
// ============================================================================

/**
 * Plain text content
 */
export type TextContent = WritableRecord & {
  type: "text";
  /** The text string */
  text: string;
};

/**
 * Tab character
 */
export type PositionalTab = WritableRecord & {
  relativeTo?: "margin" | "indent";
  alignment?: "left" | "center" | "right";
  leader?: "none" | "dot" | "hyphen" | "underscore" | "middleDot";
};

export type TabContent = WritableRecord & {
  type: "tab";
  /** Word positional-tab properties (`w:ptab`); absent for a regular `w:tab`. */
  positional?: PositionalTab;
};

/**
 * Line break
 */
export type BreakContent = WritableRecord &
  (
    | {
        type: "break";
        /** The distinct carriage-return element, which cannot carry break attributes. */
        sourceElement: "cr";
        breakType?: never;
        clear?: never;
      }
    | {
        type: "break";
        /** Absent and `br` both serialize as the standard break element. */
        sourceElement?: "br";
        /** Break type */
        breakType?: "page" | "column" | "textWrapping";
        /** Clear type for text wrapping break */
        clear?: "none" | "left" | "right" | "all";
      }
  );

/**
 * Symbol character (special font character)
 */
export type SymbolContent = WritableRecord & {
  type: "symbol";
  /** Font name */
  font: string;
  /** Character code */
  char: string;
};

const OOXML_SYMBOL_CHARACTER_PATTERN = /^[\dA-Fa-f]{4}$/u;

/** Whether a symbol character is exactly four hexadecimal digits. */
export const isOoxmlSymbolCharacter = (value: string): boolean =>
  OOXML_SYMBOL_CHARACTER_PATTERN.test(value);

/**
 * Footnote or endnote reference
 */
export type NoteReferenceContent = WritableRecord & {
  type: "footnoteRef" | "endnoteRef";
  /** Note ID */
  id: number;
  /** An authored custom reference mark follows this reference. */
  customMarkFollows?: boolean;
};

/** The authored automatic reference mark inside a note body (w:footnoteRef/w:endnoteRef). */
export type NoteMarkerContent = WritableRecord & {
  type: "noteMarker";
  kind: "footnote" | "endnote";
};

/** IDs reserved for the separator records in footnotes.xml and endnotes.xml. */
export const RESERVED_NOTE_REFERENCE_IDS = [-1, 0] as const;

/** Whether an id can name a note from a body reference. */
export const isNoteReferenceId = (id: number): boolean =>
  RESERVED_NOTE_REFERENCE_IDS.every((reserved) => id !== reserved);

/**
 * Field character (begin/separate/end)
 */
export type FieldCharContent = WritableRecord & {
  type: "fieldChar";
  /** Field character type */
  charType: "begin" | "separate" | "end";
  /** `@w:fldLock`: absent states nothing, `false` is an explicit unlock. */
  fldLock?: boolean;
  /** `@w:dirty`: absent states nothing, `false` explicitly forbids a recompute. */
  dirty?: boolean;
  /**
   * Cached display value from a child `<w:numberingChange w:original="…"/>`.
   * Word writes this on the end fldChar of self-numbering fields (LISTNUM,
   * AUTONUM, …) so the static "(a)" / "1." text is recoverable without
   * re-evaluating the field. Used as a fallback `fieldResult` when the
   * field has no `separate` run.
   */
  originalValue?: string;
  /** That `w:numberingChange`, verbatim: a tracked change of its own. */
  numberingChangeXml?: string;
};

/**
 * Field instruction text
 */
export type InstrTextContent = WritableRecord & {
  type: "instrText";
  /** Field instruction */
  text: string;
};

/**
 * Soft hyphen
 */
export type SoftHyphenContent = WritableRecord & {
  type: "softHyphen";
};

/**
 * Non-breaking hyphen
 */
export type NoBreakHyphenContent = WritableRecord & {
  type: "noBreakHyphen";
};

/** Cached pagination boundary emitted by a previous layout pass. */
export type RenderedPageBreakContent = WritableRecord & {
  type: "renderedPageBreak";
};

/**
 * A run child folio does not model, kept byte-for-byte at its source position.
 *
 * Dropping one is worse than a loss. The parser's keep rule asks the source
 * element whether a run carried a payload while the serializer writes the
 * model, so an unmodelled child makes the two disagree for exactly one save:
 * save 1 writes a run with nothing in it, the next parse drops that run, and
 * save 2 differs from save 1. Holding the markup in the model is what makes
 * parse∘serialize a fixed point for the whole class at once.
 */
export type PreservedXmlContent = WritableRecord & {
  type: "preservedXml";
  /** Replayable markup for one run child, as `captureVerbatimXml` wrote it. */
  xml: string;
  /**
   * The visible text the markup contributes, empty when it shows nothing.
   * `w:ruby` is the case that matters: its `w:rubyBase` is the text a reader
   * sees, so text extraction, markdown and layout would otherwise lose a word.
   */
  text: string;
};

/** Raw XML handling modes for drawings that Folio cannot model completely. */
export const DRAWING_RAW_XML_MODES = {
  PRESERVE_ONLY: "preserveOnly",
  /** The modeled image is a rendered preview of richer markup, so regeneration cannot reproduce the drawing. */
  PREVIEW_ONLY: "previewOnly",
} as const;

/**
 * The image fields naming a drawing's media and identity rather than how it is
 * drawn. A drawing's raw capture is not fingerprinted over them, so a change
 * to them alone still replays the capture.
 */
export const IMAGE_MEDIA_FIELDS: readonly [
  "id",
  "rId",
  "src",
  "mimeType",
  "filename",
] = Object.freeze([
  "id",
  "rId",
  "src",
  "mimeType",
  "filename",
] as const satisfies readonly (keyof Image)[]);

/** One string as a list of the strings it holds: none when absent. */
const heldMarkup = (markup: string | undefined): readonly string[] =>
  markup === undefined ? [] : [markup];

/**
 * The image fields holding markup as the reader captured it, each read as the
 * strings it holds. Saving writes them verbatim, so the reader owns them: an
 * operation may keep, drop or restore one, never author one, and apply admits
 * a value only as the drawing holds it or as the reader captured it in the
 * same part ({@link DocxPackage.readerCaptures}).
 */
export const IMAGE_CAPTURED_MARKUP: Readonly<
  Record<
    "outline" | "hlinkClick" | "hlinkHover" | "docPrExtension",
    (image: Image) => readonly string[]
  >
> = {
  outline: (image) => heldMarkup(image.outline?.rawXml),
  hlinkClick: (image) => heldMarkup(image.hlinkClickSource?.xml),
  hlinkHover: (image) => heldMarkup(image.hlinkHoverXml),
  docPrExtension: (image) => image.docPrExtensions ?? [],
};

export type CapturedMarkupKind = keyof typeof IMAGE_CAPTURED_MARKUP;

/**
 * The markup the reader captured in each part, by kind: what an operation may
 * restore there. A part is the body, `header:<rId>`, `footer:<rId>`, or one
 * key for all footnotes and one for all endnotes, since a captured link
 * resolves only against its own part's relationships.
 */
export type ReaderCaptures = {
  readonly [part: string]: {
    readonly [Kind in CapturedMarkupKind]: readonly string[];
  };
};

/**
 * The captures of a package no reader built: a new document, or a scratch
 * package an operation walks. Nothing in it may be restored.
 */
export const NO_READER_CAPTURES: ReaderCaptures = Object.freeze({});

/** Raw XML handling mode for a drawing. */
export type DrawingRawXmlMode =
  (typeof DRAWING_RAW_XML_MODES)[keyof typeof DRAWING_RAW_XML_MODES];

/** Drawing/image reference with replayable XML required for preservation-only content. */
export type DrawingContent = WritableRecord &
  (
    | {
        type: "drawing";
        /** Image data */
        image: Image;
        /** Original OOXML for package-preserving round-trips while the editable image is unchanged. */
        rawXml?: string;
        /** Editable image projection fingerprint when `rawXml` was captured, used to invalidate replay after model edits. */
        rawImageFingerprint?: string;
        rawXmlMode?: never;
        liftedTextBoxes?: never;
      }
    | {
        type: "drawing";
        /** Image data */
        image: Image;
        /** Original OOXML required to replay a drawing without an editable projection. */
        rawXml: string;
        /** Explicitly classifies raw XML that has no editable projected representation. */
        rawXmlMode: typeof DRAWING_RAW_XML_MODES.PRESERVE_ONLY;
        liftedTextBoxes?: never;
      }
    | {
        type: "drawing";
        /** A render of `rawXml`, not a projection of it: editing it cannot describe the drawing. */
        image: Image;
        /** Original OOXML, the only faithful representation of the drawing. */
        rawXml: string;
        /** Required: a stale fingerprint is what marks the preview unsaveable rather than regenerable. */
        rawImageFingerprint: string;
        rawXmlMode: typeof DRAWING_RAW_XML_MODES.PREVIEW_ONLY;
        /**
         * The text boxes read out of the group or canvas this previews, which
         * stand after it as text boxes of their own; absent when it lifted
         * none. Only these go back into its XML.
         */
        liftedTextBoxes?: LiftedGroupTextBoxes;
      }
  );

/**
 * The `mc:AlternateContent` element a shape was read from.
 *
 * The shape models the `mc:Choice` branch; `mc:Fallback` repeats the shape for
 * consumers that cannot process that branch (ECMA-376 Part 3), typically as VML
 * holding a second copy of the text. The element is written back whole while
 * the shape is unedited. A text-only edit updates both branches; other edits
 * regenerate the Choice and drop the Fallback rather than replaying stale geometry.
 */
export type ShapeAlternateContent = WritableRecord & {
  /** The whole element, every branch included, as `captureVerbatimXml` wrote it. */
  verbatimXml: string;
  /** Fingerprint of the modeled shape when the element was captured. */
  verbatimFingerprint: string;
  verbatimStructureFingerprint?: string;
};

/**
 * Shape reference
 */
export type ShapeContent = WritableRecord & {
  type: "shape";
  /** Shape data */
  shape: Shape;
  /** Present when the shape was the only content of an `mc:AlternateContent` branch. */
  alternateContent?: ShapeAlternateContent;
};

/**
 * All possible run content types
 */
export type RunContent =
  | TextContent
  | TabContent
  | BreakContent
  | SymbolContent
  | NoteReferenceContent
  | NoteMarkerContent
  | FieldCharContent
  | InstrTextContent
  | SoftHyphenContent
  | NoBreakHyphenContent
  | RenderedPageBreakContent
  | PreservedXmlContent
  | DrawingContent
  | ShapeContent;

// ============================================================================
// RUN (w:r)
// ============================================================================

/**
 * A run is a contiguous region of text with the same formatting
 */
export type Run = WritableRecord & {
  type: "run";
  /** Text formatting properties */
  formatting?: TextFormatting;
  /** Run-level tracked property changes (w:rPrChange) */
  propertyChanges?: RunPropertyChange[];
  /** Run content (text, tabs, breaks, etc.) */
  content: RunContent[];
  /**
   * Attributes `w:r` carried that this record has no field for.
   *
   * `CT_R` declares `w:rsidR`, `w:rsidDel` and `w:rsidRPr`, and folio rebuilt
   * every run without them. The remainder survives a save; the editor has no
   * run record to carry it on, which the container contract states and the
   * census records as `editorProjection`.
   */
  preservedAttributes?: PreservedAttribute[];
};

// ============================================================================
// HYPERLINKS & BOOKMARKS
// ============================================================================

/**
 * Hyperlink (w:hyperlink)
 */
export type Hyperlink = WritableRecord & {
  type: "hyperlink";
  /** Relationship ID for external link */
  rId?: string;
  /** Resolved URL (from relationships) */
  href?: string;
  /** Internal bookmark anchor */
  anchor?: string;
  /** Tooltip text */
  tooltip?: string;
  /** Target frame */
  target?: string;
  /** Link history tracking */
  history?: boolean;
  /** Document location */
  docLocation?: string;
  /**
   * The link's content: runs, bookmark and comment markers, the transparent wrappers,
   * and markup folio does not model kept where the source put it.
   *
   * `CT_Hyperlink` is `EG_PContent`, so a link may hold a permission range, a
   * proofing error or a custom-XML revision range between its runs. The
   * capture is a member of this union rather than a sink beside it for the
   * reason `PreservedInline` gives: position inside the link is what decides
   * whether the markup goes with the link when the link moves.
   *
   * `EG_PContent` also declares `w:bdo`, `w:dir`, `w:smartTag` and the
   * run-level `w:customXml`, so an author may write `w:hyperlink > w:bdo`.
   * That is the parse leg only: the editor carries a wrapper as a mark and the
   * save leg writes the canonical order, wrapper outside the link.
   *
   * A complex field whose `begin` and `end` both sit inside the link is one
   * child: a table of contents links each entry's page number, a
   * `PAGEREF`, together with its heading text.
   */
  children: (
    | Run
    | ComplexField
    | BookmarkStart
    | BookmarkEnd
    | CommentRangeStart
    | CommentRangeEnd
    | CommentReference
    | InlineWrapper
    | MoveFromRangeStart
    | MoveFromRangeEnd
    | MoveToRangeStart
    | MoveToRangeEnd
    | PreservedInline
  )[];
};

/**
 * Which side of a `w:customXml` element a range marker was displaced to
 * (`w:displacedByCustomXml`, ST_DisplacedByCustomXml).
 */
export type DisplacedByCustomXml = "next" | "prev";

/**
 * The attributes of `CT_MarkupRange`, the base type of every range marker:
 * bookmarks, comment ranges, move ranges and their ends.
 *
 * The three types below mirror the schema's own derivation chain
 * (`CT_MarkupRange` → `CT_Bookmark` → `CT_MoveBookmark`) so a marker's model
 * is the element's attribute set rather than a hand-picked subset of it. Every
 * marker that lost attributes on save lost them by declaring its own fields.
 */
export type MarkupRangeMarker = WritableRecord & {
  /** Pairs a start with its end (`w:id`). */
  id: number;
  displacedByCustomXml?: DisplacedByCustomXml;
  /**
   * Review state, never written: a resolution kept this marker from removed
   * content and it stands between pieces of a record that content cut,
   * waiting for them to meet.
   */
  keptCut?: KeptCut;
};

/**
 * The cut a kept range marker stands in: the date of the revision it was kept
 * from, and the pending changes beside the marker that took its seam and hold
 * a piece of that cut (`holders`): resolved, such a change takes the marker
 * with no alike record across from it.
 */
export type KeptCut = WritableRecord & {
  keptFrom: string;
  holders?: KeptCutHolders;
};

/**
 * The revision ids of the pending changes either side of a kept marker that
 * hold a piece of its cut: the one before it, the one after it, or both. A
 * holder no longer standing beside the marker holds nothing. A seam-scoped
 * marker waits on the whole cut, even where it has a holder on one side.
 */
export type KeptCutHolders = WritableRecord & { scope?: "seam" } & (
    { before: number; after?: number } | { before?: number; after: number }
  );

/** Added-revision ancestors that own a copied bookmark or move boundary. */
type CopyOriginAncestorOrdinals = readonly [number, ...number[]];

type CopyOriginMarker = WritableRecord & {
  /** Nearest added revision ancestor is ordinal 0. */
  copyOriginAncestors?: CopyOriginAncestorOrdinals;
};

/** `CT_Bookmark`: a named range, optionally scoped to table columns. */
export type BookmarkRangeMarker = MarkupRangeMarker &
  WritableRecord & {
    name: string;
    /** Column index for table bookmarks */
    colFirst?: number;
    colLast?: number;
  };

/**
 * `CT_MoveBookmark`: a bookmark range attributed to the move that created it.
 *
 * The schema makes `w:author` required, so the field is not optional: a marker
 * that cannot name an author cannot be written at all, and the parser supplies
 * the same `Unknown` fallback a tracked change gets. `w:date` is required too,
 * but a date folio does not have is not a date it may invent, so a document
 * that arrived without one keeps arriving without one.
 */
export type MoveBookmarkMarker = BookmarkRangeMarker &
  WritableRecord & {
    author: string;
    date?: string;
  };

/**
 * Bookmark start marker (w:bookmarkStart)
 */
export type BookmarkStart = WritableRecord & {
  type: "bookmarkStart";
} & BookmarkRangeMarker &
  CopyOriginMarker;

/**
 * Bookmark end marker (w:bookmarkEnd)
 */
export type BookmarkEnd = WritableRecord & {
  type: "bookmarkEnd";
} & MarkupRangeMarker &
  CopyOriginMarker;

/**
 * A bookmark marker standing between a container's own children.
 *
 * `CT_Tbl` declares `w:bookmarkStart`/`w:bookmarkEnd` beside its rows and
 * `CT_Row` beside its cells, and neither a row nor a cell is what the marker
 * is, so there is no union member for it to be: this is the sink's shape, with
 * `index` counting the modelled siblings that preceded it. What it is *not* is
 * the sink itself. The verbatim sink keeps bytes, and bytes are invisible to
 * the passes that pair a start with its end, so a table- or row-level bookmark
 * captured that way takes its partner down with it. The marker stays typed;
 * only its position is an index.
 *
 * The index drifts when a column or a row is inserted or deleted around it,
 * which is the same honest cost {@link TableRow.preserved} carries and the
 * reason {@link BlockContent} admits the marker as a member wherever it can.
 */
export type PositionedBookmarkMarker = WritableRecord & {
  /** Modelled siblings (rows for a table, cells for a row) that preceded it. */
  index: number;
  /** Source order shared with other positioned row children. */
  sourceOrder?: number;
  marker: BookmarkStart | BookmarkEnd;
  /** Row- or cell-level controls whose content held this marker. */
  contentControls?: SdtProperties[];
  /** Table/row custom-XML wrappers whose content held this marker. */
  /** Original mixed order of transparent wrappers around this marker. */
  carrierStack?: TableContentCarrier[];
};

export type PositionedMoveRangeMarker = WritableRecord &
  Omit<PositionedBookmarkMarker, "marker"> & {
    marker:
      MoveFromRangeStart | MoveFromRangeEnd | MoveToRangeStart | MoveToRangeEnd;
  };

// ============================================================================
// FIELDS
// ============================================================================

/**
 * Known field types
 */
export type FieldType =
  | "PAGE"
  | "NUMPAGES"
  | "NUMWORDS"
  | "NUMCHARS"
  | "DATE"
  | "TIME"
  | "CREATEDATE"
  | "SAVEDATE"
  | "PRINTDATE"
  | "AUTHOR"
  | "TITLE"
  | "SUBJECT"
  | "KEYWORDS"
  | "COMMENTS"
  | "FILENAME"
  | "FILESIZE"
  | "TEMPLATE"
  | "DOCPROPERTY"
  | "DOCVARIABLE"
  | "REF"
  | "PAGEREF"
  | "NOTEREF"
  | "HYPERLINK"
  | "TOC"
  | "TOA"
  | "INDEX"
  | "SEQ"
  | "STYLEREF"
  | "AUTONUM"
  | "AUTONUMLGL"
  | "AUTONUMOUT"
  | "LISTNUM"
  | "IF"
  | "MERGEFIELD"
  | "NEXT"
  | "NEXTIF"
  | "ASK"
  | "SET"
  | "QUOTE"
  | "INCLUDETEXT"
  | "INCLUDEPICTURE"
  | "SYMBOL"
  | "ADVANCE"
  | "EDITTIME"
  | "REVNUM"
  | "SECTION"
  | "SECTIONPAGES"
  | "USERADDRESS"
  | "USERNAME"
  | "USERINITIALS"
  | "UNKNOWN";

/**
 * Simple field (w:fldSimple)
 */
export type SimpleField = WritableRecord & {
  type: "simpleField";
  /** Field instruction (e.g., "PAGE \\* MERGEFORMAT") */
  instruction: string;
  /** Parsed field type */
  fieldType: FieldType;
  /**
   * The field's cached display, the transparent wrappers around it, and any
   * markup folio does not model between the runs that carry it.
   * `CT_SimpleField` is `EG_PContent` plus `w:fldData`, so everything
   * `EG_PContent` admits can sit here, `w:bdo` / `w:dir` / `w:smartTag` /
   * `w:customXml` among them.
   *
   * It holds what a tracked change inside it holds: resolving that change
   * keeps its content where it stood, inside the field, so the bookmark,
   * comment and move-range boundaries, fields, content controls and
   * equations a change held stay field content. The parser reads the
   * field's own boundaries as the markup it keeps.
   */
  content: TrackedRunContent[];
  /** `@w:fldLock`: absent states nothing, `false` is an explicit unlock. */
  fldLock?: boolean;
  /** `@w:dirty`: absent states nothing, `false` explicitly forbids a recompute. */
  dirty?: boolean;
};

/**
 * Complex field (w:fldChar begin/separate/end with w:instrText)
 */
export type ComplexField = WritableRecord & {
  type: "complexField";
  /** Field instruction */
  instruction: string;
  /** Parsed field type */
  fieldType: FieldType;
  /** Field code runs */
  fieldCode: Run[];
  /** Display result runs */
  fieldResult: Run[];
  /**
   * Run formatting captured from the field's structural run(s) (`w:rPr` on the
   * `begin`/code run). Used as the run-formatting fallback when the field has
   * no separate result run to read it from, e.g. a footer `PAGE` number whose
   * formatting lives on the field run (eigenpal/docx-editor#909).
   */
  formatting?: TextFormatting;
  /** `@w:fldLock`: absent states nothing, `false` is an explicit unlock. */
  fldLock?: boolean;
  /** `@w:dirty`: absent states nothing, `false` explicitly forbids a recompute. */
  dirty?: boolean;
  /** Captured `w:ffData` on the begin field character, including form state. */
  formFieldDataXml?: string;
  /** Captured `w:numberingChange` on the end field character. */
  numberingChangeXml?: string;
  /**
   * `fieldResult` is a display fallback the reader synthesized (e.g. a legacy
   * `FORMCHECKBOX` with no cached result run), not content this
   * field's source ever authored. A serializer honoring this leaves the
   * result out, so an unedited field keeps its original, resultless bytes
   * instead of gaining a run the source never had.
   */
  fieldResultIsFallback?: boolean;
};

export type Field = SimpleField | ComplexField;

// ============================================================================
// IMAGES
// ============================================================================

/**
 * Image size specification
 */
export type ImageSize = WritableRecord & {
  /** Width in EMUs (English Metric Units) */
  width: number;
  /** Height in EMUs */
  height: number;
};

/**
 * The four wrap insets, in EMU. Tri-state per key: absent is the element having
 * stated none, which OOXML reads as zero only once no other carrier states one.
 */
export type WrapDistances = WritableRecord & {
  distT?: number;
  distB?: number;
  distL?: number;
  distR?: number;
};

/**
 * The element each wrap inset was authored on.
 *
 * `CT_Inline`, `CT_Anchor` and every `EG_WrapType` member but `wp:wrapNone`
 * declare their own insets, and OOXML reads the wrap child's where it states
 * one and the drawing's otherwise. Two records rather than one, so a rebuild
 * writes each inset back on the element that stated it instead of collecting
 * them all onto the drawing.
 */
export type WrapDistanceSlots = WritableRecord & {
  /** `wp:inline`, or `wp:anchor` for a floating drawing. */
  drawing?: WrapDistances;
  /** The `wp:wrap*` child of an anchor. */
  wrapChild?: WrapDistances;
};

/**
 * The element each `wp:effectExtent` was authored on.
 *
 * `CT_Inline` and `CT_Anchor` declare one, and so do `CT_WrapSquare` and
 * `CT_WrapTopBottom`. The drawing's is the object's own effect reservation,
 * which is what {@link ImagePadding} holds; the wrap child's is the reservation
 * the text flow is computed against, a second value with a second owner. Two
 * records rather than one, so a rebuild writes each back on the element that
 * stated it instead of collecting both onto the drawing.
 */
export type EffectExtentSlots = WritableRecord & {
  /** `wp:inline`, or `wp:anchor` for a floating drawing. */
  drawing?: ImagePadding;
  /** The `wp:wrapSquare` or `wp:wrapTopAndBottom` child of an anchor. */
  wrapChild?: ImagePadding;
};

/** A point on a wrap polygon. */
export type WrapPolygonPoint = WritableRecord & { x: number; y: number };

/**
 * `CT_WrapPath`: the outline text flows around a tight or through wrap.
 *
 * The coordinates are the type's own relative space (a 21600-unit box over the
 * drawing's extent), not EMU, and are kept exactly as authored.
 */
export type ImageWrapPolygon = WritableRecord & {
  /** `@edited`: absent states nothing, `false` is an explicit "generated". */
  edited?: boolean;
  /** `wp:start`, which `CT_WrapPath` requires. */
  start: WrapPolygonPoint;
  /** `wp:lineTo` in document order; `CT_WrapPath` requires at least two. */
  lineTo: WrapPolygonPoint[];
};

/**
 * Image wrap type for floating images
 */
export type ImageWrap = WritableRecord & {
  type:
    | "inline"
    | "square"
    | "tight"
    | "through"
    | "topAndBottom"
    | "behind"
    | "inFront";
  /** Wrap text direction */
  wrapText?: "bothSides" | "left" | "right" | "largest";
  /** The inset in force: the wrap child's where it stated one, the drawing's otherwise. */
  distT?: number;
  distB?: number;
  distL?: number;
  distR?: number;
  /** Which element stated each of the insets above. */
  distanceSlots?: WrapDistanceSlots;
  /** Which element stated a `wp:effectExtent`; the drawing's is the one in force. */
  effectExtentSlots?: EffectExtentSlots;
  /** `wp:wrapPolygon`, which `wp:wrapTight` and `wp:wrapThrough` require. */
  polygon?: ImageWrapPolygon;
};

/**
 * The three authored strings every `CT_NonVisualDrawingProps` carries:
 * `wp:docPr`, `pic:cNvPr` and `wps:cNvPr` each have their own set, and they are
 * the object's accessible name and alt text rather than folio's to mint.
 */
export type NonVisualDrawingNames = WritableRecord & {
  /** `@name`, schema-required, so `""` means the object was never named. */
  name?: string;
  /** `@descr`: alt text, accessibility content. */
  alt?: string;
  /** `@title`. */
  title?: string;
};

/**
 * `wp:anchor`'s own attributes, and the `wp:simplePos` offsets beside them.
 *
 * A picture, a shape and a text box are the same `CT_Anchor` with a different
 * graphic inside, so they share one record: a serializer that owned only the
 * picture wrote constants for the other two, and two pictures a document
 * deliberately stacked came back on one layer.
 *
 * Tri-state per attribute. Absent is the author having stated nothing, and a
 * rebuild then writes OOXML's own default for the five `CT_Anchor` requires
 * rather than a value folio chose.
 */
export type DrawingAnchor = WritableRecord & {
  /** `@simplePos`: position from `wp:simplePos` rather than `positionH`/`positionV`. */
  useSimplePosition?: boolean;
  /** `wp:simplePos` itself, in EMUs. */
  simplePosition?: WritableRecord & { x: number; y: number };
  /** `@relativeHeight`: z-order among the anchors on a page. */
  relativeHeight?: number;
  /** `@locked`: the anchor may not be moved. */
  locked?: boolean;
  /** `@layoutInCell`: an anchor in a table cell is confined to the cell. */
  layoutInCell?: boolean;
  /** `@allowOverlap`: anchored objects may overlap one another. */
  allowOverlap?: boolean;
  /** `@hidden`: not `wp:docPr@hidden`, which hides the drawing itself. */
  hidden?: boolean;
};

/**
 * Position for floating images
 */
export type ImagePosition = WritableRecord & {
  /** Horizontal positioning */
  horizontal: WritableRecord & {
    relativeTo:
      | "character"
      | "column"
      | "insideMargin"
      | "leftMargin"
      | "margin"
      | "outsideMargin"
      | "page"
      | "rightMargin";
    alignment?: "left" | "right" | "center" | "inside" | "outside";
    posOffset?: number;
  };
  /** Vertical positioning */
  vertical: WritableRecord & {
    relativeTo:
      | "insideMargin"
      | "line"
      | "margin"
      | "outsideMargin"
      | "page"
      | "paragraph"
      | "topMargin"
      | "bottomMargin";
    alignment?: "top" | "bottom" | "center" | "inside" | "outside";
    posOffset?: number;
  };
};

/**
 * Image transformation
 */
export type ImageTransform = WritableRecord & {
  /** Rotation in degrees */
  rotation?: number;
  /** Flip horizontal */
  flipH?: boolean;
  /** Flip vertical */
  flipV?: boolean;
};

/**
 * Image padding/margins
 */
export type ImagePadding = WritableRecord & {
  top?: number;
  bottom?: number;
  left?: number;
  right?: number;
};

/**
 * Image crop fractions in [0, 1] applied to each side of the source bitmap.
 * Mirrors the four `<a:srcRect>` attributes (`l`, `t`, `r`, `b`) defined in
 * ECMA-376 §20.1.8.55, stored in 1/100000 units on the wire.
 *
 * eigenpal #424 (image-crop subset).
 */
export type ImageCrop = WritableRecord & {
  left?: number;
  top?: number;
  right?: number;
  bottom?: number;
};

/**
 * `a:graphicFrameLocks` manipulation locks (ECMA-376 §20.1.2.2.19), in schema
 * attribute order. A field is undefined when the authored XML omits the
 * attribute, so a round-trip never materializes a lock the author never wrote.
 */
export type ImageFrameLocks = WritableRecord & {
  noGrp?: boolean;
  noDrilldown?: boolean;
  noSelect?: boolean;
  noChangeAspect?: boolean;
  noMove?: boolean;
  noResize?: boolean;
};

/**
 * A `wp:docPr` link as authored. `rId` is the target it named, so comparing it
 * with the model's tells a retargeted link from an untouched one.
 */
export type ImageDocPrLink = WritableRecord & { xml: string; rId?: string };

/**
 * Embedded image (w:drawing)
 */
export type Image = WritableRecord & {
  type: "image";
  /** Unique ID */
  id?: string;
  /**
   * Relationship id for the image data, absent when the drawing carries none.
   *
   * A `w:drawing` whose graphic is not a picture (a chart, a diagram, an OLE
   * frame) and one with no `a:graphic` at all have no `a:blip`, so there is no
   * id to record. So has no preview folio draws for markup it cannot project.
   * Absence is spelled `undefined` and only `undefined`, which {@link
   * RelationshipId} makes true of the type rather than of its producers: the
   * empty string is not one, so it can never reach a relationship lookup as a
   * key or be written back as `r:embed=""`.
   */
  rId?: RelationshipId;
  /** Resolved image data (base64 or blob URL) */
  src?: string;
  /**
   * Present when the drawing has no image data and is drawn from a description.
   *
   * `src` keeps its meaning — resolved image data — and is not set alongside
   * this. The two are mutually exclusive in practice; they are not modelled as
   * a union because `Image` has thirty other fields and a union over the whole
   * record would churn every consumer. A drawing with neither is the existing
   * "nothing to paint" case and stays valid.
   */
  preview?: PreviewDescriptor | LinePreview;
  /** Image MIME type */
  mimeType?: string;
  /** Original filename */
  filename?: string;
  /** Authored non-visual drawing name (`wp:docPr@name`) */
  docPrName?: string;
  /** Alt text for accessibility */
  alt?: string;
  /** Authored non-visual drawing title (`wp:docPr@title`) */
  title?: string;
  /**
   * `pic:cNvPr`'s own name, alt text and title.
   *
   * The drawing's are `docPrName`, `alt` and `title` above, off `wp:docPr`. A
   * reader names the object from whichever of the two it is looking at, so
   * folding them together loses whichever the source did not repeat, and a
   * rebuild that wrote the media filename here renamed a picture the author
   * had named.
   */
  pictureNames?: NonVisualDrawingNames;
  /** Image size */
  size: ImageSize;
  /** Original size before any transforms */
  originalSize?: ImageSize;
  /** Wrap settings */
  wrap: ImageWrap;
  /** Position for floating images */
  position?: ImagePosition;
  /** Image transformations */
  transform?: ImageTransform;
  /** Padding around image */
  padding?: ImagePadding;
  /** Source-bitmap crop (wp:srcRect), eigenpal #424 */
  crop?: ImageCrop;
  /** `wp:cNvGraphicFramePr > a:graphicFrameLocks`: authored manipulation locks. */
  frameLocks?: ImageFrameLocks;
  /**
   * Opacity in [0, 1] (OOXML `a:alphaModFix amt`). Undefined or `1` means
   * fully opaque. Mirrors eigenpal docx-editor #424.
   */
  opacity?: number;
  /** `wp:anchor`'s own attributes; see {@link DrawingAnchor}. */
  anchor?: DrawingAnchor;
  /**
   * The image carries no information a reader needs, so assistive technology
   * skips it. Word writes this as an extension on `wp:docPr`
   * (`{C183D7F6-B498-43B3-948B-1728B52AA6E4}` holding
   * `adec:decorative val="1"`), not as an attribute: `CT_NonVisualDrawingProps`
   * has no `@decorative`.
   *
   * Not `hidden`. A decorative image is displayed and skipped by a screen
   * reader; a hidden one is not displayed at all.
   */
  decorative?: boolean;
  /** `wp:docPr @hidden`: the drawing is not displayed. */
  hidden?: boolean;
  /**
   * The `a:ext` entries of the `wp:docPr` extension list that folio does not
   * model — a creation id, a local-DPI hint — captured as XML in source order.
   * Written back beside the decorative extension so an extension folio has no
   * opinion about still survives a save.
   */
  docPrExtensions?: string[];
  /** Hyperlink URL for clickable image */
  hlinkHref?: string;
  /** Relationship ID for the clickable image hyperlink */
  hlinkRId?: string;
  /**
   * `a:hlinkClick` as authored. `hlinkRId` names the click target the editor
   * edits; the rest of `CT_Hyperlink` has no model, so the element replays
   * while `rId` says the two agree.
   */
  hlinkClickSource?: ImageDocPrLink;
  /** `a:hlinkHover` as authored; the model holds nothing of it. */
  hlinkHoverXml?: string;
  /** Image outline/border */
  outline?: ShapeOutline;
  /** Image effects */
  effects?: WritableRecord & {
    brightness?: number;
    contrast?: number;
    saturation?: number;
  };
};

// ============================================================================
// SHAPES & TEXT BOXES
// ============================================================================

/**
 * Shape types
 */
export type ShapeType =
  // Basic shapes
  | "rect"
  | "roundRect"
  | "ellipse"
  | "triangle"
  | "rtTriangle"
  | "parallelogram"
  | "trapezoid"
  | "pentagon"
  | "hexagon"
  | "heptagon"
  | "octagon"
  | "decagon"
  | "dodecagon"
  | "star4"
  | "star5"
  | "star6"
  | "star7"
  | "star8"
  | "star10"
  | "star12"
  | "star16"
  | "star24"
  | "star32"
  // Lines and connectors
  | "line"
  | "straightConnector1"
  | "bentConnector2"
  | "bentConnector3"
  | "bentConnector4"
  | "bentConnector5"
  | "curvedConnector2"
  | "curvedConnector3"
  | "curvedConnector4"
  | "curvedConnector5"
  // Arrows
  | "rightArrow"
  | "leftArrow"
  | "upArrow"
  | "downArrow"
  | "leftRightArrow"
  | "upDownArrow"
  | "quadArrow"
  | "leftRightUpArrow"
  | "bentArrow"
  | "uturnArrow"
  | "leftUpArrow"
  | "bentUpArrow"
  | "curvedRightArrow"
  | "curvedLeftArrow"
  | "curvedUpArrow"
  | "curvedDownArrow"
  | "stripedRightArrow"
  | "notchedRightArrow"
  | "homePlate"
  | "chevron"
  | "rightArrowCallout"
  | "downArrowCallout"
  | "leftArrowCallout"
  | "upArrowCallout"
  | "leftRightArrowCallout"
  | "quadArrowCallout"
  | "circularArrow"
  // Flowchart
  | "flowChartProcess"
  | "flowChartAlternateProcess"
  | "flowChartDecision"
  | "flowChartInputOutput"
  | "flowChartPredefinedProcess"
  | "flowChartInternalStorage"
  | "flowChartDocument"
  | "flowChartMultidocument"
  | "flowChartTerminator"
  | "flowChartPreparation"
  | "flowChartManualInput"
  | "flowChartManualOperation"
  | "flowChartConnector"
  | "flowChartOffpageConnector"
  | "flowChartPunchedCard"
  | "flowChartPunchedTape"
  | "flowChartSummingJunction"
  | "flowChartOr"
  | "flowChartCollate"
  | "flowChartSort"
  | "flowChartExtract"
  | "flowChartMerge"
  | "flowChartOnlineStorage"
  | "flowChartDelay"
  | "flowChartMagneticTape"
  | "flowChartMagneticDisk"
  | "flowChartMagneticDrum"
  | "flowChartDisplay"
  // Callouts
  | "wedgeRectCallout"
  | "wedgeRoundRectCallout"
  | "wedgeEllipseCallout"
  | "cloudCallout"
  | "borderCallout1"
  | "borderCallout2"
  | "borderCallout3"
  | "accentCallout1"
  | "accentCallout2"
  | "accentCallout3"
  | "callout1"
  | "callout2"
  | "callout3"
  | "accentBorderCallout1"
  | "accentBorderCallout2"
  | "accentBorderCallout3"
  // Other
  | "actionButtonBlank"
  | "actionButtonHome"
  | "actionButtonHelp"
  | "actionButtonInformation"
  | "actionButtonBackPrevious"
  | "actionButtonForwardNext"
  | "actionButtonBeginning"
  | "actionButtonEnd"
  | "actionButtonReturn"
  | "actionButtonDocument"
  | "actionButtonSound"
  | "actionButtonMovie"
  | "irregularSeal1"
  | "irregularSeal2"
  | "frame"
  | "halfFrame"
  | "corner"
  | "diagStripe"
  | "chord"
  | "arc"
  | "bracketPair"
  | "bracePair"
  | "leftBracket"
  | "rightBracket"
  | "leftBrace"
  | "rightBrace"
  | "can"
  | "cube"
  | "bevel"
  | "donut"
  | "noSmoking"
  | "blockArc"
  | "foldedCorner"
  | "smileyFace"
  | "heart"
  | "lightningBolt"
  | "sun"
  | "moon"
  | "cloud"
  | "snip1Rect"
  | "snip2SameRect"
  | "snip2DiagRect"
  | "snipRoundRect"
  | "round1Rect"
  | "round2SameRect"
  | "round2DiagRect"
  | "plaque"
  | "teardrop"
  | "mathPlus"
  | "mathMinus"
  | "mathMultiply"
  | "mathDivide"
  | "mathEqual"
  | "mathNotEqual"
  | "gear6"
  | "gear9"
  | "funnel"
  | "pieWedge"
  | "pie"
  | "leftCircularArrow"
  | "leftRightCircularArrow"
  | "swooshArrow"
  | "textBox";

/** Authored adjustment formula for a preset DrawingML geometry. */
export type ShapeGeometryAdjustment = WritableRecord & {
  name: string;
  formula: string;
};

/**
 * Shape fill type
 */
export type ShapeFill = WritableRecord & {
  type: "none" | "solid" | "gradient" | "pattern" | "picture";
  /**
   * Authored DrawingML retained when the normalized projection is incomplete.
   * Serializers prefer this value; omit it when modifying the fill.
   */
  rawXml?: string;
  /** Solid fill color */
  color?: DrawingColorValue;
  /** Gradient stops for gradient fill */
  gradient?: WritableRecord & {
    type: "linear" | "radial" | "rectangular" | "path";
    angle?: number;
    /**
     * `a:lin@scaled`: the angle is stated in the unit square and stretched
     * with the fill region (ECMA-376 §20.1.8.41). Absent means not stated.
     */
    scaled?: boolean;
    stops: (WritableRecord & {
      position: number; // 0-100000
      color: DrawingColorValue;
    })[];
  };
};

/**
 * Shape outline/stroke
 */
export type ShapeOutline = WritableRecord & {
  /**
   * Authored DrawingML retained for lossless round-trips. Serializers prefer
   * this value; callers modifying structured outline fields must omit it.
   */
  rawXml?: string;
  /** Line width in EMUs */
  width?: number;
  /** Line color */
  color?: DrawingColorValue;
  /**
   * `a:prstDash@val`: the preset dash pattern, in DrawingML's own vocabulary.
   *
   * Not a CSS `border-style`, though `solid`, `dash` and `dot` are spelled the
   * same in both. `a:custDash` is a different element and is not modelled; an
   * outline that carries one replays through {@link ShapeOutline.rawXml}.
   */
  dash?: PresetLineDashValue;
  /** Line cap */
  cap?: "flat" | "round" | "square";
  /** Line join */
  join?: "bevel" | "miter" | "round";
  /** Head arrow */
  headEnd?: WritableRecord & {
    /** `@type`; absent when the source omits it (the schema default is none). */
    type?: "none" | "triangle" | "stealth" | "diamond" | "oval" | "arrow";
    width?: "sm" | "med" | "lg";
    length?: "sm" | "med" | "lg";
  };
  /** Tail arrow */
  tailEnd?: WritableRecord & {
    /** `@type`; absent when the source omits it (the schema default is none). */
    type?: "none" | "triangle" | "stealth" | "diamond" | "oval" | "arrow";
    width?: "sm" | "med" | "lg";
    length?: "sm" | "med" | "lg";
  };
};

/** What `a:lnRef` gives a line that does not state it itself (`a:ln`). */
export type ShapeStyleLine = WritableRecord & {
  /** `@idx`: the theme's line style, from 1; `0` is no line. */
  index: number;
  /** Absent also where the shape's own `a:ln` states what fills the line. */
  color?: DrawingColorValue;
};

/**
 * A straight line kept as raw XML, as it is painted. Colors stay authored: the
 * theme resolves them where the line is laid out.
 */
export type LinePreview = WritableRecord & {
  kind: "line";
  outline?: ShapeOutline;
  styleLine?: ShapeStyleLine;
};

/**
 * Text body inside a shape
 */
export type ShapeTextBody = WritableRecord & {
  /** Authored DrawingML WordArt metadata. */
  wordArt?: WritableRecord & {
    /** Authored `wps:bodyPr/@fromWordArt`; omitted when the source omitted it. */
    fromWordArt?: boolean;
    preset?: string;
    adjustments?: ShapeGeometryAdjustment[];
  };
  /** Text direction */
  vertical?: boolean;
  /** Rotation */
  rotation?: number;
  /** Anchor/vertical alignment */
  anchor?: "top" | "middle" | "bottom" | "distributed" | "justified";
  /** Anchor center */
  anchorCenter?: boolean;
  /** Auto fit */
  autoFit?: "none" | "normal" | "shape";
  /** Horizontal text wrapping inside the shape */
  textWrap?: "square" | "none";
  /** Text margins */
  margins?: WritableRecord & {
    top?: number;
    bottom?: number;
    left?: number;
    right?: number;
  };
  /** Block content inside the shape */
  content: TableCellBlock[];
};

/**
 * Where a text box sits inside a DrawingML group (`wpg:wgp`; nested levels are
 * `wpg:grpSp`).
 *
 * The group itself is carried by the authored XML of the group drawing right
 * before the text box in its paragraph, past the other text boxes read out of
 * it, so a text box read out of it is a projection of one `wps:wsp` in that XML
 * rather than a drawing of its own: a writer puts the text back into the group
 * and writes no second drawing for it.
 */
export type DrawingGroupChild = WritableRecord & {
  /**
   * Element indices from the `wpg:wgp` down to the `wps:wsp`, one per level,
   * passing through any nested `wpg:grpSp`.
   */
  path: number[];
  /**
   * Fingerprint of the text the group's XML holds at `path`, as read. Only a
   * group whose XML still holds it there takes the text box back.
   */
  text: string;
  /** Fingerprint of the text content as read; a match means it is unedited. */
  content: string;
};

/** A text box read out of a group drawing, as the group's XML holds it. */
export type LiftedGroupTextBox = WritableRecord &
  Pick<DrawingGroupChild, "path" | "text">;

/** The text boxes a group drawing lifted: at least one, or none recorded. */
export type LiftedGroupTextBoxes = [
  LiftedGroupTextBox,
  ...LiftedGroupTextBox[],
];

/**
 * Shape/drawing object (wps:wsp)
 */
export type Shape = WritableRecord & {
  type: "shape";
  /** Shape type preset */
  shapeType: ShapeType;
  /** DrawingML preset geometry when `shapeType === "textBox"` (e.g. `roundRect`). */
  presetGeometry?: Exclude<ShapeType, "textBox">;
  /** Authored preset-geometry adjustments, in document order. */
  geometryAdjustments?: ShapeGeometryAdjustment[];
  /** Unique ID */
  id?: string;
  /** Authored non-visual drawing name (`wp:docPr@name` / `wps:cNvPr@name`) */
  name?: string;
  /** Alt text for accessibility (`wp:docPr@descr` / `wps:cNvPr@descr`) */
  alt?: string;
  /** Authored non-visual drawing title (`wp:docPr@title` / `wps:cNvPr@title`) */
  title?: string;
  /**
   * `wps:cNvPr`'s own name, alt text and title, where the source wrote a set
   * separate from `wp:docPr`'s. A rebuild wrote no `wps:cNvPr` at all, so a
   * shape named inside the graphic lost that name on every edit.
   */
  shapeNames?: NonVisualDrawingNames;
  /** Size in EMUs */
  size: ImageSize;
  /** Position for floating shapes */
  position?: ImagePosition;
  /** Wrap settings */
  wrap?: ImageWrap;
  /** `wp:anchor`'s own attributes; see {@link DrawingAnchor}. */
  anchor?: DrawingAnchor;
  /** Fill */
  fill?: ShapeFill;
  /** Outline/stroke */
  outline?: ShapeOutline;
  /** Transform */
  transform?: ImageTransform;
  /** Text content inside the shape */
  textBody?: ShapeTextBody;
  /** Custom geometry points */
  customGeometry?: string;
  /** Set when this text box is a child of a DrawingML group; see {@link DrawingGroupChild}. */
  groupChild?: DrawingGroupChild;
};

/**
 * Text box (floating text container)
 */
export type TextBox = WritableRecord & {
  type: "textBox";
  /** Unique ID */
  id?: string;
  /** Authored non-visual drawing name (`wp:docPr@name` / `wps:cNvPr@name`) */
  name?: string;
  /** Alt text for accessibility (`wp:docPr@descr` / `wps:cNvPr@descr`) */
  alt?: string;
  /** Authored non-visual drawing title (`wp:docPr@title` / `wps:cNvPr@title`) */
  title?: string;
  /** Size */
  size: ImageSize;
  /** Position */
  position?: ImagePosition;
  /** Wrap settings */
  wrap?: ImageWrap;
  /** `wp:anchor`'s own attributes; see {@link DrawingAnchor}. */
  anchor?: DrawingAnchor;
  /** Fill */
  fill?: ShapeFill;
  /** Outline */
  outline?: ShapeOutline;
  /** DrawingML preset geometry (e.g. `roundRect`) when not a plain rectangle. */
  shapeType?: Exclude<ShapeType, "textBox">;
  /** DrawingML preset geometry adjustment values (`a:avLst/a:gd`). */
  geometryAdjustments?: ShapeGeometryAdjustment[];
  /** DrawingML transform applied to the text-box frame and content. */
  transform?: ImageTransform;
  /** Text and table content */
  content: TableCellBlock[];
  /** Authored DrawingML WordArt metadata. */
  wordArt?: ShapeTextBody["wordArt"];
  /** Text fitting behavior */
  autoFit?: ShapeTextBody["autoFit"];
  /** Horizontal text wrapping inside the box */
  textWrap?: ShapeTextBody["textWrap"];
  /** Vertical text alignment inside the box */
  verticalAlign?: ShapeTextBody["anchor"];
  /** Internal margins */
  margins?: WritableRecord & {
    top?: number;
    bottom?: number;
    left?: number;
    right?: number;
  };
  /** Set when this text box is a child of a DrawingML group; see {@link DrawingGroupChild}. */
  groupChild?: DrawingGroupChild;
};

// ============================================================================
// TABLES
// ============================================================================

/**
 * Table cell
 */
export type TableCell = WritableRecord & {
  type: "tableCell";
  /** Authored cell identifier (`w:tc/@w:id`). */
  id?: string;
  /** Cell formatting */
  formatting?: TableCellFormatting;
  /** Cell-level tracked property changes (w:tcPrChange) */
  propertyChanges?: TableCellPropertyChange[];
  /** Tracked structural changes (cell insert/delete/merge) */
  structuralChange?: TableCellStructuralChange;
  /** Cell content, including block controls nested directly in the cell. */
  content: TableCellBlock[];
  /**
   * The cell-level content controls (`CT_SdtCell`) this cell sits inside,
   * outermost first.
   *
   * See {@link TableRow.contentControls}: a cell-level control is the same
   * shape one level down, and the two share the serializer that re-opens the
   * wrapper.
   */
  contentControls?: SdtProperties[];
  /** Original mixed order of customXml and SDT wrappers around this cell. */
  carrierStack?: TableContentCarrier[];
};

/**
 * A table or row child the verbatim sink kept, including the content-control
 * stack that owned it when it was read.
 *
 * The position alone cannot distinguish a marker just outside a control from
 * one at the start or end of its `w:sdtContent`. Carrying the stack keeps the
 * marker inside its authored wrapper and prevents one control from being
 * rebuilt as two wrappers around the children on either side of it.
 */
export type TablePreservedMarkup = WritableRecord & {
  children?: (PreservedChild &
    WritableRecord & {
      sourceOrder?: number;
      contentControls?: SdtProperties[];
      carrierStack?: TableContentCarrier[];
    })[];
};

/** Replayable shell for a transparent custom-XML wrapper around table structure. */
export type TableCustomXmlWrapper = WritableRecord & {
  /** Parser-assigned identity; equal shell markup can still name distinct wrappers. */
  id: number;
  openingXml: string;
  closingXml: string;
};

/** Ordered transparent carrier stack on table, row and cell children. */
export type TableContentCarrier = WritableRecord &
  (
    | { type: "customXml"; wrapper: TableCustomXmlWrapper }
    | { type: "sdt"; properties: SdtProperties }
  );

/**
 * Table row
 */
export type TableRow = WritableRecord & {
  type: "tableRow";
  /** Row formatting */
  formatting?: TableRowFormatting;
  /**
   * The table properties this row overrides (`w:tblPrEx`).
   *
   * `CT_TblPrEx` is the middle of `CT_TblPrBase` — width, justification, cell
   * spacing, indent, borders, shading, layout, cell margins and the look — so
   * it is the table's own property set narrowed to what a row may restate, and
   * it travels in the same shape. Word writes one when a table is built by
   * merging two, and a consumer reads it in place of the table's for this row
   * alone, so losing it silently restyles the row.
   *
   * It is not `formatting`: that is `w:trPr`, the row's own geometry, and the
   * two are different elements in different places in `CT_Row`.
   */
  tablePropertyExceptions?: TablePropertyExceptionFormatting;
  /** Row-level tracked property changes (w:trPrChange) */
  propertyChanges?: TableRowPropertyChange[];
  /** Tracked changes to the property exceptions (w:tblPrExChange) */
  tablePropertyExceptionChanges?: TablePropertyExceptionChange[];
  /** Tracked structural changes (row insert/delete) */
  structuralChange?: TableRowStructuralChange;
  /** Cells in this row */
  cells: TableCell[];
  /**
   * Row markup `cells` cannot hold, with its position among them.
   *
   * `CT_Row` declares a permission range, a proofing error, a custom-XML
   * revision range and the row-level move and comment ranges beside its
   * cells, and none of them is a cell. This is the sink case rather than the
   * union case the inline levels use: the row models one kind of child, so
   * there is no member to be, and `index` counts the cells that preceded the
   * capture.
   */
  preserved?: TablePreservedMarkup;
  /**
   * Attributes `w:tr` carried that this record has no field for.
   *
   * `CT_Row` declares `w:rsidR`, `w:rsidDel`, `w:rsidTr` and `w:rsidRPr`. The
   * remainder follows the record the same way a paragraph's does: a row the
   * editor creates has none, and a row split off another does not inherit one.
   */
  preservedAttributes?: PreservedAttribute[];
  /**
   * Bookmark markers `w:tr` held beside its cells, with their position.
   *
   * Word writes a bookmark that selects whole rows this way. See
   * {@link PositionedBookmarkMarker} for why these stay typed instead of
   * joining {@link TableRow.preserved}.
   */
  bookmarks?: PositionedBookmarkMarker[];
  /** Native move boundaries beside the row's cells. */
  moveRangeMarkers?: PositionedMoveRangeMarker[];
  /**
   * The row-level content controls (`CT_SdtRow`) this row sits inside,
   * outermost first.
   *
   * `CT_SdtRow` is transparent: what it holds is ordinary rows, and the
   * control adds a tag, an alias, a lock, a data binding and an end mark. So
   * the control is recorded *on* the rows it wrapped rather than as a member
   * between them — a member would need a node of its own in a table whose
   * children are rows, and an index would drift the moment a row moved.
   *
   * **A control may hold several rows, and then each of them carries the same
   * record.** `CT_SdtContentRow` admits `w:tr*`; across 5299 public packages
   * every one of the 23 row-level controls held exactly one row, and the same
   * for all 329 cell-level ones. The serializer rebuilds a multi-row wrapper
   * by grouping consecutive rows that name the same control, so the schema's
   * case survives without a `TableRowGroup` member that the ProseMirror table
   * schema could not carry. The cost is stated where the grouping is: two
   * adjacent rows in two separate but identically spelled controls come back
   * as one.
   *
   * The list is a stack because a control may hold a control: a repeating
   * section whose row is itself bound. Outermost first, as the source wrote
   * them.
   */
  contentControls?: SdtProperties[];
  /** Original mixed order of customXml and SDT wrappers around this row. */
  carrierStack?: TableContentCarrier[];
};

/**
 * Table (w:tbl)
 */
export type Table = WritableRecord & {
  type: "table";
  /** Table formatting */
  formatting?: TableFormatting;
  /** Table-level tracked property changes (w:tblPrChange) */
  propertyChanges?: TablePropertyChange[];
  /** Column widths in twips */
  columnWidths?: number[];
  /** Indices projected to zero in `columnWidths` because the grid omitted `w:w`. */
  omittedColumnWidthIndices?: number[];
  /** Count of an explicitly unmeasured grid that differs from its rows' inferred count. */
  unmeasuredColumnCount?: number;
  /** Table rows */
  rows: TableRow[];
  /**
   * Table markup `rows` cannot hold, with its position among them.
   *
   * `CT_Tbl` declares a permission range, a proofing error, the table-level
   * comment and move ranges and the eight custom-XML revision ranges beside
   * `w:tr`, and none of them is a row. The row sink one level down has the
   * same shape for the same reason: the table models one kind of child, so
   * there is no union member to be, and `index` counts the rows that preceded
   * the capture. `w:tblPr` and `w:tblGrid` precede every row in the content
   * model and are read and written elsewhere, so they are not in the sink and
   * the index counts rows only.
   */
  preserved?: TablePreservedMarkup;
  /**
   * Bookmark markers `w:tbl` held beside its rows, with their position.
   *
   * Word writes a bookmark that selects a whole table this way. See
   * {@link PositionedBookmarkMarker} for why these stay typed instead of
   * joining {@link Table.preserved}.
   */
  bookmarks?: PositionedBookmarkMarker[];
  /** Original mixed order of customXml and SDT wrappers around this table's rows. */
  carrierStack?: TableContentCarrier[];
};

// ============================================================================
// COMMENTS
// ============================================================================

/**
 * A comment (w:comment) from comments.xml
 */
export type Comment = WritableRecord & {
  /** Comment ID (matches commentRangeStart/End) */
  id: number;
  /** Whether the author selected content or placed a point annotation; absent for an unanchored source definition. */
  anchorKind?: "point" | "range";
  /** Author name */
  author: string;
  /** Author initials */
  initials?: string;
  /** Date */
  date?: string;
  /** Comment content (paragraphs) */
  content: Paragraph[];
  /** Formatting of the structural annotation-reference run in the first paragraph */
  annotationReferenceFormatting?: TextFormatting;
  /** Parent comment ID (for replies) */
  parentId?: number;
  /** Whether the comment is resolved/done */
  done?: boolean;
  /**
   * The pending suggestion that proposed this comment. In memory only, never
   * written to a file: a save leaves a proposed comment out, accepting its
   * suggestion clears this, and rejecting it removes the comment.
   */
  suggestionId?: string;
  /**
   * Body markup `content` cannot hold: a table, an equation, a content
   * control, a bookmark or range marker, a tracked-change wrapper. The
   * schema lets a comment body hold everything a document body can, and a
   * reviewer's words disappearing on save is not an acceptable simplification
   * of that.
   */
  preserved?: PreservedMarkup;
};

/**
 * Comment range start marker in paragraph content
 */
export type CommentRangeStart = WritableRecord & {
  type: "commentRangeStart";
} & MarkupRangeMarker;

/**
 * Comment range end marker in paragraph content
 */
export type CommentRangeEnd = WritableRecord & {
  type: "commentRangeEnd";
} & MarkupRangeMarker;

/**
 * Point comment reference (w:commentReference without an explicit range).
 * Word sometimes stores comments this way; we anchor them to nearby text for display.
 */
export type CommentReference = WritableRecord & {
  type: "commentReference";
  id: number;
};

// ============================================================================
// MATH EQUATIONS
// ============================================================================

/**
 * Math equation content (m:oMath or m:oMathPara)
 */
export type MathEquation = WritableRecord & {
  type: "mathEquation";
  /** Whether this is a block (oMathPara) or inline (oMath) equation */
  display: "inline" | "block";
  /** Raw OMML XML for round-trip preservation */
  ommlXml: string;
  /** Plain text representation for accessibility/fallback */
  plainText?: string;
};

// ============================================================================
// TRACKED CHANGES
// ============================================================================

/**
 * Largest value a revision id (`w:id`) may carry: 2^31 - 1.
 *
 * `w:id` on `<w:ins>`/`<w:del>` comes from `CT_Markup`, typed
 * `ST_DecimalNumber` — which ECMA-376 defines as an unbounded integer. The
 * bound below is an implementation limit: conforming consumers read
 * `ST_DecimalNumber` into a signed 32-bit int, and a value past this bound
 * overflows on load and surfaces as an unreadable document. Port of
 * eigenpal/docx-editor#1093.
 */
export const MAX_REVISION_ID = 2_147_483_647;

/** A revision, range or mark id the writer can state. */
export const isRevisionId = (value: unknown): value is number =>
  typeof value === "number" &&
  Number.isSafeInteger(value) &&
  value >= 0 &&
  value <= MAX_REVISION_ID;

/**
 * Coerce any revision id — including one parsed from an untrusted DOCX — into
 * the range serialized `w:id` attributes may occupy.
 *
 * - Malformed (negative, fractional, `NaN`, `Infinity`): collapse to `0`.
 * - Well-formed but out of range: fold modulo the range (not clamp) so a
 *   contiguous run of overflowing ids stays distinguishable.
 */
export function normalizeRevisionId(id: number): number {
  if (!Number.isInteger(id) || id < 0) {
    return 0;
  }
  if (id > MAX_REVISION_ID) {
    return id % (MAX_REVISION_ID + 1);
  }
  return id;
}

/**
 * Tracked change metadata (w:ins, w:del attributes)
 */
export type TrackedChangeInfo = WritableRecord & {
  /** Revision ID */
  id: number;
  /** Author who made the change */
  author: string;
  /** Date of the change */
  date?: string;
  /**
   * Author initials (w:initials). Optional attribution used by the review UI
   * and carried through the round-trip when present on the source document.
   */
  initials?: string;
  /**
   * The UTC companion to `w:date` a recent producer writes alongside it, kept
   * with the prefix the document bound it under: the attribute names a
   * namespace the part declares on its root, and re-emitting it under a
   * prefix of our choosing would name one that is not there.
   */
  utcDate?: WritableRecord & { attribute: string; value: string };
  /**
   * The pending suggestion this revision belongs to. A suggestion is a set of
   * revisions proposed together and accepted or rejected together; a revision
   * without one is an ordinary tracked change. In memory only: no OOXML
   * attribute carries it.
   */
  suggestionId?: string;
};

/**
 * Generic tracked property-change wrapper metadata (w:*PrChange)
 */
export type PropertyChangeInfo = WritableRecord & {
  /** Optional revision session ID */
  rsid?: string;
} & TrackedChangeInfo;

/**
 * Inline content that may sit inside a run-level tracked-change wrapper.
 *
 * The transparent wrappers belong here. A `w:bdo` / `w:dir` states how its
 * content is laid out and a `w:sdt` states what its content is bound to;
 * neither says anything about the revision, so a revision that holds one
 * holds it as content. Modelling it otherwise forces the parser to lift the
 * wrapper out to a sibling, which takes the wrapped text out of the revision
 * with it: the text is then neither inserted nor deleted, and accepting and
 * rejecting the revision both keep it.
 */
export type TrackedRunContent =
  | Run
  | Hyperlink
  | BookmarkStart
  | BookmarkEnd
  | CommentRangeStart
  | CommentRangeEnd
  | CommentReference
  | MoveFromRangeStart
  | MoveFromRangeEnd
  | MoveToRangeStart
  | MoveToRangeEnd
  | SimpleField
  | ComplexField
  | InlineSdt
  | InlineWrapper
  // CT_RunTrackChange permits both m:oMath and m:oMathPara.
  | MathEquation
  | PreservedInline
  | TrackedRunChange;

export const INSERTION_SEAM_POLICIES = {
  MERGE_PLAIN_RUNS: "merge-plain-runs",
} as const;

/**
 * Whether an insertion marked as what its paragraph stands for had resolution
 * joins of its own: without, its zero depths only carry the marker, and it
 * resolves as an insertion with no joins.
 */
export const HELD_PARAGRAPH_JOINS: {
  readonly OWN: "own-joins";
  readonly NONE: "no-joins";
} = {
  OWN: "own-joins",
  NONE: "no-joins",
} as const;

type HeldParagraphJoins =
  (typeof HELD_PARAGRAPH_JOINS)[keyof typeof HELD_PARAGRAPH_JOINS];

/** Whether a handed join came from a change made before or after its holder. */
type HandedJoinOrigin = "older" | "later";

/** Operation-created seams only; source OOXML has no such provenance. */
type TrackedResolutionJoins = WritableRecord & {
  /** Editor text acceptance joins only the inserted payload's plain-run seams. */
  acceptance?: typeof INSERTION_SEAM_POLICIES.MERGE_PLAIN_RUNS;
  /** Exact join depths when the wrapper is retained and unwrapped. */
  before: number;
  after: number;
  /** Exact join depth when the wrapper is removed. */
  remove: number;
  /**
   * Sides opened to an exact seam while the wrapper retains the rest of its
   * provenance. Resolving it joins every compatible inline node there, as a
   * wrapper without resolution joins does.
   */
  openSides?: readonly ("before" | "after")[];
  /**
   * Sides where the wrapper meets no source piece of its cut: accepted new
   * content beside it, or, at the edge of accepted content it stands in,
   * whatever lies beyond that content. Resolving it joins plain runs there
   * and nothing else; a join recorded there takes the kept range markers that
   * name its side inside the content, as deep as it says.
   */
  plainSides?: readonly ("before" | "after")[];
  /**
   * Sides whose join a resolution handed to this change from a seam: whether
   * the change that recorded the seam was made before this one (`older`) or
   * after it (`later`). An older change's join keeps the markers standing at
   * the seam; a later one's leaves them to content made inside the record.
   */
  handedFrom?: WritableRecord & {
    before?: HandedJoinOrigin;
    after?: HandedJoinOrigin;
  };
  /**
   * An acceptance took every record of the container this insertion stands
   * in other than pending insertions. Rejecting the last of them empties the
   * container away, as accepting that content last does.
   */
  emptiedHolder?: true;
  /**
   * The paragraph this insertion stands in ends a block content control or
   * stands before a block it cannot join, and its added mark was rejected
   * while the paragraph held only pending insertions: it stands only for
   * them, as there was nothing to join. Rejecting the last of them removes the paragraph, as rejecting
   * the mark and them at once does. The value says whether the insertion
   * had joins of its own when marked; resolving it reads it without the
   * marker either way.
   */
  holdsParagraph?: HeldParagraphJoins;
  /**
   * This deletion is all its content control holds: it deleted exactly the
   * control's text. Accepting it leaves the control, emptied, as deleting
   * that text directly does.
   */
  holdsControlText?: true;
  /**
   * Edges of the container this change stands in where accepted content
   * meets it that its insertion joined to nothing there. A resolution that
   * empties the container leaves it standing there, emptied, as resolving
   * the change before that acceptance does.
   */
  closedHolder?: readonly ("before" | "after")[];
  /** A split seam survives only while all intervening insertions await rejection. */
  deferredRemove?: readonly (WritableRecord & {
    depth: number;
    blockers: readonly number[];
    /**
     * On a pending deletion or move source that holds a piece of the cut
     * record: the edge of it where that piece meets the seam. Rejecting it
     * joins there; accepting it retires the seam.
     */
    edge?: "start" | "end";
    /**
     * On a blocking insertion: the side on which the waiting seam handed it a
     * join as part of the piece on its other side.
     */
    handedSide?: "before" | "after";
  })[];
  /** Source identities handed to the retained suffix when a deleted prefix goes. */
  retainedAfter?: readonly (WritableRecord & {
    depth: number;
    source: readonly (WritableRecord & {
      space: "revision" | "control";
      id: number;
    })[];
    target: readonly (WritableRecord & {
      space: "revision" | "control";
      id: number;
    })[];
  })[];
  /**
   * Identities of the record `levels` above this wrapper, handed to the
   * piece of it that an edit cut off after this wrapper, when removing this
   * wrapper leaves that record empty. Saved as its own ignorable attribute.
   */
  retainedEnclosing?: readonly (WritableRecord & {
    levels: number;
    source: readonly (WritableRecord & {
      space: "revision" | "control";
      id: number;
    })[];
    target: readonly (WritableRecord & {
      space: "revision" | "control";
      id: number;
    })[];
  })[];
};

/**
 * Insertion wrapper (w:ins) — runs inserted by tracked changes
 */
export type Insertion = WritableRecord & {
  type: "insertion";
  /** In-memory cut provenance; imported OOXML wrappers omit this field. */
  resolutionJoins?: TrackedResolutionJoins;
  /** Tracked change metadata */
  info: TrackedChangeInfo;
  /** Inserted content */
  content: TrackedRunContent[];
};

/**
 * Deletion wrapper (w:del) — runs deleted by tracked changes
 */
export type Deletion = WritableRecord & {
  type: "deletion";
  /** In-memory cut provenance; imported OOXML wrappers omit this field. */
  resolutionJoins?: TrackedResolutionJoins;
  /** Tracked change metadata */
  info: TrackedChangeInfo;
  /** Deleted content */
  content: TrackedRunContent[];
};

/**
 * Move-from wrapper (w:moveFrom) â€” content moved away from this position
 */
export type MoveFrom = WritableRecord & {
  type: "moveFrom";
  /** In-memory cut provenance; imported OOXML wrappers omit this field. */
  resolutionJoins?: TrackedResolutionJoins;
  /** Tracked change metadata */
  info: TrackedChangeInfo;
  /** Moved content */
  content: TrackedRunContent[];
};

/**
 * Move-to wrapper (w:moveTo) â€” content moved into this position
 */
export type MoveTo = WritableRecord & {
  type: "moveTo";
  /** In-memory cut provenance; imported OOXML wrappers omit this field. */
  resolutionJoins?: TrackedResolutionJoins;
  /** Tracked change metadata */
  info: TrackedChangeInfo;
  /** Moved content */
  content: TrackedRunContent[];
};

/**
 * Which Unicode bidirectional control a `w:bdo`/`w:dir` wrapper is.
 *
 * `w:dir` is an embedding: the run of text inside it is laid out in the given
 * direction and the bidirectional algorithm still resolves the characters
 * within it. `w:bdo` is an override: the algorithm is switched off inside and
 * every character is laid out in the given direction, which is what makes a
 * Latin word inside an `rtl` override read backwards. CSS spells the pair
 * `unicode-bidi: embed` and `unicode-bidi: bidi-override`, and HTML gives the
 * second an element of its own, `<bdo>`.
 */
export const BIDI_CONTROLS = {
  embedding: "embedding",
  override: "override",
} as const;

export type BidiControl = (typeof BIDI_CONTROLS)[keyof typeof BIDI_CONTROLS];

/**
 * A transparent inline wrapper, discriminated by what kind of wrapper it is.
 *
 * Transparent means it says something about its content without constraining
 * it: it nests, it may hold anything paragraph content may hold, and dropping
 * it changes what the reader sees or what the markup states rather than what
 * the text is.
 *
 * The discriminant is what keeps the kinds apart structurally: a smart tag
 * cannot carry a bidirectional `control`, and a bidirectional wrapper cannot
 * carry an `element`, because neither branch declares the other's field.
 *
 * `smartTag` and `customXml` declare the same three slots because their
 * content models do, and they are written out rather than shared through a
 * helper so that the published type says what each kind carries without
 * naming a second one. They stay separate kinds because they are separate
 * elements: a smart tag is Word's own recognizer markup and a custom-XML
 * wrapper is a mapping into a caller's schema.
 *
 * - `bidi` is `w:dir` / `w:bdo` — ECMA-376 §17.3.2.8, §17.3.2.3.
 * - `smartTag` is `w:smartTag` — §17.5.1.9.
 * - `customXml` is the run-level `w:customXml` — §17.5.1.6.
 */
export type InlineWrapper = WritableRecord &
  (
    | {
        type: "inlineWrapper";
        kind: "bidi";
        control: BidiControl;
        /** `w:val`; absent in the source means the wrapper states no direction. */
        direction?: "ltr" | "rtl";
        content: ParagraphContent[];
      }
    | {
        type: "inlineWrapper";
        kind: "smartTag";
        /** `w:element`: the local name of the tagged element. */
        element: string;
        /** `w:uri`; absent means the tag names no namespace. */
        uri?: string;
        /**
         * `w:smartTagPr` verbatim: an attribute bag (`w:attr` children) whose
         * meaning belongs to the producer that wrote it, so folio replays the
         * bytes rather than modelling them. See
         * `docs/verbatim-markup-trust-boundary.md` for what that obliges a
         * writer that builds a document from scratch to check.
         */
        propertiesXml?: string;
        content: ParagraphContent[];
      }
    | {
        type: "inlineWrapper";
        kind: "customXml";
        /** `w:element`: the local name of the tagged element. */
        element: string;
        /** `w:uri`; absent means the tag names no namespace. */
        uri?: string;
        /** `w:customXmlPr` verbatim; see the `smartTag` branch. */
        propertiesXml?: string;
        content: ParagraphContent[];
      }
  );

/**
 * Move-from range start marker (w:moveFromRangeStart) — ECMA-376 §17.13.5.22
 * Pairs with moveFromRangeEnd to delimit the source of a move in the document.
 */
export type MoveFromRangeStart = WritableRecord & {
  type: "moveFromRangeStart";
} & MoveBookmarkMarker &
  CopyOriginMarker;

/**
 * Move-from range end marker (w:moveFromRangeEnd)
 */
export type MoveFromRangeEnd = WritableRecord & {
  type: "moveFromRangeEnd";
} & MarkupRangeMarker &
  CopyOriginMarker;

/**
 * Move-to range start marker (w:moveToRangeStart) — ECMA-376 §17.13.5.24
 * Pairs with moveToRangeEnd to delimit the destination of a move.
 */
export type MoveToRangeStart = WritableRecord & {
  type: "moveToRangeStart";
} & MoveBookmarkMarker &
  CopyOriginMarker;

/**
 * Move-to range end marker (w:moveToRangeEnd)
 */
export type MoveToRangeEnd = WritableRecord & {
  type: "moveToRangeEnd";
} & MarkupRangeMarker &
  CopyOriginMarker;

/**
 * Run-level tracked wrappers represented in WordprocessingML.
 */
export type TrackedRunChange = Insertion | Deletion | MoveFrom | MoveTo;

/**
 * Run property change (w:rPrChange)
 */
export type RunPropertyChange = WritableRecord & {
  type: "runPropertyChange";
  /** Cuts created by this action; omitted on imported OOXML records. */
  boundaryJoins?: readonly ("before" | "after")[];
  /** Tracked change metadata */
  info: PropertyChangeInfo;
  /** Run properties before the tracked change */
  previousFormatting?: TextFormatting;
  /** Run properties after the tracked change (editor model convenience) */
  currentFormatting?: TextFormatting;
};

/**
 * Paragraph property change (w:pPrChange)
 */
export type ParagraphPropertyChange = WritableRecord & {
  type: "paragraphPropertyChange";
  /** Tracked change metadata */
  info: PropertyChangeInfo;
  /**
   * The revision this change belongs to: the paragraph-mark deletion of the
   * tracked join that set these properties. Accepting or rejecting that
   * revision resolves this change the same way; this change alone still
   * resolves by its own id. Folio review history (`folio:resolvesWith`);
   * omitted on an ordinary property change.
   */
  resolvesWith?: number;
  /** Paragraph properties before the tracked change */
  previousFormatting?: ParagraphFormatting;
  /** Paragraph properties after the tracked change (editor model convenience) */
  currentFormatting?: ParagraphFormatting;
};

/**
 * Table property change (w:tblPrChange)
 */
export type TablePropertyChange = WritableRecord & {
  type: "tablePropertyChange";
  /** Tracked change metadata */
  info: PropertyChangeInfo;
  /** Table properties before the tracked change */
  previousFormatting?: TableFormatting;
  /** Table properties after the tracked change (editor model convenience) */
  currentFormatting?: TableFormatting;
};

/**
 * Table property exception change (w:tblPrExChange)
 *
 * Its own type rather than a `TablePropertyChange`: it carries the row-legal
 * subset and is written as a different element in a different container. A
 * shared discriminator would let one reach the other's serializer.
 */
export type TablePropertyExceptionChange = WritableRecord & {
  type: "tablePropertyExceptionChange";
  /** Tracked change metadata */
  info: PropertyChangeInfo;
  /** Property exceptions before the tracked change */
  previousFormatting?: TablePropertyExceptionFormatting;
  /** Property exceptions after the tracked change (editor model convenience) */
  currentFormatting?: TablePropertyExceptionFormatting;
};

/**
 * Table row property change (w:trPrChange)
 */
export type TableRowPropertyChange = WritableRecord & {
  type: "tableRowPropertyChange";
  /** Tracked change metadata */
  info: PropertyChangeInfo;
  /** Row properties before the tracked change */
  previousFormatting?: TableRowFormatting;
  /** Row properties after the tracked change (editor model convenience) */
  currentFormatting?: TableRowFormatting;
};

/**
 * Table cell property change (w:tcPrChange)
 */
export type TableCellPropertyChange = WritableRecord & {
  type: "tableCellPropertyChange";
  /** Tracked change metadata */
  info: PropertyChangeInfo;
  /** Cell properties before the tracked change */
  previousFormatting?: TableCellFormatting;
  /** Cell properties after the tracked change (editor model convenience) */
  currentFormatting?: TableCellFormatting;
  /**
   * The cell's own insertion, deletion or merge as the snapshot recorded it.
   *
   * `CT_TcPrInner` is `CT_TcPrBase` plus `EG_CellMarkupElements`, so the
   * `w:tcPr` inside a `w:tcPrChange` may carry `w:cellIns`, `w:cellDel` or
   * `w:cellMerge` — "before this property change, the cell stood inserted".
   * It is not the cell's current revision, which is
   * {@link TableCell.structuralChange}, so it rides the change that recorded it.
   */
  previousStructuralChange?: TableCellStructuralChange;
};

/**
 * Section property change (w:sectPrChange)
 */
export type SectionPropertyChange = WritableRecord & {
  type: "sectionPropertyChange";
  /** Tracked change metadata */
  info: PropertyChangeInfo;
  /** Section properties before the tracked change */
  previousProperties?: SectionProperties;
  /** Complete prior header/footer selection, stored in Folio's ignorable MCE extension. */
  previousReferences?: WritableRecord & {
    headerReferences?: HeaderReference[];
    footerReferences?: FooterReference[];
  };
  /** Section properties after the tracked change (editor model convenience) */
  currentProperties?: SectionProperties;
};

/**
 * Every tracked property revision the model carries: a change element that
 * stores the complete previous property set beside a {@link PropertyChangeInfo},
 * so accepting it drops the record and rejecting it restores the set.
 *
 * Structural revisions ({@link TrackedRunChange}, {@link ParagraphMarkChange},
 * {@link TableStructuralChangeInfo}) are deliberately outside it: they add or
 * remove content rather than restate properties, and they resolve by moving
 * content rather than by restoring a snapshot.
 */
export type PropertyChange =
  | RunPropertyChange
  | ParagraphPropertyChange
  | ParagraphMarkPropertyChange
  | SectionPropertyChange
  | TablePropertyChange
  | TablePropertyExceptionChange
  | TableRowPropertyChange
  | TableCellPropertyChange;

/** One of {@link PROPERTY_REVISION_KINDS}. */
export type PropertyRevisionKind = PropertyChange["type"];

/**
 * Runtime census of {@link PropertyChange}'s discriminators.
 *
 * It is the one place the set is written down. Every consumer that resolves,
 * lists or compares a property revision is total over it
 * (`satisfies Record<PropertyRevisionKind, …>`), so a revision the model gains
 * is a compile error at each of those sites rather than a branch nobody wrote.
 */
export const PROPERTY_REVISION_KINDS: Readonly<{
  readonly runPropertyChange: "runPropertyChange";
  readonly paragraphPropertyChange: "paragraphPropertyChange";
  readonly paragraphMarkPropertyChange: "paragraphMarkPropertyChange";
  readonly sectionPropertyChange: "sectionPropertyChange";
  readonly tablePropertyChange: "tablePropertyChange";
  readonly tablePropertyExceptionChange: "tablePropertyExceptionChange";
  readonly tableRowPropertyChange: "tableRowPropertyChange";
  readonly tableCellPropertyChange: "tableCellPropertyChange";
}> = Object.freeze({
  runPropertyChange: "runPropertyChange",
  paragraphPropertyChange: "paragraphPropertyChange",
  paragraphMarkPropertyChange: "paragraphMarkPropertyChange",
  sectionPropertyChange: "sectionPropertyChange",
  tablePropertyChange: "tablePropertyChange",
  tablePropertyExceptionChange: "tablePropertyExceptionChange",
  tableRowPropertyChange: "tableRowPropertyChange",
  tableCellPropertyChange: "tableCellPropertyChange",
} as const satisfies Record<PropertyRevisionKind, PropertyRevisionKind>);

/** A row's tracked insertion or deletion (`w:trPr/w:ins`, `w:trPr/w:del`). */
export type TableRowStructuralChange = WritableRecord & {
  type: "tableRowInsertion" | "tableRowDeletion";
  /** Tracked change metadata */
  info: TrackedChangeInfo;
};

/** A cell's tracked insertion, deletion or merge (`w:cellIns`, `w:cellDel`, `w:cellMerge`). */
export type TableCellStructuralChange = WritableRecord &
  (
    | {
        type: "tableCellInsertion" | "tableCellDeletion";
        /** Tracked change metadata */
        info: TrackedChangeInfo;
      }
    | {
        type: "tableCellMerge";
        /** Tracked change metadata */
        info: TrackedChangeInfo;
        /** Vertical merge state applied by the revision. */
        verticalMerge?: "continue" | "rest";
        /** Vertical merge state that existed before the revision. */
        verticalMergeOriginal?: "continue" | "rest";
      }
  );

/**
 * Table structural tracked change metadata (row/cell insert/delete/merge)
 */
export type TableStructuralChangeInfo =
  TableRowStructuralChange | TableCellStructuralChange;

// ============================================================================
// STRUCTURED DOCUMENT TAGS (SDT / Content Controls)
// ============================================================================

/**
 * SDT type (content control type)
 */
export type SdtType =
  | "richText"
  | "plainText"
  | "date"
  | "dropdown"
  | "comboBox"
  | "checkbox"
  | "picture"
  | "buildingBlockGallery"
  | "group"
  | "unknown";

/**
 * SDT properties (`w:sdtPr`).
 *
 * The modelled fields are the addressing and interaction surface: a tag, an
 * alias, a lock, the value a user picked. Everything else the schema declares
 * — the control-kind element, `w:dataBinding`, `w:label`, `w:tabIndex`,
 * `w:temporary`, `w:rPr` — and every extension-namespace child a producer
 * writes are in {@link SdtProperties.preserved}, at the ordinal `CT_SdtPr`'s
 * sequence gives them. Together the two are the whole element: the serializer
 * writes both halves and nothing replays the source's bytes whole.
 */
export type SdtProperties = WritableRecord & {
  /** SDT type (a projection of the control-kind element the set holds). */
  sdtType: SdtType;
  /** Numeric id (`w:id/@w:val`). */
  id?: number;
  /** Alias (friendly name, `w:alias`). */
  alias?: string;
  /** Tag (developer identifier, `w:tag`). */
  tag?: string;
  /** Lock setting (`w:lock`). */
  lock?: "sdtLocked" | "contentLocked" | "sdtContentLocked" | "unlocked";
  /**
   * Placeholder building-block name (`w:placeholder/w:docPart@w:val`) — a
   * reference to a glossary docPart, not the literal placeholder text.
   */
  placeholder?: string;
  /** Whether the placeholder is currently shown (`w:showingPlcHdr`). */
  showingPlaceholder?: boolean;
  /** Date display format (`w:date/w:dateFormat@w:val`). */
  dateFormat?: string;
  /**
   * Bound date value (`w:date/@w:fullDate`), ISO 8601. Independent of
   * `dateFormat` (which controls display): the body text may show a
   * formatted version like "2 June 2026" while this stays as
   * `2026-06-02T00:00:00Z` so Word's date binding round-trips losslessly.
   */
  dateValueISO?: string;
  /** Dropdown/combobox list items. */
  listItems?: (WritableRecord & { displayText: string; value: string })[];
  /**
   * Selected dropdown / comboBox value (`w:dropDownList@w:lastValue`).
   * Persisted as the OOXML value, independent of the body display text.
   * Without this, the serializer had to recover the saved value by
   * matching the body's display text against `listItems`, which picked
   * the wrong entry when two items shared a `displayText`.
   */
  dropdownLastValue?: string;
  /** Checkbox checked state (`w14:checkbox/w14:checked`). */
  checked?: boolean;
  /**
   * The `w:sdtPr` children folio does not model, at their schema ordinal.
   *
   * `CT_SdtPr` is an `xsd:sequence`, so the ordinal is the child's position
   * in it rather than a count of modelled siblings: the count is a mirror of
   * whichever properties folio models today and it moves under the capture
   * the moment one more of them is modelled.
   */
  preserved?: PreservedMarkup;
  /** Verbatim `<w:sdtEndPr>…</w:sdtEndPr>` captured at parse time. */
  rawEndPropertiesXml?: string;
  /**
   * `w:sdtEndPr` as a record, beside the bytes above rather than instead of
   * them.
   *
   * The capture is replayed while it exists, and a control folio *rebuilds* —
   * one an edit touched, one a full repack writes — has no bytes to replay,
   * so before this the end mark simply disappeared from the saved control.
   */
  endProperties?: SdtEndProperties;
  /**
   * Verbatim XML for any non-content direct children of `<w:sdt>` that
   * appear BEFORE `<w:sdtContent>` — MS-OE376 §2.5.2.30 documents 16
   * range-marker elements Word emits as direct sdt siblings (bookmark,
   * comment range, custom XML range, tracked-change range). Captured at
   * parse time and replayed on serialize so comment threads or tracked
   * changes that span an SDT boundary round-trip without losing a
   * delimiter.
   */
  rawSdtChildrenBeforeContent?: string;
  /** Verbatim XML for non-content sdt children that appear AFTER `<w:sdtContent>`. */
  rawSdtChildrenAfterContent?: string;
};

/**
 * `w:sdtEndPr`: what the control's end-of-content mark carries.
 *
 * `CT_SdtEndPr` declares `w:rPr` and nothing else, so the record's presence is
 * the element's and its one field is those run properties. `<w:sdtEndPr/>`
 * with no `w:rPr` is what Word writes for most controls and says something an
 * absent element does not, which is why presence is the record rather than a
 * flag on {@link SdtProperties}.
 */
export type SdtEndProperties = WritableRecord & {
  /** `w:sdtEndPr/w:rPr`, absent when the element declared none. */
  runProperties?: TextFormatting;
};

/**
 * Inline SDT (content control within a paragraph).
 *
 * OOXML allows runs, hyperlinks, simple/complex fields, nested SDTs,
 * tracked insertions/deletions/moves, the bidirectional controls, and math at
 * this level. All of them must survive parse → edit → save so docProps-bound
 * fields and reviewed template content do not lose their wrapper on round-trip.
 *
 * Bookmark and tracked-move boundaries belong here for the reason the revision
 * wrapper's do: `CT_SdtContentRun` reaches them through
 * `EG_RunLevelElts > EG_RangeMarkupElements`, and a marker lifted out to a
 * sibling of the control has changed extent or ownership. A bookmark that
 * covered the control's content ends up covering the control and whatever
 * follows it; a tracked move can stop covering the marker that identifies its
 * source or destination. Comment range boundaries are also members of
 * `EG_RangeMarkupElements` and retain their authored position inside the
 * control when the editor resolves nearby content.
 */
export type InlineSdt = WritableRecord & {
  type: "inlineSdt";
  /** SDT properties */
  properties: SdtProperties;
  /** Inline content held inside the control */
  content: (
    | Run
    | Hyperlink
    | BookmarkStart
    | BookmarkEnd
    | CommentRangeStart
    | CommentRangeEnd
    | CommentReference
    | MoveFromRangeStart
    | MoveFromRangeEnd
    | MoveToRangeStart
    | MoveToRangeEnd
    | SimpleField
    | ComplexField
    | InlineSdt
    | InlineWrapper
    | Insertion
    | Deletion
    | MoveFrom
    | MoveTo
    | MathEquation
    | PreservedInline
  )[];
};

/**
 * Block-level SDT (content control wrapping paragraphs/tables).
 *
 * Content is `BlockContent[]` (not just `(Paragraph | Table)[]`) because
 * OOXML allows block SDTs to nest — e.g. a repeating-section control
 * whose row is itself a content control.
 */
export type BlockSdt = WritableRecord & {
  type: "blockSdt";
  /** SDT properties; `properties.preserved` carries what the model does not. */
  properties: SdtProperties;
  /** Block content inside the control. */
  content: BlockContent[];
};

/** Transparent block-level `w:customXml` wrapper. */
export type BlockCustomXml = WritableRecord & {
  type: "blockCustomXml";
  /** Replayable start tag, including attributes and in-scope namespace bindings. */
  openingXml: string;
  /** Replayable end tag matching `openingXml`. */
  closingXml: string;
  /** Parsed block children; `w:customXmlPr` remains a positioned preserved child. */
  content: BlockContent[];
  /**
   * The tracked insertion of the element's own tags, written as a
   * `w:customXmlInsRangeStart` before the element and its
   * `w:customXmlInsRangeEnd` after it (ECMA-376 Part 1, §17.13.5.6–7).
   * Accepting it drops the record; rejecting it takes the tags away and
   * leaves the content, which carries records of its own.
   */
  insertion?: CustomXmlMarkupRevision | undefined;
  /**
   * The tracked deletion of the element's own tags, written as a
   * `w:customXmlDelRangeStart` before the element and its
   * `w:customXmlDelRangeEnd` after it (§17.13.5.4–5). Accepting it takes the
   * tags away and leaves the content; rejecting it drops the record.
   */
  deletion?: CustomXmlMarkupRevision | undefined;
};

/** One tracked change of a custom XML element's tags. */
export type CustomXmlMarkupRevision = WritableRecord & {
  info: TrackedChangeInfo;
};

// ============================================================================
// PARAGRAPH
// ============================================================================

/**
 * Paragraph content types
 */
/**
 * Inline-level markup folio does not model, kept at its source position.
 *
 * The run-level twin is `PreservedXmlContent` and the block-level one is
 * `PreservedBlock`; this is the level between them. A paragraph, a run-level
 * tracked-change wrapper, a bidirectional wrapper and an inline content
 * control all admit `w:permStart`, `w:proofErr`, `w:customXml` and the eight
 * custom-XML revision ranges, none of which is a run and none of which folio
 * models. Inside a tracked-change wrapper the position is the point: markup
 * lifted out of a `w:ins` is markup the reviewer no longer accepts or rejects
 * along with the change, so the capture is a member of the wrapper's own
 * content union rather than a sibling beside it.
 *
 * Opaque, so it holds no fields and no comment anchors; `text` is what the
 * markup puts on the line, which is empty for everything except a transparent
 * wrapper such as `w:customXml`.
 */
export type PreservedInline = WritableRecord & {
  type: "preservedInline";
  /** Replayable markup for one child, as `captureVerbatimXml` wrote it. */
  xml: string;
  /** The visible text the markup contributes, empty when it shows nothing. */
  text: string;
  /**
   * Set on the two captures the reader makes of a `LISTNUM` field it draws in
   * the paragraph's list marker: the field's own runs, and the tab run after
   * it. The marker shows the field's cached result, so the captures show
   * nothing; they stand at the start of the content, where the field and the
   * tab stood, and are written back there as they were read.
   */
  foldedListNumber?: FoldedListNumber;
};

/**
 * What a capture of a folded `LISTNUM` field stands for, as the item it would
 * otherwise be. A capture is hidden only while the paragraph's marker shows
 * it; anywhere else it is replaced by this item, which shows on the line.
 */
export type FoldedListNumber =
  | (WritableRecord & { kind: "field"; field: ComplexField })
  | (WritableRecord & { kind: "tab"; run: Run });

/**
 * Paragraph content types
 */
export type ParagraphContent =
  | Run
  | Hyperlink
  | BookmarkStart
  | BookmarkEnd
  | SimpleField
  | ComplexField
  | InlineSdt
  | CommentRangeStart
  | CommentRangeEnd
  | CommentReference
  | Insertion
  | Deletion
  | MoveFrom
  | MoveTo
  | MoveFromRangeStart
  | MoveFromRangeEnd
  | MoveToRangeStart
  | MoveToRangeEnd
  | InlineWrapper
  | MathEquation
  | PreservedInline;

/**
 * The kinds a paragraph-mark tracked change can be (ECMA-376 §17.13.5).
 *
 * Written as a child of `<w:pPr><w:rPr>` — `<w:ins/>` when the paragraph
 * break itself was inserted in track-changes mode (the user pressed Enter
 * mid-paragraph), `<w:del/>` when the paragraph break is pending deletion
 * (Backspace at paragraph start or Delete at paragraph end). The mark is
 * independent of the inline runs the paragraph carries.
 *
 * A relocated paragraph's break is `<w:moveFrom/>` at the source and
 * `<w:moveTo/>` at the destination. They resolve exactly as `del` and `ins`
 * do — a move is a deletion and an insertion that a reader is told belong
 * together — but they are not those kinds: writing `w:del` on a moved
 * paragraph's mark reports the relocation as a deletion as well.
 */
export const PARAGRAPH_MARK_CHANGE_KINDS: readonly [
  "moveFrom",
  "moveTo",
  "ins",
  "del",
] = Object.freeze(["moveFrom", "moveTo", "ins", "del"] as const);

/** One of {@link PARAGRAPH_MARK_CHANGE_KINDS}. */
export type ParagraphMarkChangeKind =
  (typeof PARAGRAPH_MARK_CHANGE_KINDS)[number];

/** A paragraph-mark tracked change, written under `<w:pPr><w:rPr>`. */
export type ParagraphMarkChange = WritableRecord & {
  kind: ParagraphMarkChangeKind;
  info: TrackedChangeInfo;
  /**
   * Further records that also say the break was added, or also that it was
   * removed (`w:ins` beside `w:moveTo`, `w:del` beside `w:moveFrom`). The
   * break is added or removed once, so they are decided with this one.
   */
  alsoRecorded?: ParagraphMarkRecord[];
  /** Exact source-cut depth for rejection; absent in ordinary imported revisions. */
  resolutionJoin?: number | undefined;
  /**
   * When the split whose cut `resolutionJoin` records was made, on a deleted
   * mark that holds the cut of the inserted break it deletes after that
   * insertion was accepted, or on an added mark holding a copied removal
   * whose cut it records (a suggested paste of a deleted break): that
   * copied split's date, which rejecting the insertion and accepting the
   * removal both join at. Saved as folio's own ignorable review provenance;
   * a reader that does not know it joins at the deletion's date, or at the
   * insertion's.
   */
  splitDate?: string | undefined;
  /**
   * Accepting this deleted mark hands this paragraph's authored properties
   * to the paragraph that receives the join. Saved as Folio's own ignorable
   * review provenance, independent of a property change on the receiver.
   */
  handsOverProperties?: true;
  /**
   * On a deleted mark: tables pending deletion stand between this paragraph
   * and the one its deletion joins it to. The join waits on their deletions:
   * accepted before them, the mark stays pending under the author of one
   * still pending, its own acceptance given (`"awaitingTables"`), and joins
   * once they are accepted; any of them rejected retires it, keeping the
   * break. Saved as folio's own ignorable review provenance.
   */
  joinsPastTables?: true | "awaitingTables";
  /**
   * On a mark deleted or moved away that ends a block content control: its
   * acceptance is given, and it waits, under the author of a record still
   * pending, on the content pending removal that the paragraph after the
   * control holds; accepting those records empties it for the join to take,
   * and rejecting one retires the mark, keeping the break. Saved as folio's
   * own ignorable review provenance.
   */
  awaitsFollower?: true;
  /**
   * On an added mark holding a cut (`resolutionJoin`): the side whose piece
   * of that cut an acceptance emptied away while the break was pending,
   * `"before"` for the record ending this paragraph, `"after"` for the one
   * starting the next. Rejecting the break joins no piece there: the other
   * piece is all the cut keeps, going when empty. Saved as folio's own
   * ignorable review provenance; a reader that does not know it joins the
   * records standing at the break.
   */
  emptiedCutPiece?: "before" | "after" | undefined;
  /**
   * Which paragraph rejecting this inserted mark keeps: `"first"` when the
   * paragraph after it took over the mark this one had, so this one is the
   * paragraph that was there before. Saved as folio's own ignorable review
   * provenance, so rejecting it after a reopen keeps the same paragraph; a
   * reader that does not know it joins as any rejected mark does.
   */
  survivor?: "first" | undefined;
  /**
   * With `survivor: "first"`: the revision id of the tracked mark the
   * paragraph after took over (at the end of a chain of such marks), which
   * that paragraph holds. When the paragraph holding it goes (rejected, joined
   * on or deleted), the mark keeps the paragraph after on rejection, the one
   * that was there before both; when the mark is accepted, the paragraph
   * stays and the id goes. Absent when the taken-over mark was no tracked
   * change. Saved as folio's own ignorable review provenance.
   *
   * Compatibility: a file saved before folio recorded it carries
   * `survivor: "first"` alone, read as that same positional flag. Remove that
   * reading when no supported document can still carry the flag alone.
   */
  takenOverMark?: number | undefined;
  /**
   * A later pending removal of this added mark, written beside its `w:ins`
   * or `w:moveTo`: another author deleted (`w:del`) or moved away
   * (`w:moveFrom`) the break an insertion made, and either can be resolved
   * first. Absent on deleted and moved-from marks.
   */
  deletion?: ParagraphMarkDeletion | undefined;
};

/** An accepted paragraph mark retains its identity until its dependencies settle. */
export const isDeferredParagraphJoin = (mark: ParagraphMarkChange): boolean =>
  mark.joinsPastTables === "awaitingTables" || mark.awaitsFollower === true;

/**
 * The later removal an added paragraph mark holds beside its insertion. It
 * resolves as a deletion of the break does, whichever record says so.
 */
export type ParagraphMarkDeletion = WritableRecord & {
  info: TrackedChangeInfo;
  /**
   * `"moveFrom"` when the break was moved away, written `w:moveFrom`; absent
   * for a deletion, written `w:del`.
   */
  kind?: "moveFrom" | undefined;
  /** Further records of the same removal, as {@link ParagraphMarkChange.alsoRecorded}. */
  alsoRecorded?: ParagraphMarkRecord[];
  /**
   * On the mark of a suggested block: the deletion ended the paragraph
   * `blockId` before the block was put after it, with the cut its mark
   * recorded. Rejecting the suggestion gives it back. Never saved, as a
   * pending suggestion is not; it says nothing once the suggestion is adopted.
   */
  takenFrom?: TakenBreakSource | undefined;
};

/** Where a deleted break stood before a suggested block took it over. */
export type TakenBreakSource = WritableRecord &
  Pick<ParagraphMarkChange, "resolutionJoin" | "splitDate"> & {
    blockId: string;
  };

/** Run properties belonging to the paragraph mark. */
export type ParagraphMarkFormatting = WritableRecord &
  Pick<ParagraphFormatting, "runProperties" | "runInWithNext">;

/** One tracked change of a paragraph mark, as its properties state it. */
export type ParagraphMarkRecord = WritableRecord & {
  kind: ParagraphMarkChangeKind;
  info: TrackedChangeInfo;
};

/** Previous run properties of a paragraph mark (`w:pPr/w:rPr/w:rPrChange`). */
export type ParagraphMarkPropertyChange = WritableRecord & {
  type: "paragraphMarkPropertyChange";
  info: PropertyChangeInfo;
  previousFormatting?: ParagraphMarkFormatting;
  /**
   * The tracked changes the mark had then, in source order. One of the kind
   * the mark still has is that change stated again under another id.
   */
  previousMarkRecords?: ParagraphMarkRecord[];
};

export const REVIEW_CARRIERS = {
  TERMINAL_TABLE: "terminal-table",
} as const;

/** A Folio-private untracked paragraph used to resolve a terminal table deletion. */
export type ReviewCarrier =
  (typeof REVIEW_CARRIERS)[keyof typeof REVIEW_CARRIERS];

/** Paragraph (w:p) */
export type Paragraph = WritableRecord & {
  type: "paragraph";
  /** Unique paragraph ID */
  paraId?: string;
  /** Text ID */
  textId?: string;
  /** Paragraph formatting */
  formatting?: ParagraphFormatting;
  /** Derived from a field instruction crossing this paragraph mark. */
  instructionContinues?: boolean;
  /** Paragraph-level tracked property changes (w:pPrChange) */
  propertyChanges?: ParagraphPropertyChange[];
  /** Tracked run properties of this paragraph's mark (w:pPr/w:rPr/w:rPrChange). */
  markPropertyChange?: ParagraphMarkPropertyChange;
  /** Paragraph-mark insertion / deletion (w:pPr / w:rPr / w:ins | w:del) */
  pPrMark?: ParagraphMarkChange;
  /** Folio-private review-resolution carrier; ignored by standard OOXML consumers. */
  reviewCarrier?: ReviewCarrier;
  /** Paragraph content */
  content: ParagraphContent[];
  /** Computed list rendering (if this is a list item) */
  listRendering?: ListRendering;
  /** Word's cached layout says this paragraph started on a new rendered page. */
  renderedPageBreakBefore?: boolean;
  /**
   * Section properties, if this paragraph ends a section. A section ends
   * outside every table: no operation puts one on a paragraph in a cell.
   */
  sectionProperties?: SectionProperties | undefined;
  /**
   * Attributes `w:p` carried that this record has no field for.
   *
   * Word writes a revision-session id (`w:rsidR` and its family) on nearly
   * every paragraph, and a rebuild that dropped it rewrote the document's
   * revision history. The remainder follows the record: a paragraph the
   * editor creates from scratch has none, and when an edit splits one in two
   * the half that keeps the authored identity keeps the remainder, because a
   * revision id inherited from a neighbour is a claim about history nobody
   * made.
   */
  preservedAttributes?: PreservedAttribute[];
};

// ============================================================================
// HEADERS & FOOTERS
// ============================================================================

/**
 * Header/footer type
 */
export type HeaderFooterType = "default" | "first" | "even";

/**
 * Header or footer reference
 */
export type HeaderReference = WritableRecord & {
  type: HeaderFooterType;
  rId: string;
};

export type FooterReference = WritableRecord & {
  type: HeaderFooterType;
  rId: string;
};

/**
 * Header or footer content
 */
export type HeaderFooter = WritableRecord & {
  type: "header" | "footer";
  /** Header/footer type */
  hdrFtrType: HeaderFooterType;
  /** Content (paragraphs, tables, block-level content controls). */
  content: BlockContent[];
  /**
   * Document watermark detected in this header part. Word emits
   * watermarks as VML or DrawingML behind-content shapes inside header
   * parts; the body paragraph that contains them is empty otherwise.
   * The modeled `Watermark` is exposed alongside `content` so callers
   * can render and edit it without walking raw runs.
   */
  watermark?: Watermark;
  /**
   * Verbatim XML of the paragraph(s) containing the source watermark
   * shape. Captured at parse time so an untouched DOCX serializes the
   * watermark byte-exact even though `runParser` does not surface VML /
   * DrawingML at the run level. Cleared (or rewritten) when callers
   * mutate the modeled watermark via the headless API.
   */
  rawWatermarkXml?: string;
  /**
   * Verbatim XML of the whole part, captured at parse time so an unedited
   * header or footer re-emits byte-identically on save (VML OLE wrappers,
   * smart tags, and other constructs the model cannot fully represent).
   * Replayed only while `verbatimFingerprint` still matches the modeled
   * fields; cleared on first edit.
   */
  verbatimXml?: string;
  /** Fingerprint of the modeled fields when `verbatimXml` was captured. */
  verbatimFingerprint?: string;
  /**
   * Index where the watermark paragraph sat among block-level siblings
   * in the source header. The serializer inserts the watermark (raw or
   * synthesized) at this position so a header that originally placed
   * the watermark after visible text round-trips with the same flow.
   * Undefined when no watermark was parsed or when callers built the
   * watermark programmatically — in that case the serializer emits it
   * at the top of the header (the same position Word's own UI uses).
   */
  watermarkBlockIndex?: number;
};

/**
 * Document watermark (MS Word's behind-content page decoration).
 */
export type Watermark = TextWatermark | PictureWatermark;

export type TextWatermark = WritableRecord & {
  kind: "text";
  /** Visible string. Required. */
  text: string;
  /** Font family. Word's default is Calibri. */
  font?: string;
  /**
   * Hex color (`"C0C0C0"`), `"auto"`, or `undefined` for the producer
   * default. Word emits `#C0C0C0` (light gray) for text watermarks.
   */
  color?: string;
  /**
   * `true` = diagonal (Word default, -45°), `false` = horizontal.
   * Stored as a boolean since the only Word-supported rotations are
   * -45 and 0.
   */
  diagonal?: boolean;
  /**
   * Opacity 0..1. Word's interactive UI exposes a "transparency"
   * percentage; folio stores it as an opacity scalar for renderer
   * convenience. Default ~0.5.
   */
  opacity?: number;
};

export type PictureWatermark = WritableRecord & {
  kind: "picture";
  /** Relationship id of the image part in `word/_rels/header*.xml.rels`. */
  imageRId: string;
  /**
   * Stable identity of the image the `imageRId` resolved to in the header it
   * was parsed from — an absolute package path for embedded media (e.g.
   * `word/media/image1.png`) or the URL for a linked image (see
   * {@link imageTargetExternal}). Relationship ids are scoped per header part
   * and commonly repeat, so propagating a watermark across headers rebinds
   * against this anchored target rather than the (ambiguous) source rId; each
   * target header's relationship is written relative to its own part location.
   */
  imageTarget?: string;
  /**
   * When true, {@link imageTarget} is an external (linked) URL written back
   * with `TargetMode="External"`, not an embedded package path.
   */
  imageTargetExternal?: boolean;
  /** Optional scale factor (1.0 = native, 0.5 = half-size). */
  scale?: number;
  /**
   * Display width in points from the VML shape, captured at parse so the
   * source aspect ratio survives a save that re-synthesizes the watermark
   * (Word stretches the image to the shape box, so a non-2:1 box distorts a
   * non-2:1 image). Absent for synthesized watermarks, which fall back to
   * Word's default box scaled by `scale`.
   */
  widthPt?: number;
  /** Display height in points from the VML shape. See {@link widthPt}. */
  heightPt?: number;
  /**
   * Whether Word's "washout" effect was applied (low contrast).
   * Default true — Word emits washout=true on every picture
   * watermark inserted via Insert → Watermark.
   */
  washout?: boolean;
};

// ============================================================================
// FOOTNOTES & ENDNOTES
// ============================================================================

/**
 * Footnote position
 */
export type FootnotePosition =
  "pageBottom" | "beneathText" | "sectEnd" | "docEnd";

/**
 * Endnote position
 */
export type EndnotePosition = "sectEnd" | "docEnd";

/**
 * Number restart type
 */
export type NoteNumberRestart = "continuous" | "eachSect" | "eachPage";

/**
 * Footnote properties
 */
export type FootnoteProperties = WritableRecord & {
  position?: FootnotePosition;
  numFmt?: NumberFormat;
  /** `w:numFmt/@w:format`, as authored. */
  numFmtFormat?: string;
  numStart?: number;
  numRestart?: NoteNumberRestart;
};

/**
 * Endnote properties
 */
export type EndnoteProperties = WritableRecord & {
  position?: EndnotePosition;
  numFmt?: NumberFormat;
  /** `w:numFmt/@w:format`, as authored. */
  numFmtFormat?: string;
  numStart?: number;
  numRestart?: NoteNumberRestart;
};

/**
 * Footnote (w:footnote)
 */
export type Footnote = WritableRecord & {
  type: "footnote";
  /** Footnote ID */
  id: number;
  /** Special footnote type */
  noteType?:
    "normal" | "separator" | "continuationSeparator" | "continuationNotice";
  /**
   * Content. Note bodies may carry block-level `<w:sdt>` content
   * controls (citation slots, bound metadata fields) — preserved as
   * `BlockSdt` so the rest of folio's SDT round-trip + mutate APIs
   * work in notes the same as they do in the main body. Mirrors the
   * shape upstream eigenpal/docx-editor#678 fixed for the same case.
   */
  content: BlockContent[];
};

/**
 * Endnote (w:endnote)
 */
export type Endnote = WritableRecord & {
  type: "endnote";
  /** Endnote ID */
  id: number;
  /** Special endnote type */
  noteType?:
    "normal" | "separator" | "continuationSeparator" | "continuationNotice";
  /**
   * Content. Like `Footnote.content`, may carry block-level `<w:sdt>`
   * preserved as `BlockSdt` so SDT round-trip works inside endnotes.
   */
  content: BlockContent[];
};

// ============================================================================
// SECTION PROPERTIES
// ============================================================================

/**
 * Page orientation
 */
export type PageOrientation = "portrait" | "landscape";

/**
 * Section start type
 */
export type SectionStart =
  "continuous" | "nextPage" | "oddPage" | "evenPage" | "nextColumn";

/**
 * Vertical alignment
 */
export type VerticalAlign = "top" | "center" | "both" | "bottom";

/**
 * Line number restart type
 */
export type LineNumberRestart = "continuous" | "newPage" | "newSection";

/**
 * Column definition
 */
export type Column = WritableRecord & {
  /** Column width in twips */
  width?: number;
  /** Space after column in twips */
  space?: number;
};

/**
 * Section properties (w:sectPr)
 */
export type SectionProperties = WritableRecord & {
  // Page size
  /** Page width in twips */
  pageWidth?: number;
  /** Page height in twips */
  pageHeight?: number;
  /** Page orientation */
  orientation?: PageOrientation;

  // Margins
  /** Top margin in twips */
  marginTop?: number;
  /** Bottom margin in twips */
  marginBottom?: number;
  /** Left margin in twips */
  marginLeft?: number;
  /** Right margin in twips */
  marginRight?: number;
  /** Header distance from top in twips */
  headerDistance?: number;
  /** Footer distance from bottom in twips */
  footerDistance?: number;
  /** Gutter margin in twips */
  gutter?: number;

  // Columns
  /** Number of columns */
  columnCount?: number;
  /** Space between columns in twips */
  columnSpace?: number;
  /** Equal width columns */
  equalWidth?: boolean;
  /** Separator line between columns */
  separator?: boolean;
  /** Individual column definitions */
  columns?: Column[];

  // Section behavior
  /** Section start type */
  sectionStart?: SectionStart;
  /** Vertical alignment of text */
  verticalAlign?: VerticalAlign;
  /** Section text direction (`w:sectPr/w:textDirection`) */
  textDirection?: TextDirection;
  /** Right-to-left section */
  bidi?: boolean;

  // Headers and footers
  /** Header references */
  headerReferences?: HeaderReference[];
  /** Footer references */
  footerReferences?: FooterReference[];
  /** Different first page header/footer */
  titlePg?: boolean;
  /** Different odd/even page headers/footers */
  evenAndOddHeaders?: boolean;

  // Line numbers
  /** Line numbering settings */
  lineNumbers?: WritableRecord & {
    start?: number;
    countBy?: number;
    distance?: number;
    restart?: LineNumberRestart;
  };

  // Page numbers
  /** Page numbering settings */
  pageNumbering?: WritableRecord & {
    format?: NumberFormat;
    start?: number;
    chapterStyle?: number;
    chapterSeparator?: string;
  };

  // Page borders
  /** Page borders */
  pageBorders?: WritableRecord & {
    top?: BorderSpec;
    bottom?: BorderSpec;
    left?: BorderSpec;
    right?: BorderSpec;
    /** Display setting */
    display?: "allPages" | "firstPage" | "notFirstPage";
    /** Offset from */
    offsetFrom?: "page" | "text";
    /** Z-order */
    zOrder?: "front" | "back";
  };

  // Background
  /** Page background */
  background?: WritableRecord & {
    color?: ColorValue;
    themeColor?: ThemeColorValue;
    themeTint?: string;
    themeShade?: string;
  };

  // Footnote/Endnote properties
  /** Footnote properties for this section */
  footnotePr?: FootnoteProperties;
  /** Number of footnote columns in this section (`w15:footnoteColumns`) */
  footnoteColumns?: number;
  /** Endnote properties for this section */
  endnotePr?: EndnoteProperties;

  // Document grid
  /** Document grid */
  docGrid?: WritableRecord & {
    type?: "default" | "lines" | "linesAndChars" | "snapToChars";
    linePitch?: number;
    charSpace?: number;
  };

  // Paper source
  /** First page paper source */
  paperSrcFirst?: number;
  /** Other pages paper source */
  paperSrcOther?: number;

  // Section-level flags and relationships
  /** Protected forms in this section */
  formProtection?: boolean;
  /** Suppress endnotes in this section */
  noEndnote?: boolean;
  /** Use right-to-left gutter in this section */
  rtlGutter?: boolean;
  /** Relationship id for printer settings */
  printerSettingsRelationshipId?: string;

  /** Section-level tracked property changes (w:sectPrChange) */
  propertyChanges?: SectionPropertyChange[];
  /** The `w:sectPr` children no reader took a typed value from. */
  preserved?: PreservedMarkup;
  /**
   * Attributes `w:sectPr` carried that this record has no field for.
   *
   * `AG_SectPrAttributes` declares `w:rsidR`, `w:rsidDel`, `w:rsidRPr` and
   * `w:rsidSect`, on the body's section properties and on a paragraph's alike.
   * The record travels through the editor whole, so the remainder does too.
   */
  preservedAttributes?: PreservedAttribute[];
};

// ============================================================================
// SECTION & DOCUMENT BODY
// ============================================================================

/**
 * A block-level child folio does not model, kept where it stood.
 *
 * `w:body`, `w:tc`, `w:hdr`, `w:ftr`, an SDT's content and a footnote all
 * admit more than paragraphs, tables and content controls: `w:permStart` is
 * the whole of a document-protection range, `w:altChunk` is an entire imported
 * document, `m:oMathPara` is a display equation, and a comment or move range
 * may open between two blocks. Position is their meaning, so the capture is a
 * block in its own right rather than a field riding on a neighbour: it sits
 * between the same two siblings in the model, in the editor and in the saved
 * part, and nothing has to keep an index honest as the blocks around it move.
 *
 * Being opaque, it holds no text, no fields and no comment anchors; a walker
 * looking for any of those may skip it, and every walker that rebuilds block
 * content must write it back.
 */
export type PreservedBlock = WritableRecord & {
  type: "preservedBlock";
  /** Replayable markup for one child, as `captureVerbatimXml` wrote it. */
  xml: string;
  /** Plain text safely extracted from a related w:altChunk part, when available. */
  readerText?: string;
};

/**
 * Block-level content types
 *
 * `BookmarkStart` and `BookmarkEnd` are members here as well as in
 * {@link ParagraphContent}, because `CT_Body`, `CT_Tc` and
 * `CT_SdtContentBlock` each declare them beside their blocks and Word writes
 * them there: `_GoBack` on the body, a form field's range on the cell, a
 * table-of-contents range around the blocks it covers. The marker is the same
 * element at either level, so it is the same model type, read and written by
 * the same parser and serializer.
 *
 * It is a member rather than a capture for a reason the two levels share.
 * A bookmark is a pair, and folio's pairing passes — `collectPairedBookmarkIds`
 * on the way in, the boundary integrity plugin on the way back — can only see a
 * marker the model holds. Keeping the block-level half as opaque bytes leaves
 * the paragraph-level half unpaired, and an unpaired boundary is deleted: the
 * bookmark would not merely move, it would go.
 */
export type BlockContent =
  | Paragraph
  | Table
  | BlockSdt
  | BlockCustomXml
  | PreservedBlock
  | BookmarkStart
  | BookmarkEnd
  | CommentRangeStart
  | CommentRangeEnd
  | MoveFromRangeStart
  | MoveFromRangeEnd
  | MoveToRangeStart
  | MoveToRangeEnd;

/** A block that can occur inside a table cell. */
export type TableCellBlock = BlockContent;

/**
 * Section (implicit or explicit based on sectPr)
 */
export type Section = WritableRecord & {
  /** Section properties */
  properties: SectionProperties;
  /** Content in this section */
  content: BlockContent[];
  /** Headers for this section */
  headers?: Map<HeaderFooterType, HeaderFooter> | undefined;
  /** Footers for this section */
  footers?: Map<HeaderFooterType, HeaderFooter> | undefined;
};

/**
 * Drawing payload under the document-level `w:background`.
 *
 * Folio does not interpret this drawing. Keeping it as authored markup avoids
 * inventing an editable projection for legacy VML/DrawingML page art while the
 * surrounding background attributes remain typed.
 */
export type DocumentBackgroundDrawing = WritableRecord & {
  /** Replayable `w:drawing` markup, as the source wrote it. */
  rawXml: string;
};

/** Page background declared directly under `w:document`. */
export type DocumentBackground = WritableRecord & {
  /** Direct colour or the `auto` sentinel. */
  color?: ColorValue;
  /** Theme colour token, including the explicit `none` cancellation. */
  themeColor?: ThemeColorValue;
  /** Theme tint modifier, kept in its authored hexadecimal spelling. */
  themeTint?: string;
  /** Theme shade modifier, kept in its authored hexadecimal spelling. */
  themeShade?: string;
  /** Optional drawing payload carried opaquely through an editor save. */
  drawing?: DocumentBackgroundDrawing;
};

/**
 * Document body (w:body)
 */
export type DocumentBody = WritableRecord & {
  /** Optional `w:document/w:background`, serialized before the body. */
  background?: DocumentBackground;
  /** All content (paragraphs, tables) */
  content: BlockContent[];
  /** Sections (derived from sectPr in paragraphs and final sectPr) */
  sections?: Section[] | undefined;
  /** Final section properties (from body's sectPr) */
  finalSectionProperties?: SectionProperties | undefined;
  /** Comments from comments.xml */
  comments?: Comment[];
  /**
   * What the comments part's list holds between its comments that is no
   * comment, at the count of comments before it, for the list's writer to put
   * back in place.
   */
  commentsPreserved?: PreservedMarkup;
};
