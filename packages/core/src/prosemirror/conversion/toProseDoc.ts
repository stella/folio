import { panic } from "better-result";
/**
 * Document to ProseMirror Conversion
 *
 * Converts our Document type (from DOCX parsing) to a ProseMirror document.
 * Preserves all formatting attributes for round-trip fidelity.
 *
 * Style Resolution:
 * When styles are provided, paragraph properties are resolved from the style chain:
 * - Document defaults (docDefaults)
 * - Normal style (if no explicit styleId)
 * - Style chain (basedOn inheritance)
 * - Inline properties (highest priority)
 */
import { Fragment, type Mark, type Node as PMNode } from "prosemirror-model";

import {
  DRAWING_RAW_XML_MODES,
  gridSpanInColumns,
  PARSE_WARNING_CODES,
  type PreservedMarkup,
  tableWithPhysicalColumns,
} from "@stll/docx-core/model";
import { preservedCommentRangeMarkersAt } from "@stll/docx-core/ops";

import { rangedCommentIds } from "../../docx/commentAnchorIndex";
import { capturesDeclaredChild } from "../../docx/containerChildren";
import { copyLiftedTextBoxes } from "../../docx/drawingGroupChildren";
import { withFieldWrapperCaptures } from "../../docx/fieldWrapperCaptures";
import { canReplayEditableImageRawXml } from "../../docx/imageRawXml";
import {
  isInlineSdtContent,
  isTrackedChangeWrapperChild,
  withLinkedPiecesInWrappers,
} from "../../docx/inlineWrapperContent";
import {
  type ListRenderingDefinition,
  listRenderingDefinitionsMatch,
  resolveListRenderingDefinition,
} from "../../docx/listRendering";
import {
  getCachedNumberingMap,
  type NumberingMap,
} from "../../docx/numberingParser";
import {
  createProseParagraphWithPropertySource,
  getDocumentParagraphPropertySourceContract,
  paragraphFormattingWithAuthoredIndentation,
  PROSE_PARAGRAPH_SOURCE_CONTRACT_ATTR,
  proseParagraphAttrsWithoutPropertySource,
  recreateProseNodeWithParagraphPropertySource,
  sealParagraphFacts,
  transportTableCellsWithParagraphPropertySources,
} from "../../docx/paragraphPropertySource";
import {
  visitInlineContentSlots,
  visitInlineContentSlotsInContent,
} from "../../docx/paragraphTraversal";
import type { ParseContext } from "../../docx/parseContext";
import { isBaselineVertAlign } from "../../docx/runParser";
import { replayableShapeAlternateContent } from "../../docx/shapeAlternateContent";
import { type ResolvedTableLook, resolveTableLook } from "../../docx/tableLook";
import {
  calculateRowSpans,
  type RowSpanInfo,
} from "../../docx/verticalMergeProjection";
import { copiedWrapPolygon } from "../../docx/wrapPolygon";
import {
  buildPageBreakRunSourceDescendantIndex,
  type PageBreakRunSourceDescendantIndex,
} from "../../internal/pageBreakRunSourceDescendantIndex";
import { createStyleEngine } from "../../style-engine";
import type {
  StyleEngine,
  TableCellParagraphSpacingOverlay,
} from "../../style-engine";
import type {
  BlockContent,
  BlockCustomXml,
  BlockSdt,
  BookmarkEnd,
  BookmarkStart,
  CommentRangeEnd,
  CommentRangeStart,
  ComplexField,
  Deletion,
  Document,
  DrawingAnchor,
  DrawingColorValue,
  DrawingContent,
  EffectExtentSlots,
  Hyperlink,
  Image,
  InlineSdt,
  InlineWrapper,
  Insertion,
  LiftedGroupTextBoxes,
  MathEquation,
  MoveFrom,
  MoveTo,
  NumberingDefinitions,
  Paragraph,
  ParagraphContent,
  ParagraphFormatting,
  PositionedBookmarkMarker,
  PreservedAttribute,
  PreservedBlock,
  PreservedInline,
  RecordField,
  Run,
  RunContent,
  RunPropertyChange,
  Shape,
  ShapeContent,
  ShapeFill,
  ShapeTextBody,
  SimpleField,
  StyleDefinitions,
  Table,
  TableBorders,
  TableCell,
  TableCellBorders,
  TableCellFormatting,
  TableRow,
  TableRowFormatting,
  TextBox,
  TextFormatting,
  Theme,
  WrapDistanceSlots,
} from "../../types/document";
import { outlineAttrForDash } from "../../types/documentEnumValues";
import type { DeepReadonly, OwnRecord } from "../../types/documentModel";
import { cssBorderStyleForDash } from "../../utils/borderCss";
import { normalizeHorizontalScalePercent } from "../../utils/horizontalScale";
import { mergeParagraphFormatting } from "../../utils/paragraphFormattingMerge";
import { tableOfContentsStyleLevel } from "../../utils/tableOfContentsStyle";
import { mergeTableRowFormatting } from "../../utils/tableRowFormattingMerge";
import { mergeTextFormatting } from "../../utils/textFormattingMerge";
import { emuToPixels, emuToStrokePixels } from "../../utils/units";
import { withAlternateContent } from "../alternateContentAttrs";
import {
  expectInlineWrapperMarkAttrs,
  expectTrackedChangeMarkAttrs,
} from "../attrs";
import { authoredTransformAttrs } from "../authoredTransformAttrs";
import { setAutospacingBaseValue } from "../autospacingBase";
import { bookmarkBoundaryAttrsFromMarker } from "../bookmarkBoundaryAttrs";
import {
  type TrackedCommentBoundary,
  trackedCommentBoundaryOwner,
} from "../commentBoundaryOwnership";
import { withEnclosingRevision } from "../contentControlRevisions";
import { emptyFieldRunPropertyChanges } from "../emptyFieldResultRuns";
import { planEmptyRanges } from "../emptyRangeAnchor";
import {
  type AuthoredRunFormattingCarrier,
  type MarkFactory,
  textFormattingToMarks,
} from "../extensions/marks/markUtils";
import { BLOCK_COMMENT_RANGE_BOUNDARY_NODE_NAME } from "../extensions/nodes/BlockCommentRangeBoundaryExtension";
import { BLOCK_MOVE_RANGE_BOUNDARY_NODE_NAME } from "../extensions/nodes/BlockMoveRangeBoundaryExtension";
import { COMMENT_RANGE_BOUNDARY_NODE_NAME } from "../extensions/nodes/CommentRangeBoundaryExtension";
import { MOVE_RANGE_BOUNDARY_NODE_NAME } from "../extensions/nodes/MoveRangeBoundaryExtension";
import { RANGE_ANCHOR_NODE_NAME } from "../extensions/nodes/RangeAnchorExtension";
import { INLINE_CONTENT_CONTROL_NODE_NAME } from "../extensions/nodes/SdtExtension";
import {
  fieldCommentCoverage,
  fieldRequiresStructuredContent,
} from "../fieldRepresentation";
import { getInlineDisplayText } from "../inlineDisplayText";
import { inlineWrapperLayer } from "../inlineWrapperStack";
import { CLEARED_LIST_RENDERING_ATTRS } from "../listMarker";
import { listRenderingFor } from "../listRendering";
import { listRenderingAttrPatch } from "../listRenderingAttrs";
import type { MoveRangeMarker } from "../moveRangeBoundaryAttrs";
import {
  hasNumberedRefField,
  stampNumberedRefFieldBaselines,
} from "../numberedRefFields";
import {
  effectiveParagraphNumbering,
  paragraphNumberingAttr,
  paragraphNumberingSourcesFromBoundary,
} from "../numberingAttr";
import { pageBreakRunParagraphProjectionDispositionForFeatures } from "../pageBreakRunProjection";
import { directionFromBidi } from "../paragraphDirection";
import { paragraphIndentationFromFormatting } from "../paragraphIndentation";
import { lineSpacingProvenanceFromSpacing } from "../paragraphSpacing";
import { isRunContentProjectionNode } from "../runContentProjection";
import {
  hasRunIdentityPayload,
  RUN_IDENTITY_MARK_NAME,
  runIdentityAttrs,
} from "../runIdentity";
import {
  CarrierContinuationCache,
  continueSourceCarrierIdentitiesAcrossInsertedParagraphMarks,
  continueSourceCarrierIdentitiesAcrossRevisions,
  continueSourceCarrierIdentitiesKeeping,
} from "../runIdentityAcrossRevisions";
import {
  hasDirectRunFormatting,
  resolveParagraphInheritedRunFormatting,
  stripParagraphMarkOnlyFormatting,
} from "../runStyleFormatting";
import { schema } from "../schema";
import type {
  HyperlinkAttrs,
  InlineWrapperLayer,
  TrackedRevisionAncestor,
} from "../schema/marks";
import { PRESERVED_XML_LEVELS } from "../schema/nodes";
import type {
  ImagePositionAttrs,
  ParagraphAttrs,
  TableAttrs,
  TableCellAttrs,
  TableRowAttrs,
  TextBoxAttrs,
} from "../schema/nodes";
import {
  paragraphStyleCascadeAttrs,
  resolveRunFormattingWithoutDefaults,
} from "../styles/paragraphStyleCascade";
import { listIndentationProvenancePatch } from "../styles/resolvedStyleAttrs";
import { cascadeStyleTextFormatting } from "../styles/styleToggleCascade";
import {
  cellParagraphOverlay,
  extractTableParagraphOverlay,
  type TableParagraphOverlay,
} from "../styles/tableParagraphProperties";
import {
  tableCellStyleRegions,
  tableRowStyleRegions,
  tableStyleHeaderRows,
} from "../styles/tableStyleRegions";
import {
  canCarryTrackedRunMark,
  trackedRunInlineAtomDisposition,
} from "../trackedRunInlineAtoms";
import {
  assertValidProseMirrorDocument,
  assertValidProseMirrorDocumentKeeping,
  type ValidatedStory,
} from "../validation";
import {
  cellMarginsToAttrs,
  resolveEffectiveTableCellFormatting,
  rowExceptionCellMargins,
  type TableCellMarginsAttrs,
  type TableCellPosition,
} from "./effectiveTableCellFormatting";
import {
  HYPHEN_ELEMENT_MARK_NAME,
  HYPHEN_TEXT_CARRIERS,
} from "./hyphenTextCarriers";
import { createMarkInterner } from "./markInterner";
import { markupViewSources } from "./markupViewSource";
import { hasSinkChildren } from "./preservedSinkCarriers";
import { sdtAttrsFromProperties } from "./sdtAttrs";
import { setResolvedVMergeRowBorders } from "./vMergeRowBorders";

const DETACHED_WATERMARK_HOST = Symbol.for("stll.detachedWatermarkHost");

/**
 * Options for document conversion
 */
export type ToProseDocOptions = {
  /** Table paragraph precedence for a story converted outside its document. */
  overrideTableStyleFontSizeAndJustification?: boolean;
  /** Style definitions for resolving paragraph styles */
  styles?: DeepReadonly<StyleDefinitions>;
  /** Package definitions used to recompute secondary-story list rendering. */
  numbering?: NumberingDefinitions;
  /** Theme used when converting themed table/cell values in nested content. */
  theme?: DeepReadonly<Theme> | null;
  /**
   * Where a projection approximation is reported, on the channel the parsers
   * already use. Absent means nobody is listening, not that nothing happened.
   */
  warn?: ParseContext["warn"];
  /**
   * Blocks converted by earlier projections of the same story, reused where
   * nothing a block's conversion read has changed. See
   * {@link createProjectionBlockCache}.
   */
  blockCache?: ProjectionBlockCache;
  /** A canonical projection displays the cells that are still pending deletion. */
  tableReviewGeometry?: "physical";
  /**
   * The salt of minted text-box anchor ids. Each conversion draws its own;
   * a block cache keeps one for every projection it serves, and a caller
   * comparing a cached projection with a fresh one gives the fresh one the
   * cache's salt.
   */
  textBoxGroupSalt?: string;
};

/** What a canonical projection asks for besides. */
export type ProjectionOptions = ToProseDocOptions & {
  /**
   * Whether to validate the resulting ProseMirror document. Defaults to `true`.
   * Intermediate unpublished drafts inside a batch pass `false`; the final
   * committed projection always validates.
   */
  validate?: boolean;
};

/** Records that a page break is projected less than exactly. */
type PageBreakProjectionWarn = (detail: string) => void;

const noPageBreakProjectionWarning: PageBreakProjectionWarn = () => {};

const pageBreakProjectionWarn = (
  warn: ParseContext["warn"] | undefined,
): PageBreakProjectionWarn =>
  warn === undefined
    ? noPageBreakProjectionWarning
    : (detail) => {
        warn({
          code: PARSE_WARNING_CODES.pageBreakProjectionApproximated,
          detail,
        });
      };

type ResolvedRunFormatting = {
  formatting: DeepReadonly<TextFormatting> | undefined;
  implicitCharacterStyleApplied?: true;
  toggleCascade: ReturnType<typeof cascadeStyleTextFormatting>;
};

type RunFormattingResolver = (
  formatting: DeepReadonly<TextFormatting> | undefined,
  fieldType?: string,
) => ResolvedRunFormatting;

type TrackedRunFormattingResolvers = {
  current: RunFormattingResolver;
  historical: RunFormattingResolver;
};

/**
 * Build a `nextTextBoxGroupId()` generator salted with a random per-load
 * nonce, so minted text-box anchor ids (`<salt>:<group>:<index>`) are unique
 * across separate conversions instead of purely sequential ("0:0", "0:1",
 * ...) starting fresh every load. `TextBoxAnchorExtension` parses
 * `data-docx-textbox-anchor` straight off pasted DOM and `fromProseDoc`
 * registers anchors first-seen-wins — without the salt, a pasted external
 * span carrying a guessed/copied id could collide with and hijack a real
 * text box anchored in a completely different document.
 */
const newTextBoxGroupSalt = (): string =>
  Math.random().toString(36).slice(2, 10);

/** Text-box group ids under one salt, counted from `counter`. */
const textBoxGroupIdsFrom =
  (salt: string, counter: { value: number }): (() => string) =>
  () =>
    `${salt}:${counter.value++}`;

const createTextBoxGroupIdFactory = (
  salt: string = newTextBoxGroupSalt(),
): (() => string) => textBoxGroupIdsFrom(salt, { value: 0 });

type HyperlinkInstanceIndexAllocator = () => number;
type RunIdentityIdAllocator = () => number;

/** What converting one paragraph's runs shares across them. */
type RunConversionScope = {
  nextRunIdentityId: RunIdentityIdAllocator;
  nextHyphenElementId: () => number;
  nextNoteReferenceOccurrenceId: () => string;
  /** The conversion's mark interner. */
  createMark: MarkFactory;
};

/**
 * The identity mark for one authored `w:r`, or `null` when it carries nothing
 * worth a mark.
 *
 * The only place the mark is minted. Both run-converting paths call it — the
 * paragraph's and the hyperlink's — so the next payload field is added once
 * rather than to whichever site the author happened to open.
 *
 * Minted when the run holds a page break or multiple content items including
 * an inline atom (the leaves have to be rejoined into one `w:r` on save), an
 * attribute remainder, a `w:rPr` sink, or an authored empty `w:rPr`.
 */
const runIdentityMark = (
  run: Run,
  nextRunIdentityId: RunIdentityIdAllocator,
): Mark | null => {
  const payload = {
    preservedAttributes: run.preservedAttributes,
    preserved: run.formatting?.preserved,
    // The parser distinguishes authored empty properties from a revision-only
    // carrier; pending review does not erase the authored current presence.
    emptyFormatting:
      run.formatting !== undefined && Object.keys(run.formatting).length === 0
        ? true
        : undefined,
  };
  if (
    !runHasPageBreakContent(run) &&
    !runHasMixedContent(run) &&
    !hasRunIdentityPayload(payload)
  ) {
    return null;
  }
  return schema.mark(
    RUN_IDENTITY_MARK_NAME,
    runIdentityAttrs(nextRunIdentityId(), payload),
  );
};

/** Keep imported hyperlink identity unique across every nested conversion scope. */
const createHyperlinkInstanceIndexAllocator =
  (): HyperlinkInstanceIndexAllocator => {
    let index = 0;
    return () => index++;
  };

/** Imported occurrences belong to the projection walk, not to the referenced note. */
const createNoteReferenceOccurrenceAllocator = () => {
  let index = 0;
  return () => `source-note:${index++}`;
};

/**
 * One end of a bookmark. A `structural` one stands between blocks, rows or
 * cells and always has a place of its own in the projection; an `inline` one
 * stands in a paragraph.
 */
export type BookmarkBoundary = {
  id: number;
  type: "start" | "end";
  placement: "inline" | "structural";
};

type BookmarkBoundaryCount = {
  starts: number;
  ends: number;
  structural: number;
  firstStart?: number;
  firstEnd?: number;
};

/**
 * Every bookmark boundary of a story's blocks, in the document order the
 * conversion meets them, across every editable inline wrapper. Each endpoint
 * is converted at its own structural position, so a range may start outside
 * a hyperlink and end inside it (or the inverse).
 */
export const visitBookmarkBoundaries = (
  blocks: readonly BlockContent[],
  countBoundary: (boundary: BookmarkBoundary) => void,
): void => {
  const countMarkersWhere = (
    markers: readonly PositionedBookmarkMarker[] | undefined,
    stands: (index: number) => boolean,
  ): void => {
    for (const { index, marker } of markers ?? []) {
      if (stands(index)) {
        countBoundary({
          id: marker.id,
          type: marker.type === "bookmarkStart" ? "start" : "end",
          placement: "structural",
        });
      }
    }
  };
  const countMarkersAt = (
    markers: readonly PositionedBookmarkMarker[] | undefined,
    at: number,
  ): void => countMarkersWhere(markers, (index) => index === at);
  const countMarkersFrom = (
    markers: readonly PositionedBookmarkMarker[] | undefined,
    from: number,
  ): void => countMarkersWhere(markers, (index) => index >= from);

  const visitRun = (run: Run): void => {
    for (const content of run.content) {
      if (content.type === "shape" && content.shape.textBody) {
        visitBlocks(content.shape.textBody.content);
      }
    }
  };

  const visitHyperlink = (hyperlink: Hyperlink): void => {
    for (const child of hyperlink.children) {
      switch (child.type) {
        case "bookmarkStart":
          countBoundary({ id: child.id, type: "start", placement: "inline" });
          break;
        case "bookmarkEnd":
          countBoundary({ id: child.id, type: "end", placement: "inline" });
          break;
        case "commentRangeStart":
        case "commentRangeEnd":
          break;
        case "commentReference":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          break;
        case "run":
          visitRun(child);
          break;
        // Opaque markup: it anchors no bookmark and holds no run.
        case "preservedInline":
          break;
        // A transparent wrapper the link was authored around; the bookmarks
        // and runs inside it are the link's own.
        case "inlineWrapper":
        case "complexField":
          visitParagraphContent(child);
          break;
        default: {
          const unsupported: never = child;
          panic(`Unsupported hyperlink child: ${JSON.stringify(unsupported)}`);
        }
      }
    }
  };

  const visitParagraphContent = (
    content: Paragraph["content"][number],
  ): void => {
    switch (content.type) {
      case "bookmarkStart":
        countBoundary({ id: content.id, type: "start", placement: "inline" });
        return;
      case "bookmarkEnd":
        countBoundary({ id: content.id, type: "end", placement: "inline" });
        return;
      case "run":
        visitRun(content);
        return;
      case "hyperlink":
        visitHyperlink(content);
        return;
      case "simpleField":
        for (const child of content.content) {
          visitParagraphContent(child);
        }
        return;
      case "complexField":
        for (const run of [
          ...(content.fieldCode ?? []),
          ...content.fieldResult,
        ]) {
          visitRun(run);
        }
        return;
      case "inlineSdt":
      case "insertion":
      case "deletion":
      case "moveFrom":
      case "moveTo":
      // A transparent wrapper is transparent to bookmark pairing too: the
      // projection lifts it and its children become the paragraph's own
      // inline sequence, so a boundary inside one is converted at the
      // paragraph's level and has to be counted there.
      case "inlineWrapper":
        for (const child of content.content) {
          visitParagraphContent(child);
        }
        return;
      // Range markers and equations hold no bookmark boundary.
      case "commentRangeStart":
      case "commentRangeEnd":
      case "commentReference":
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
      case "mathEquation":
      case "preservedInline":
        return;
      default: {
        const unsupported: never = content;
        panic(`Unsupported paragraph content: ${JSON.stringify(unsupported)}`);
      }
    }
  };

  const visitBlocks = (nestedBlocks: readonly BlockContent[]): void => {
    for (const block of nestedBlocks) {
      switch (block.type) {
        case "paragraph":
          for (const content of block.content) {
            visitParagraphContent(content);
          }
          break;
        case "table":
          // A table's and a row's own markers are counted where they stand,
          // because either half of a pair may be one: Word writes a bookmark
          // that selects whole rows as a child of `w:tr`, and closes it inside
          // a cell's paragraph as often as it closes it on the row.
          // In document order, since a pair opens before it closes: each marker
          // stands before the child its index names.
          for (const [rowIndex, row] of block.rows.entries()) {
            countMarkersAt(block.bookmarks, rowIndex);
            for (const [cellIndex, cell] of row.cells.entries()) {
              countMarkersAt(row.bookmarks, cellIndex);
              visitBlocks(cell.content);
            }
            countMarkersFrom(row.bookmarks, row.cells.length);
          }
          countMarkersFrom(block.bookmarks, block.rows.length);
          break;
        case "blockSdt":
        case "blockCustomXml":
          visitBlocks(block.content);
          break;
        // Opaque markup: nothing inside it for a visitor to reach.
        case "preservedBlock":
          break;
        // A block-level half of a pair whose other half may be inside a
        // paragraph, which is why the walk counts both at one position scale.
        case "bookmarkStart":
          countBoundary({
            id: block.id,
            type: "start",
            placement: "structural",
          });
          break;
        case "bookmarkEnd":
          countBoundary({ id: block.id, type: "end", placement: "structural" });
          break;
        // A move's or a comment's range is no bookmark: nothing here pairs it.
        case "commentRangeStart":
        case "commentRangeEnd":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          break;
        default: {
          const unsupported: never = block;
          panic(`Unsupported block content: ${JSON.stringify(unsupported)}`);
        }
      }
    }
  };

  visitBlocks(blocks);
};

/**
 * The bookmarks whose one start and one end each keep a place of their own:
 * the start opens before the end, or one of them is structural. Its node
 * stands whatever the other does, so the other stands as one too rather than
 * as a paragraph attribute, which would state a second end.
 */
const pairedOf = (
  counts: ReadonlyMap<number, BookmarkBoundaryCount>,
): ReadonlySet<number> =>
  new Set(
    [...counts].flatMap(([id, count]) =>
      count.starts === 1 &&
      count.ends === 1 &&
      count.firstStart !== undefined &&
      count.firstEnd !== undefined &&
      (count.firstStart < count.firstEnd || count.structural > 0)
        ? [id]
        : [],
    ),
  );

/** Bookmark boundaries counted in the order a story meets them. */
class BookmarkBoundaryCounts {
  readonly counts = new Map<number, BookmarkBoundaryCount>();
  private position = 0;

  count({ id, type, placement }: BookmarkBoundary): void {
    const count = this.counts.get(id) ?? { starts: 0, ends: 0, structural: 0 };
    if (placement === "structural") count.structural += 1;
    if (type === "start") {
      count.starts += 1;
      count.firstStart ??= this.position;
    } else {
      count.ends += 1;
      count.firstEnd ??= this.position;
    }
    this.position += 1;
    this.counts.set(id, count);
  }

  /** The bookmarks projected as a start and an end (`pairedOf`). */
  paired(): ReadonlySet<number> {
    return pairedOf(this.counts);
  }
}

/** The bookmarks of a story's blocks projected as a start and an end (`pairedOf`). */
export const collectPairedBookmarkIds = (
  blocks: readonly BlockContent[],
): ReadonlySet<number> => {
  const boundaries = new BookmarkBoundaryCounts();
  visitBookmarkBoundaries(blocks, (boundary) => boundaries.count(boundary));
  return boundaries.paired();
};

/**
 * What each field of the conversion context depends on: the package alone,
 * or the story before the block being converted. A block's conversion reads
 * the package fields freely; it reads the story fields only through a
 * recorder, so a converted block is reused only where every story fact it
 * read still holds. Total over the context: a field added to it does not
 * compile until it is placed in one half or the other.
 */
const CONVERSION_CONTEXT_DEPENDENCY = {
  overrideTableStyleFontSizeAndJustification: "package",
  listRenderings: "package",
  numbering: "package",
  theme: "package",
  pageBreakRunSourceDescendants: "package",
  warnPageBreakProjection: "package",
  tableReviewGeometry: "package",
  createMark: "package",
  nextTextBoxGroupId: "story",
  placedTextBoxGroup: "story",
  nextHyperlinkInstanceIndex: "story",
  nextNoteReferenceOccurrenceId: "story",
  pairedBookmarkIds: "story",
  storyRangedCommentIds: "story",
  openCommentIds: "story",
} as const satisfies Record<keyof TableConversionContext, "package" | "story">;

type ContextDependency = typeof CONVERSION_CONTEXT_DEPENDENCY;
type PackageContextField = {
  [K in keyof ContextDependency]: ContextDependency[K] extends "package"
    ? K
    : never;
}[keyof ContextDependency];
type StoryContextField = Exclude<
  keyof TableConversionContext,
  PackageContextField
>;
/** The conversion context a block may read without recording. */
type PackageConversionContext = Pick<
  TableConversionContext,
  PackageContextField
>;
/** The story facts a block's conversion reads, each through its recorder. */
type StoryConversionContext = Pick<TableConversionContext, StoryContextField>;

/** Whether a story holds an id: all a block's conversion asks of a story id set. */
type IdMembership = Pick<ReadonlySet<number>, "has">;

/** A membership whose answers a block's conversion read, recorded to check later. */
class RecordedMembership implements IdMembership {
  readonly answers = new Map<number, boolean>();
  private readonly source: IdMembership;
  constructor(source: IdMembership) {
    this.source = source;
  }
  has(value: number): boolean {
    const answer = this.source.has(value);
    this.answers.set(value, answer);
    return answer;
  }
}

/** One story counter, as the conversion advances it. */
type StoryCounter = { value: number };

/** The story state a block conversion starts from and advances. */
type StoryState = {
  textBoxGroups: StoryCounter;
  placedTextBox: { value: boolean };
  hyperlinks: StoryCounter;
  noteOccurrences: StoryCounter;
  pairedBookmarkIds: IdMembership;
  storyRangedCommentIds: IdMembership;
  openCommentIds: Set<number>;
};

type SetReads = { answers: ReadonlyMap<number, boolean> };

/** Every story fact one block's conversion read, and how far it advanced the story. */
type StoryReads = {
  textBoxGroups: { start: number; taken: number; used: boolean };
  hyperlinks: { start: number; taken: number };
  noteOccurrences: { start: number; taken: number };
  pairedBookmarkIds: SetReads;
  storyRangedCommentIds: SetReads;
  /** The comments open at the block's start and end, one array when the same. */
  openCommentIds: { start: readonly number[]; end: readonly number[] };
};

const setReadsHold = (reads: SetReads, set: IdMembership): boolean => {
  for (const [value, answer] of reads.answers)
    if (set.has(value) !== answer) return false;
  return true;
};

/** Whether `set` holds exactly `ids`, in their order. */
const holdsInOrder = (ids: readonly number[], set: ReadonlySet<number>) => {
  if (ids.length !== set.size) return false;
  let index = 0;
  for (const id of set) {
    if (ids[index] !== id) return false;
    index += 1;
  }
  return true;
};

const storyReadsHold = (reads: StoryReads, state: StoryState): boolean =>
  (!reads.textBoxGroups.used ||
    reads.textBoxGroups.start === state.textBoxGroups.value) &&
  (reads.hyperlinks.taken === 0 ||
    reads.hyperlinks.start === state.hyperlinks.value) &&
  (reads.noteOccurrences.taken === 0 ||
    reads.noteOccurrences.start === state.noteOccurrences.value) &&
  setReadsHold(reads.pairedBookmarkIds, state.pairedBookmarkIds) &&
  setReadsHold(reads.storyRangedCommentIds, state.storyRangedCommentIds) &&
  // In the set's own order: comment marks are added in it.
  holdsInOrder(reads.openCommentIds.start, state.openCommentIds);

/** Advance the story past a block whose reads hold, as converting it would. */
const advanceStory = (reads: StoryReads, state: StoryState): void => {
  state.textBoxGroups.value += reads.textBoxGroups.taken;
  if (reads.textBoxGroups.used) state.placedTextBox.value = true;
  state.hyperlinks.value += reads.hyperlinks.taken;
  state.noteOccurrences.value += reads.noteOccurrences.taken;
  // The reads held, so the open comments are the start ones: a block that
  // opened or closed none leaves them as they are.
  if (reads.openCommentIds.end === reads.openCommentIds.start) return;
  state.openCommentIds.clear();
  for (const id of reads.openCommentIds.end) state.openCommentIds.add(id);
};

const setReadsOf = (set: RecordedMembership): SetReads => ({
  answers: set.answers,
});

/**
 * Fix the facts kept outside the fields of a block's paragraphs, a table's
 * too: a converted block is reused while it is the same object, so they must
 * stay the ones it was converted with.
 */
const sealBlockFacts = (block: Paragraph | Table): void => {
  const visit = (blocks: readonly BlockContent[]): void => {
    for (const child of blocks) {
      switch (child.type) {
        case "paragraph":
          sealParagraphFacts(child);
          break;
        case "table":
          for (const row of child.rows)
            for (const cell of row.cells) visit(cell.content);
          break;
        case "blockSdt":
        case "blockCustomXml":
          visit(child.content);
          break;
        case "preservedBlock":
        case "bookmarkStart":
        case "bookmarkEnd":
        case "commentRangeStart":
        case "commentRangeEnd":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          break;
        default: {
          const _: never = child;
          return _;
        }
      }
    }
  };
  visit([block]);
};

type CachedBlock = {
  nodes: readonly PMNode[];
  reads: StoryReads;
};

type ProjectionPackageInputs = {
  overrideTableStyleFontSizeAndJustification: boolean;
  styles: DeepReadonly<StyleDefinitions> | undefined;
  theme: DeepReadonly<Theme> | null;
  numbering: NumberingDefinitions | undefined;
  warn: ParseContext["warn"] | undefined;
  tableReviewGeometry: ToProseDocOptions["tableReviewGeometry"];
};

const buildPackageInputs = (
  document: Document,
  options?: ToProseDocOptions,
): ProjectionPackageInputs => ({
  overrideTableStyleFontSizeAndJustification:
    document.package.settings?.overrideTableStyleFontSizeAndJustification ===
    true,
  styles: options?.styles ?? document.package.styles,
  theme: options?.theme ?? document.package.theme ?? null,
  numbering: document.package.numbering,
  warn: options?.warn,
  tableReviewGeometry: options?.tableReviewGeometry,
});

const samePackageInputs = (
  a: ProjectionPackageInputs,
  b: ProjectionPackageInputs,
): boolean => {
  const checks = {
    overrideTableStyleFontSizeAndJustification:
      a.overrideTableStyleFontSizeAndJustification ===
      b.overrideTableStyleFontSizeAndJustification,
    styles: a.styles === b.styles,
    theme: a.theme === b.theme,
    numbering: a.numbering === b.numbering,
    warn: a.warn === b.warn,
    tableReviewGeometry: a.tableReviewGeometry === b.tableReviewGeometry,
  } satisfies Record<keyof ProjectionPackageInputs, boolean>;
  return Object.values(checks).every(Boolean);
};

type DocProjectionAttrs = {
  readonly [PROSE_PARAGRAPH_SOURCE_CONTRACT_ATTR]: ReturnType<
    typeof getDocumentParagraphPropertySourceContract
  > | null;
  readonly _finalSectionStart: string | null;
  readonly _adjustLineHeightInTable: boolean;
  readonly _overrideTableStyleFontSizeAndJustification: boolean;
  readonly _doNotUseIndentAsNumberingTabStop: boolean;
};

const buildDocProjectionAttrs = (
  document: Document,
  packageInputs: ProjectionPackageInputs,
): DocProjectionAttrs => ({
  [PROSE_PARAGRAPH_SOURCE_CONTRACT_ATTR]:
    getDocumentParagraphPropertySourceContract(document) ?? null,
  _finalSectionStart:
    document.package.document.sections?.at(-1)?.properties.sectionStart ?? null,
  _adjustLineHeightInTable:
    document.package.settings?.adjustLineHeightInTable === true,
  _overrideTableStyleFontSizeAndJustification:
    packageInputs.overrideTableStyleFontSizeAndJustification,
  _doNotUseIndentAsNumberingTabStop:
    document.package.settings?.doNotUseIndentAsNumberingTabStop === true,
});

const sameDocAttrs = (
  a: DocProjectionAttrs,
  b: DocProjectionAttrs,
): boolean => {
  const checks = {
    [PROSE_PARAGRAPH_SOURCE_CONTRACT_ATTR]:
      a[PROSE_PARAGRAPH_SOURCE_CONTRACT_ATTR] ===
      b[PROSE_PARAGRAPH_SOURCE_CONTRACT_ATTR],
    _finalSectionStart: a._finalSectionStart === b._finalSectionStart,
    _adjustLineHeightInTable:
      a._adjustLineHeightInTable === b._adjustLineHeightInTable,
    _overrideTableStyleFontSizeAndJustification:
      a._overrideTableStyleFontSizeAndJustification ===
      b._overrideTableStyleFontSizeAndJustification,
    _doNotUseIndentAsNumberingTabStop:
      a._doNotUseIndentAsNumberingTabStop ===
      b._doNotUseIndentAsNumberingTabStop,
  } satisfies Record<keyof DocProjectionAttrs, boolean>;
  return Object.values(checks).every(Boolean);
};

const sameSuggestedComments = (
  a: ReadonlyMap<number, string>,
  b: ReadonlyMap<number, string>,
): boolean => {
  if (a.size !== b.size) return false;
  for (const [id, suggestionId] of a) {
    if (b.get(id) !== suggestionId) return false;
  }
  return true;
};

type ConvertedDocInputs = {
  readonly packageInputs: ProjectionPackageInputs;
  readonly docAttrs: DocProjectionAttrs;
  readonly suggestedComments: ReadonlyMap<number, string>;
};

const sameConvertedDocInputs = (
  a: ConvertedDocInputs,
  b: ConvertedDocInputs,
): boolean => {
  const checks = {
    packageInputs: samePackageInputs(a.packageInputs, b.packageInputs),
    docAttrs: sameDocAttrs(a.docAttrs, b.docAttrs),
    suggestedComments: sameSuggestedComments(
      a.suggestedComments,
      b.suggestedComments,
    ),
  } satisfies Record<keyof ConvertedDocInputs, boolean>;
  return Object.values(checks).every(Boolean);
};

type BlockOrdinalUsage = {
  readonly textBoxGroupsTaken: number;
  readonly placedTextBox: boolean;
  readonly hyperlinksTaken: number;
  readonly noteOccurrencesTaken: number;
};

type ConvertedDocSnapshot = {
  readonly inputs: ConvertedDocInputs;
  readonly blockOrdinals: readonly BlockOrdinalUsage[];
  readonly lastPlacedTextBoxIndex: number;
  readonly hasNumberedRefField: boolean;
};

const convertedDocSnapshots = new WeakMap<PMNode, ConvertedDocSnapshot>();

/** One block's bookmark boundaries, in document order, and comment range starts. */
type BlockMarkers = {
  bookmarks: readonly BookmarkBoundary[];
  commentStarts: readonly number[];
};

const NO_BLOCK_MARKERS: BlockMarkers = { bookmarks: [], commentStarts: [] };

/**
 * Converted blocks kept across projections of one story.
 *
 * A block is the same object in the next document when an edit left it, so
 * its nodes can be reused where the story facts its conversion read are the
 * same: the counters it drew from, the comments open at its start, and the
 * bookmark and comment ids it asked about. The package inputs (styles,
 * theme, numbering) are part of the cache: a projection over other ones
 * starts the cache over.
 */
export class ProjectionBlockCache {
  readonly salt: string = newTextBoxGroupSalt();
  /** The story's top-level blocks as the last pass continued them. */
  readonly carriers = new CarrierContinuationCache();
  /** The last story document that passed validation. */
  validated: ValidatedStory | undefined;
  private inputs: ProjectionPackageInputs | undefined;
  private context:
    (PackageConversionContext & { styleResolver: StyleEngine }) | undefined;
  private blocks = new WeakMap<Paragraph | Table, CachedBlock>();
  /** Each top-level block's comment range starts and bookmark boundaries. */
  private markers = new WeakMap<BlockContent, BlockMarkers>();

  /**
   * `collectPairedBookmarkIds` and `rangedCommentIds` of a story's blocks,
   * from what each block holds, kept by the block: a block an edit left is
   * not walked again.
   */
  storyMarkers(blocks: readonly BlockContent[]): {
    pairedBookmarkIds: ReadonlySet<number>;
    rangedCommentIds: ReadonlySet<number>;
  } {
    const boundaries = new BookmarkBoundaryCounts();
    const ranged = new Set<number>();
    for (const block of blocks) {
      let markers = this.markers.get(block);
      if (markers === undefined) {
        const bookmarks: BookmarkBoundary[] = [];
        visitBookmarkBoundaries([block], (boundary) =>
          bookmarks.push(boundary),
        );
        const commentStarts = [...rangedCommentIds([block])];
        markers =
          bookmarks.length === 0 && commentStarts.length === 0
            ? NO_BLOCK_MARKERS
            : { bookmarks, commentStarts };
        this.markers.set(block, markers);
      }
      if (markers === NO_BLOCK_MARKERS) continue;
      for (const boundary of markers.bookmarks) boundaries.count(boundary);
      for (const id of markers.commentStarts) ranged.add(id);
    }
    return { pairedBookmarkIds: boundaries.paired(), rangedCommentIds: ranged };
  }

  /** The package context for these inputs, the cache started over if they changed. */
  packageContext(
    inputs: ProjectionPackageInputs,
  ): PackageConversionContext & { styleResolver: StyleEngine } {
    const current = this.inputs;
    if (
      this.context !== undefined &&
      current !== undefined &&
      samePackageInputs(current, inputs)
    )
      return this.context;
    this.inputs = inputs;
    this.blocks = new WeakMap();
    this.context = {
      styleResolver: createStyleEngine(inputs.styles),
      overrideTableStyleFontSizeAndJustification:
        inputs.overrideTableStyleFontSizeAndJustification,
      listRenderings: new Map<string, ResolvedListRendering>(),
      numbering:
        inputs.numbering === undefined
          ? undefined
          : getCachedNumberingMap(inputs.numbering),
      theme: inputs.theme,
      // Answers per queried object, so one index serves every projection.
      pageBreakRunSourceDescendants: buildPageBreakRunSourceDescendantIndex([]),
      warnPageBreakProjection: pageBreakProjectionWarn(inputs.warn),
      tableReviewGeometry: inputs.tableReviewGeometry,
      createMark: createMarkInterner(schema),
    };
    return this.context;
  }

  /**
   * The nodes of `paragraph` from the story state it starts at, reused when
   * every story fact its last conversion read still holds, else converted.
   */
  block(
    block: Paragraph | Table,
    state: StoryState,
    convert: (context: TableConversionContext) => PMNode[],
  ): readonly PMNode[] {
    const known = this.blocks.get(block);
    if (known !== undefined && storyReadsHold(known.reads, state)) {
      advanceStory(known.reads, state);
      return known.nodes;
    }
    const context =
      this.context ?? panic("A block cache converts after its package context");
    const textBoxGroups = {
      start: state.textBoxGroups.value,
      taken: 0,
      used: false,
    };
    const hyperlinks = { start: state.hyperlinks.value, taken: 0 };
    const noteOccurrences = { start: state.noteOccurrences.value, taken: 0 };
    const pairedBookmarkIds = new RecordedMembership(state.pairedBookmarkIds);
    const storyRangedCommentIds = new RecordedMembership(
      state.storyRangedCommentIds,
    );
    const openStart = [...state.openCommentIds];
    const story: StoryConversionContext = {
      nextTextBoxGroupId: () => {
        textBoxGroups.taken += 1;
        return `${this.salt}:${state.textBoxGroups.value++}`;
      },
      // A placed group id reads where its group number falls; a block whose
      // paragraphs placed none reads the same anywhere.
      placedTextBoxGroup: () => {
        textBoxGroups.used = true;
        state.placedTextBox.value = true;
      },
      nextHyperlinkInstanceIndex: () => {
        hyperlinks.taken += 1;
        return state.hyperlinks.value++;
      },
      nextNoteReferenceOccurrenceId: () => {
        noteOccurrences.taken += 1;
        return `source-note:${state.noteOccurrences.value++}`;
      },
      pairedBookmarkIds,
      storyRangedCommentIds,
      openCommentIds: state.openCommentIds,
    };
    const blockContext: TableConversionContext = {
      overrideTableStyleFontSizeAndJustification:
        context.overrideTableStyleFontSizeAndJustification,
      listRenderings: context.listRenderings,
      numbering: context.numbering,
      theme: context.theme,
      pageBreakRunSourceDescendants: context.pageBreakRunSourceDescendants,
      warnPageBreakProjection: context.warnPageBreakProjection,
      tableReviewGeometry: context.tableReviewGeometry,
      createMark: context.createMark,
      ...story,
    };
    const nodes = convert(blockContext);
    const reads: StoryReads = {
      textBoxGroups: { ...textBoxGroups },
      hyperlinks,
      noteOccurrences,
      pairedBookmarkIds: setReadsOf(pairedBookmarkIds),
      storyRangedCommentIds: setReadsOf(storyRangedCommentIds),
      openCommentIds: {
        start: openStart,
        end: holdsInOrder(openStart, state.openCommentIds)
          ? openStart
          : [...state.openCommentIds],
      },
    };
    // As the conversion left them: it may record facts of its own.
    sealBlockFacts(block);
    this.blocks.set(block, { nodes, reads });
    return nodes;
  }
}

type BodyConversionEnvOptions = {
  readonly packageInputs: ProjectionPackageInputs;
  readonly cache: ProjectionBlockCache | undefined;
  readonly salt: string;
  readonly story: StoryState;
  readonly blocksForPageBreakIndex: readonly BlockContent[];
};

const createBodyConversionEnv = ({
  packageInputs,
  cache,
  salt,
  story,
  blocksForPageBreakIndex,
}: BodyConversionEnvOptions): {
  styleResolver: StyleEngine;
  conversionContext: TableConversionContext;
} => {
  const shared = cache?.packageContext(packageInputs);
  shared?.pageBreakRunSourceDescendants.include(blocksForPageBreakIndex);
  const styleResolver =
    shared?.styleResolver ?? createStyleEngine(packageInputs.styles);
  const conversionContext: TableConversionContext = {
    overrideTableStyleFontSizeAndJustification:
      packageInputs.overrideTableStyleFontSizeAndJustification,
    listRenderings:
      shared?.listRenderings ?? new Map<string, ResolvedListRendering>(),
    numbering:
      shared?.numbering ??
      (packageInputs.numbering === undefined
        ? undefined
        : getCachedNumberingMap(packageInputs.numbering)),
    theme: shared?.theme ?? packageInputs.theme,
    nextTextBoxGroupId: textBoxGroupIdsFrom(salt, story.textBoxGroups),
    placedTextBoxGroup: () => {
      story.placedTextBox.value = true;
    },
    nextHyperlinkInstanceIndex: () => story.hyperlinks.value++,
    nextNoteReferenceOccurrenceId: () =>
      `source-note:${story.noteOccurrences.value++}`,
    pairedBookmarkIds: story.pairedBookmarkIds,
    pageBreakRunSourceDescendants:
      shared?.pageBreakRunSourceDescendants ??
      buildPageBreakRunSourceDescendantIndex(blocksForPageBreakIndex),
    storyRangedCommentIds: story.storyRangedCommentIds,
    openCommentIds: story.openCommentIds,
    warnPageBreakProjection:
      shared?.warnPageBreakProjection ??
      pageBreakProjectionWarn(packageInputs.warn),
    createMark: shared?.createMark ?? createMarkInterner(schema),
    tableReviewGeometry: packageInputs.tableReviewGeometry,
  };
  return { styleResolver, conversionContext };
};

type ConvertStoryBlocksOptions = {
  readonly blocks: readonly BlockContent[];
  readonly cache: ProjectionBlockCache | undefined;
  readonly styleResolver: StyleEngine;
  readonly story: StoryState;
  readonly conversionContext: TableConversionContext;
};

/**
 * Convert a sequence of body blocks from `story`, advancing `story` and
 * recording per-block ordinal usage. Shared by `toProseDoc` and
 * `patchProseDocWindow` so block conversion cannot drift between them.
 */
const convertStoryBlocks = ({
  blocks,
  cache,
  styleResolver,
  story,
  conversionContext,
}: ConvertStoryBlocksOptions): {
  nodes: PMNode[];
  blockOrdinals: BlockOrdinalUsage[];
} => {
  const convertNested = (nested: readonly BlockContent[]): PMNode[] => {
    const out: PMNode[] = [];
    for (const block of nested) {
      out.push(...convertOne(block));
    }
    return out;
  };

  const convertOne = (block: BlockContent): readonly PMNode[] => {
    switch (block.type) {
      case "paragraph":
        return cache === undefined
          ? convertParagraphWithTextBoxes(block, styleResolver, {
              textBoxGroupId: conversionContext.nextTextBoxGroupId(),
              context: conversionContext,
            })
          : cache.block(block, story, (context) =>
              convertParagraphWithTextBoxes(block, styleResolver, {
                textBoxGroupId: context.nextTextBoxGroupId(),
                context,
              }),
            );
      case "table":
        return cache === undefined
          ? [convertTable(block, styleResolver, conversionContext)]
          : cache.block(block, story, (context) => [
              convertTable(block, styleResolver, context),
            ]);
      case "blockSdt":
        return [convertBlockSdt(block, convertNested)];
      case "blockCustomXml":
        return [convertBlockCustomXml(block, convertNested)];
      case "preservedBlock":
        return [convertPreservedBlock(block)];
      case "bookmarkStart":
      case "bookmarkEnd":
        return [convertBlockBookmarkBoundary(block)];
      case "commentRangeStart":
      case "commentRangeEnd":
        return [
          convertBlockCommentRangeBoundary(
            block,
            conversionContext.openCommentIds,
          ),
        ];
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
        return [convertBlockMoveRangeBoundary(block)];
      default: {
        const unsupported: never = block;
        return panic(
          `Unsupported block content: ${JSON.stringify(unsupported)}`,
        );
      }
    }
  };

  const nodes: PMNode[] = [];
  const blockOrdinals: BlockOrdinalUsage[] = [];
  for (const block of blocks) {
    const tbBefore = story.textBoxGroups.value;
    const hlBefore = story.hyperlinks.value;
    const noBefore = story.noteOccurrences.value;
    story.placedTextBox.value = false;
    nodes.push(...convertOne(block));
    blockOrdinals.push({
      textBoxGroupsTaken: story.textBoxGroups.value - tbBefore,
      placedTextBox: story.placedTextBox.value,
      hyperlinksTaken: story.hyperlinks.value - hlBefore,
      noteOccurrencesTaken: story.noteOccurrences.value - noBefore,
    });
  }
  return { nodes, blockOrdinals };
};

type RecordConvertedDocOptions = {
  readonly pmDoc: PMNode;
  readonly document: Document;
  readonly inputs: ConvertedDocInputs;
  readonly cache: ProjectionBlockCache | undefined;
  readonly salt: string;
  readonly blockOrdinals: readonly BlockOrdinalUsage[];
  readonly lastPlacedTextBoxIndex: number;
  readonly hasNumberedRef: boolean;
};

const recordConvertedDoc = ({
  pmDoc,
  document,
  inputs,
  cache,
  salt,
  blockOrdinals,
  lastPlacedTextBoxIndex,
  hasNumberedRef,
}: RecordConvertedDocOptions): void => {
  const { packageInputs } = inputs;
  markupViewSources.set(pmDoc, {
    document,
    options: {
      ...(packageInputs.styles === undefined
        ? {}
        : { styles: packageInputs.styles }),
      theme: packageInputs.theme,
      ...(cache === undefined ? {} : { blockCache: cache }),
      textBoxGroupSalt: salt,
    },
  });
  convertedDocSnapshots.set(pmDoc, {
    inputs,
    blockOrdinals,
    lastPlacedTextBoxIndex,
    hasNumberedRefField: hasNumberedRef,
  });
};

/**
 * Convert a Document to a ProseMirror document
 *
 * @param document - The Document to convert
 * @param options - Conversion options including style definitions
 */
export function toProseDoc(
  document: Document,
  options?: ToProseDocOptions,
): PMNode {
  return projectProseDoc(document, options);
}

/** `toProseDoc`, for a projection that may be a draft. */
export function projectProseDoc(
  document: Document,
  options?: ProjectionOptions,
): PMNode {
  const paragraphs = document.package.document.content;

  // Default to the document's own styles (symmetric with `theme` below) so a
  // run's character-style formatting is always flattened onto direct marks.
  // The save-side `w:rStyle` reconciliation relies on this: without it, an
  // unexpanded run would look like the user stripped the style's formatting
  // (eigenpal/docx-editor#833).
  const cache = options?.blockCache;
  const packageInputs = buildPackageInputs(document, options);
  const docAttrs = buildDocProjectionAttrs(document, packageInputs);
  const suggestedComments = suggestedCommentIdsOf(document);
  const inputs: ConvertedDocInputs = {
    packageInputs,
    docAttrs,
    suggestedComments,
  };
  const salt =
    cache?.salt ?? options?.textBoxGroupSalt ?? newTextBoxGroupSalt();
  const storyMarkers = cache?.storyMarkers(paragraphs) ?? {
    pairedBookmarkIds: collectPairedBookmarkIds(paragraphs),
    rangedCommentIds: rangedCommentIds(paragraphs),
  };
  const story: StoryState = {
    textBoxGroups: { value: 0 },
    placedTextBox: { value: false },
    hyperlinks: { value: 0 },
    noteOccurrences: { value: 0 },
    pairedBookmarkIds: storyMarkers.pairedBookmarkIds,
    storyRangedCommentIds: storyMarkers.rangedCommentIds,
    openCommentIds: new Set<number>(),
  };
  const { styleResolver, conversionContext } = createBodyConversionEnv({
    packageInputs,
    cache,
    salt,
    story,
    blocksForPageBreakIndex: paragraphs,
  });

  const { nodes, blockOrdinals } = convertStoryBlocks({
    blocks: paragraphs,
    cache,
    styleResolver,
    story,
    conversionContext,
  });

  // Caret-after-final-SDT affordance is provided by `prosemirror-gapcursor`
  // at runtime; we previously injected a trailing empty paragraph here so
  // the caret was not trapped inside an isolating blockSdt, but the
  // synthetic paragraph survived `fromProseDoc` on save and silently
  // appended a `<w:p/>` to the DOCX on every round trip (which adds blank
  // space and shifts pagination in legal templates).

  // Ensure we have at least one paragraph
  if (nodes.length === 0) {
    nodes.push(schema.node("paragraph", {}, []));
  }
  if (suggestedComments.size > 0) {
    for (const [index, node] of nodes.entries())
      nodes[index] = withSuggestedCommentMarks(node, suggestedComments);
  }

  const pmDoc = stampNumberedRefFieldBaselines(
    schema.node("doc", docAttrs, [
      ...(cache === undefined
        ? continueSourceCarrierIdentitiesAcrossInsertedParagraphMarks(nodes)
        : continueSourceCarrierIdentitiesKeeping(nodes, cache.carriers)),
    ]),
  );
  if (options?.validate !== false) {
    const invalid =
      "Document conversion produced an invalid ProseMirror document";
    if (cache === undefined) assertValidProseMirrorDocument(pmDoc, invalid);
    else
      cache.validated = assertValidProseMirrorDocumentKeeping(
        pmDoc,
        invalid,
        cache.validated,
      );
  }

  let lastPlacedTextBoxIndex = -1;
  for (let i = blockOrdinals.length - 1; i >= 0; i -= 1) {
    if (blockOrdinals[i]?.placedTextBox) {
      lastPlacedTextBoxIndex = i;
      break;
    }
  }
  recordConvertedDoc({
    pmDoc,
    document,
    inputs,
    cache,
    salt,
    blockOrdinals,
    lastPlacedTextBoxIndex,
    hasNumberedRef: hasNumberedRefField(pmDoc),
  });
  return pmDoc;
}

export type PatchProseDocWindowOptions = {
  document: Document;
  previousDoc: PMNode;
  previousContent: readonly BlockContent[];
  start: number;
  end: number;
  newEnd: number;
  pairedBookmarkIds: ReadonlySet<number>;
  rangedCommentIds: ReadonlySet<number>;
  openBefore: readonly number[];
  followingOpenBefore: readonly number[] | undefined;
  options: ProjectionOptions;
};

/**
 * Patch only the changed top-level block window `[start, end)` -> `[start, newEnd)`
 * of `previousDoc`, keeping every unchanged child node by reference identity.
 * Returns `undefined` when any cross-block or document-level invariant requires
 * a full `toProseDoc` walk.
 */
export function patchProseDocWindow({
  document,
  previousDoc,
  previousContent,
  start,
  end,
  newEnd,
  pairedBookmarkIds,
  rangedCommentIds: storyRangedCommentIds,
  openBefore,
  followingOpenBefore,
  options,
}: PatchProseDocWindowOptions): PMNode | undefined {
  const cache = options.blockCache;
  const paragraphs = document.package.document.content;
  if (
    cache === undefined ||
    paragraphs.length === 0 ||
    previousDoc.childCount !== previousContent.length
  )
    return undefined;

  const prev = convertedDocSnapshots.get(previousDoc);
  if (
    prev === undefined ||
    prev.blockOrdinals.length !== previousContent.length
  )
    return undefined;

  const packageInputs = buildPackageInputs(document, options);
  const docAttrs = buildDocProjectionAttrs(document, packageInputs);
  const suggestedComments = suggestedCommentIdsOf(document);
  const inputs: ConvertedDocInputs = {
    packageInputs,
    docAttrs,
    suggestedComments,
  };
  if (!sameConvertedDocInputs(prev.inputs, inputs)) return undefined;

  if (start === end && newEnd === start) return previousDoc;

  if (prev.hasNumberedRefField) return undefined;

  let oldTextBoxGroupsTaken = 0;
  for (let i = start; i < end; i += 1) {
    const usage = prev.blockOrdinals[i];
    if (
      usage === undefined ||
      usage.placedTextBox ||
      usage.hyperlinksTaken > 0 ||
      usage.noteOccurrencesTaken > 0
    )
      return undefined;
    oldTextBoxGroupsTaken += usage.textBoxGroupsTaken;
  }

  const windowBlocks = paragraphs.slice(start, newEnd);
  const story: StoryState = {
    textBoxGroups: { value: 0 },
    placedTextBox: { value: false },
    hyperlinks: { value: 0 },
    noteOccurrences: { value: 0 },
    pairedBookmarkIds,
    storyRangedCommentIds,
    openCommentIds: new Set(openBefore),
  };
  const { styleResolver, conversionContext } = createBodyConversionEnv({
    packageInputs,
    cache,
    salt: cache.salt,
    story,
    blocksForPageBreakIndex: windowBlocks,
  });

  const { nodes: rawWindowNodes, blockOrdinals: windowOrdinals } =
    convertStoryBlocks({
      blocks: windowBlocks,
      cache,
      styleResolver,
      story,
      conversionContext,
    });
  if (
    rawWindowNodes.length !== newEnd - start ||
    windowOrdinals.some((usage) => usage.placedTextBox) ||
    story.hyperlinks.value > 0 ||
    story.noteOccurrences.value > 0 ||
    (oldTextBoxGroupsTaken !== story.textBoxGroups.value &&
      prev.lastPlacedTextBoxIndex >= end)
  )
    return undefined;

  if (followingOpenBefore !== undefined) {
    const openAfter = [...story.openCommentIds];
    if (
      openAfter.length !== followingOpenBefore.length ||
      openAfter.some((id, i) => followingOpenBefore[i] !== id)
    )
      return undefined;
  }

  const windowNodes =
    suggestedComments.size === 0
      ? rawWindowNodes
      : rawWindowNodes.map((node) =>
          withSuggestedCommentMarks(node, suggestedComments),
        );

  if (windowNodes.some(hasNumberedRefField)) return undefined;

  // Check carrier continuation across window boundaries.
  const hasBefore = start > 0;
  const hasAfter = end < previousDoc.childCount;
  const beforeNode = hasBefore ? previousDoc.child(start - 1) : undefined;
  const afterNode = hasAfter ? previousDoc.child(end) : undefined;
  const localSlice: PMNode[] = [];
  if (beforeNode !== undefined) localSlice.push(beforeNode);
  localSlice.push(...windowNodes);
  if (afterNode !== undefined) localSlice.push(afterNode);
  const continued = continueSourceCarrierIdentitiesKeeping(
    localSlice,
    cache.carriers,
  );
  if (
    (beforeNode !== undefined && continued[0] !== beforeNode) ||
    (afterNode !== undefined && continued.at(-1) !== afterNode)
  )
    return undefined;
  const patchedWindow = continued.slice(
    hasBefore ? 1 : 0,
    hasAfter ? -1 : undefined,
  );

  // Build patched child array reusing all unchanged PMNode references.
  const patchedChildren: PMNode[] = [];
  for (let i = 0; i < start; i += 1) patchedChildren.push(previousDoc.child(i));
  for (const node of patchedWindow) patchedChildren.push(node);
  for (let i = end; i < previousDoc.childCount; i += 1)
    patchedChildren.push(previousDoc.child(i));

  const pmDoc = recreateProseNodeWithParagraphPropertySource(previousDoc, {
    content: Fragment.fromArray(patchedChildren),
  });
  if (options.validate !== false) {
    const invalid =
      "Document conversion produced an invalid ProseMirror document";
    cache.validated = assertValidProseMirrorDocumentKeeping(
      pmDoc,
      invalid,
      cache.validated,
    );
  }
  const nextBlockOrdinals: BlockOrdinalUsage[] = [
    ...prev.blockOrdinals.slice(0, start),
    ...windowOrdinals,
    ...prev.blockOrdinals.slice(end),
  ];
  const nextLastPlacedTextBoxIndex =
    prev.lastPlacedTextBoxIndex >= end
      ? prev.lastPlacedTextBoxIndex + (newEnd - end)
      : prev.lastPlacedTextBoxIndex;
  recordConvertedDoc({
    pmDoc,
    document,
    inputs,
    cache,
    salt: cache.salt,
    blockOrdinals: nextBlockOrdinals,
    lastPlacedTextBoxIndex: nextLastPlacedTextBoxIndex,
    hasNumberedRef: false,
  });
  return pmDoc;
}

/** The comments pending suggestions propose, by comment id. */
const suggestedCommentIdsOf = (document: Document): Map<number, string> => {
  const suggested = new Map<number, string>();
  for (const comment of document.package.document.comments ?? [])
    if (comment.suggestionId !== undefined)
      suggested.set(comment.id, comment.suggestionId);
  return suggested;
};

/**
 * Give the comment marks of a proposed comment the suggestion that proposes
 * it, so the editor lists, accepts and rejects the comment with it. Nodes
 * with nothing to stamp are returned as they are.
 */
const withSuggestedCommentMarks = (
  node: PMNode,
  suggested: ReadonlyMap<number, string>,
): PMNode => {
  let marks: readonly Mark[] = node.marks;
  for (const mark of node.marks) {
    if (mark.type.name !== "comment") continue;
    const suggestionId = suggested.get(mark.attrs["commentId"]);
    if (
      suggestionId === undefined ||
      mark.attrs["suggestionId"] === suggestionId
    )
      continue;
    marks = node.type.schema
      .mark(mark.type, { ...mark.attrs, suggestionId })
      .addToSet(mark.removeFromSet(marks));
  }
  if (node.childCount === 0)
    return marks === node.marks ? node : node.mark(marks);
  const children: PMNode[] = [];
  let changed = marks !== node.marks;
  for (let index = 0; index < node.childCount; index += 1) {
    const child = node.child(index);
    const stamped = withSuggestedCommentMarks(child, suggested);
    changed ||= stamped !== child;
    children.push(stamped);
  }
  return changed
    ? recreateProseNodeWithParagraphPropertySource(node, {
        content: children,
        marks,
      })
    : node;
};

/**
 * Carry a block folio does not model into the editor as a zero-width node.
 *
 * The node's place in the document is the whole of its position, so it needs
 * no index and nothing has to keep one honest as the blocks around it change.
 */
function convertPreservedBlock(block: PreservedBlock): PMNode {
  return schema.node("preservedBlock", {
    xml: block.xml,
    readerText: block.readerText ?? null,
  });
}

/**
 * Carry a bookmark marker that stands between two blocks into the editor.
 *
 * Unconditional, unlike the inline atom: an unpaired inline boundary falls
 * back to the paragraph's `bookmarks` attribute, and a marker between blocks
 * has no paragraph to fall back to. Dropping it is the loss this node exists
 * to prevent, and the integrity pass removes a boundary whose partner really
 * has gone.
 */
function convertBlockBookmarkBoundary(
  block: BookmarkStart | BookmarkEnd,
): PMNode {
  return schema.node(
    "blockBookmarkBoundary",
    bookmarkBoundaryAttrsFromMarker(block),
  );
}

/**
 * A comment range marker standing between blocks, kept between the same two.
 * It opens or closes the comment for the text that follows, as the same
 * marker inside a paragraph does, so the comment's mark covers that text.
 */
function convertBlockCommentRangeBoundary(
  block: CommentRangeStart | CommentRangeEnd,
  openCommentIds: Set<number>,
): PMNode {
  if (block.type === "commentRangeStart") openCommentIds.add(block.id);
  else openCommentIds.delete(block.id);
  return schema.node(BLOCK_COMMENT_RANGE_BOUNDARY_NODE_NAME, { marker: block });
}

/** A move range marker standing between blocks, kept between the same two. */
function convertBlockMoveRangeBoundary(block: MoveRangeMarker): PMNode {
  return schema.node(BLOCK_MOVE_RANGE_BOUNDARY_NODE_NAME, { marker: block });
}

/**
 * Carry an inline child folio does not model into the editor as an opaque atom.
 *
 * The same atom the run level uses, tagged with the level it came from: the
 * markup is a paragraph child and the save path must not put it back inside a
 * `w:r`. It carries whatever marks surround it, so a capture inside a
 * `w:ins` keeps the insertion and is accepted or rejected with it.
 */
function preservedInlineNode(content: PreservedInline): PMNode {
  return schema.node("preservedXml", {
    xml: content.xml,
    text: content.text,
    level: PRESERVED_XML_LEVELS.inline,
    // What a folded list-number capture stands for goes along as it is, so
    // that the conversion back can put it on the line where the fold's rule
    // no longer hides it.
    ...(content.foldedListNumber
      ? { foldedListNumber: content.foldedListNumber }
      : {}),
  });
}

/**
 * Convert a `BlockSdt` model node into a `blockSdt` PM node, recursively
 * converting its children with the caller-supplied block converter. Pass
 * the preserved `w:sdtPr` children and the verbatim `<w:sdtEndPr>` through
 * as attrs so the serializer can put them back after a save.
 */
function convertBlockSdt(
  blockSdt: BlockSdt,
  convertBlocks: (blocks: BlockContent[]) => PMNode[],
): PMNode {
  const props = blockSdt.properties;
  const attrs: Record<string, unknown> = {
    sdtType: props.sdtType,
    alias: props.alias ?? null,
    tag: props.tag ?? null,
    id: props.id ?? null,
    lock: props.lock ?? null,
    placeholder: props.placeholder ?? null,
    showingPlaceholder: props.showingPlaceholder ?? null,
    dateFormat: props.dateFormat ?? null,
    dateValueISO: props.dateValueISO ?? null,
    listItems: props.listItems ? JSON.stringify(props.listItems) : null,
    dropdownLastValue: props.dropdownLastValue ?? null,
    checked: props.checked ?? null,
    // Mark explicitly when the source content was empty. fromProseDoc reads
    // this on save to drop the synthetic filler below — without an explicit
    // marker we couldn't distinguish source `<w:sdtContent/>` (filler
    // inserted here) from source `<w:sdtContent><w:p/></w:sdtContent>`
    // (a real authored empty paragraph the user wants preserved).
    _originallyEmpty: blockSdt.content.length === 0,
    _preserved: props.preserved ?? null,
    rawEndPropertiesXml: props.rawEndPropertiesXml ?? null,
    endProperties: props.endProperties ?? null,
    rawSdtChildrenBeforeContent: props.rawSdtChildrenBeforeContent ?? null,
    rawSdtChildrenAfterContent: props.rawSdtChildrenAfterContent ?? null,
  };
  const children = convertBlocks(blockSdt.content);
  // ProseMirror `blockSdt` requires at least one block child; insert an empty
  // paragraph for a truly empty control rather than producing an invalid node.
  if (children.length === 0) {
    children.push(schema.node("paragraph", {}, []));
  }
  return schema.node("blockSdt", attrs, children);
}

function convertBlockCustomXml(
  block: BlockCustomXml,
  convertBlocks: (blocks: BlockContent[]) => PMNode[],
): PMNode {
  const children = convertBlocks(block.content);
  if (children.length === 0) {
    children.push(schema.node("paragraph", {}, []));
  }
  return schema.node(
    "blockCustomXml",
    {
      openingXml: block.openingXml,
      closingXml: block.closingXml,
      _originallyEmpty: block.content.length === 0,
      insertion: block.insertion ?? null,
      deletion: block.deletion ?? null,
    },
    children,
  );
}

type ResolvedListRendering = ListRenderingDefinition;

const resolveListRendering = (
  numPr: { numId: number; ilvl?: number },
  context: TableConversionContext,
): ResolvedListRendering => {
  const key = `${numPr.numId}:${numPr.ilvl ?? 0}`;
  const cached = context.listRenderings.get(key);
  if (cached !== undefined) return cached;
  const resolved = resolveListRenderingDefinition(numPr, context.numbering);
  context.listRenderings.set(key, resolved);
  return resolved;
};

/**
 * Convert a Paragraph to a ProseMirror paragraph node
 *
 * Resolves style-based text formatting and passes it to runs so that
 * paragraph styles (like Heading1) apply their font size, color, etc.
 */
function convertParagraph(
  paragraph: Paragraph,
  styleResolver: StyleEngine | null,
  context: TableConversionContext,
  extraRunFormatting?: DeepReadonly<TextFormatting>,
  tableParagraphOverlay?: TableCellParagraphSpacingOverlay,
  textBoxAnchors?: ReadonlyMap<Shape, string>,
): PMNode {
  const {
    nextHyperlinkInstanceIndex,
    pairedBookmarkIds,
    pageBreakRunSourceDescendants,
    storyRangedCommentIds,
    openCommentIds,
  } = context;
  let runIdentityId = 0;
  let hyphenElementId = 0;
  const runScope = {
    nextRunIdentityId: () => runIdentityId++,
    nextHyphenElementId: () => hyphenElementId++,
    nextNoteReferenceOccurrenceId: context.nextNoteReferenceOccurrenceId,
    createMark: context.createMark,
  };
  const directFormatting =
    paragraphFormattingWithAuthoredIndentation(paragraph);
  const { attrs, effectiveFrame } = paragraphFormattingToAttrs(
    paragraph,
    styleResolver,
    tableParagraphOverlay,
  );
  if (directFormatting === undefined)
    Reflect.deleteProperty(attrs, "_originalFormatting");
  else attrs._originalFormatting = directFormatting;
  const numPr = effectiveParagraphNumbering(
    paragraphNumberingSourcesFromBoundary({
      numPr: attrs.numPr,
      numPrFromStyle: attrs.numPrFromStyle,
    }),
  );
  if (
    numPr.kind === "none" &&
    (paragraph.formatting?.numPr?.kind === "none" ||
      (paragraph.listRendering !== undefined &&
        context.numbering !== undefined))
  )
    Object.assign(attrs, CLEARED_LIST_RENDERING_ATTRS);
  else if (context.numbering !== undefined && numPr?.kind === "reference") {
    Object.assign(
      attrs,
      listIndentationProvenancePatch({
        direct: paragraphIndentationFromFormatting(directFormatting),
        styleFormatting: attrs._styleResolvedFormatting,
        numberingSource: attrs.numPrFromStyle == null ? "paragraph" : "style",
        numPr: { numId: numPr.numId, ilvl: numPr.ilvl ?? 0 },
        numbering: context.numbering,
      }),
    );
    const { rendering, nextSlotOffset } = resolveListRendering(numPr, context);
    if (rendering !== null) {
      const cached = paragraph.listRendering;
      // Parsed markers include paragraph counters and folded LISTNUM text that
      // the definition-only computation cannot reconstruct. Preserve them only
      // while their reference and every rendering definition field still match.
      const cacheMatches =
        cached !== undefined &&
        listRenderingDefinitionsMatch(cached, rendering) &&
        (cached.markerSecondSlotOffsetTwips === undefined ||
          cached.markerSecondSlotOffsetTwips === nextSlotOffset);
      // Matching cached attrs were already projected by paragraphFormattingToAttrs.
      if (!cacheMatches)
        Object.assign(
          attrs,
          CLEARED_LIST_RENDERING_ATTRS,
          listRenderingAttrPatch(rendering),
        );
    } else Object.assign(attrs, CLEARED_LIST_RENDERING_ATTRS);
  }
  if (attrs._propertyChanges) {
    attrs._propertyChanges = attrs._propertyChanges.map((change) => {
      const previous = change.previousFormatting;
      if (!previous) return change;
      const inherited = styleResolver?.resolveParagraphStyle(
        previous.styleId ?? undefined,
      ).paragraphFormatting?.numPr;
      const sources = paragraphNumberingSourcesFromBoundary({
        numPr: previous.numPr,
        numPrFromStyle: inherited ?? previous.numPrFromStyle,
      });
      const originalNumbering = effectiveParagraphNumbering(sources);
      const originalRendering =
        originalNumbering.kind === "reference"
          ? listRenderingFor(originalNumbering, context.numbering ?? null)
          : {};
      return {
        ...change,
        previousFormatting: {
          ...originalRendering,
          ...previous,
          numPrFromStyle:
            sources.numPrFromStyle === undefined
              ? null
              : paragraphNumberingAttr(sources.numPrFromStyle),
        },
      };
    });
  }
  reportParagraphPageBreakProjection({
    paragraph,
    attrs,
    effectiveFrame,
    sourceDescendants: pageBreakRunSourceDescendants,
    warn: context.warnPageBreakProjection,
  });
  const inlineNodes: PMNode[] = [];
  let inlineOffset = 0;
  let bookmarksArr: { id: number; name: string }[] | undefined;
  let emptyHyperlinks:
    NonNullable<ParagraphAttrs["_emptyHyperlinks"]> | undefined;

  // The wrappers the item now being converted sat inside. The loop over the
  // paragraph's content is the only writer, and it sets this before entering
  // the switch, so every node the switch emits gets the item's own stack.
  let wrapperStack: readonly InlineWrapperLayer[] = [];
  let paragraphKeepsBoundaryNodes = false;
  const emitInlineNodes = (
    nodes: PMNode[],
    commentsAlreadyApplied = false,
  ): void => {
    if (nodes.length === 0) {
      return;
    }
    const wrappedNodes = withInlineWrapperMark(nodes, wrapperStack);
    const markedNodes = commentsAlreadyApplied
      ? wrappedNodes
      : applyCommentMarks(wrappedNodes, openCommentIds);
    inlineNodes.push(...markedNodes);
    for (const node of markedNodes) {
      inlineOffset += node.nodeSize;
    }
  };
  const emitInlineNode = (node: PMNode | null): void => {
    if (!node) {
      return;
    }
    emitInlineNodes([node]);
  };

  // A paragraph mark's run properties format the mark alone: body runs take
  // the table, paragraph style and default character style cascade only.
  const {
    baseFormatting: baseRunFormatting,
    baseToggleCascade: orderedToggleFormatting,
    defaultFormatting: ordinaryBaseWithDefaultCharacter,
    defaultToggleCascade: defaultCharacterStyleCascade,
    inheritedFormatting: defaultRunFormatting,
    inheritedToggleCascade: defaultToggleCascade,
  } = resolveParagraphInheritedRunFormatting({
    styleId: paragraph.formatting?.styleId,
    tableRunFormatting: extraRunFormatting,
    styleResolver,
  });
  const getHistoricalRunFormatting: RunFormattingResolver = (formatting) => {
    const hasCharacterStyle = formatting?.styleId !== undefined;
    return {
      formatting: hasCharacterStyle
        ? baseRunFormatting
        : ordinaryBaseWithDefaultCharacter,
      ...(!hasCharacterStyle ? { implicitCharacterStyleApplied: true } : {}),
      toggleCascade: hasCharacterStyle
        ? orderedToggleFormatting
        : defaultCharacterStyleCascade,
    };
  };
  // A run that states nothing takes the cascade's resolved toggles as they
  // stand; one that states something resolves them again over its own.
  const getInheritedRunFormatting = (
    formatting: DeepReadonly<TextFormatting> | undefined,
    fieldType?: string,
  ): ResolvedRunFormatting =>
    fieldType === "TOC" ||
    formatting?.styleId !== undefined ||
    hasDirectRunFormatting(formatting)
      ? getHistoricalRunFormatting(formatting)
      : {
          formatting: defaultRunFormatting,
          implicitCharacterStyleApplied: true,
          toggleCascade: defaultToggleCascade,
        };
  const trackedRunFormattingResolvers: TrackedRunFormattingResolvers = {
    current: getInheritedRunFormatting,
    historical: getHistoricalRunFormatting,
  };
  const emitTrackedChange = (
    change: Insertion | Deletion | MoveFrom | MoveTo,
    markType: "insertion" | "deletion",
    moveKind: "moveFrom" | "moveTo" | null,
  ): void => {
    emitInlineNodes(
      convertTrackedChange(
        change,
        markType,
        nextHyperlinkInstanceIndex,
        runScope,
        trackedRunFormattingResolvers,
        styleResolver,
        moveKind,
        textBoxAnchors,
        wrapperStack,
        openCommentIds,
        {
          preserveSdtBoundaryOccurrences: paragraphKeepsBoundaryNodes,
        },
      ),
      true,
    );
  };

  // A link built with a wrapper that holds what a link cannot hold reads as
  // the parser reads one: the wrapper owns the link's pieces.
  // A field built with a wrapper that holds what a field cannot hold keeps
  // it as the capture the parser reads.
  const stacked = withInlineWrapperStacks(
    withFieldWrapperCaptures(withLinkedPiecesInWrappers(paragraph.content)),
  );
  visitInlineContentSlots(paragraph, ({ item }) => {
    if (keepsCommentBoundaryNodes(item)) paragraphKeepsBoundaryNodes = true;
  });
  const emptyRanges = planEmptyRanges(
    stacked.map((item) => item.content),
    stacked.map(({ stack }) => stack),
  );
  for (const [index, { content, stack }] of stacked.entries()) {
    wrapperStack = stack;
    const anchored = emptyRanges.anchorAt.get(index);
    if (anchored) {
      emitInlineNode(schema.node(RANGE_ANCHOR_NODE_NAME, anchored));
      continue;
    }
    // The end of a range the anchor already holds. Writing it again here would
    // close a range that closed at the anchor.
    if (emptyRanges.closedAt.has(index)) {
      continue;
    }
    switch (content.type) {
      case "commentRangeStart":
        openCommentIds.add(content.id);
        if (paragraphKeepsBoundaryNodes) {
          emitInlineNodes(
            [
              schema.node(COMMENT_RANGE_BOUNDARY_NODE_NAME, {
                marker: content,
              }),
            ],
            true,
          );
        }
        break;
      case "commentRangeEnd":
        openCommentIds.delete(content.id);
        if (paragraphKeepsBoundaryNodes) {
          emitInlineNodes(
            [
              schema.node(COMMENT_RANGE_BOUNDARY_NODE_NAME, {
                marker: content,
              }),
            ],
            true,
          );
        }
        break;
      case "commentReference":
        // A reference whose own range exists already has its highlight;
        // anchoring it onto neighbouring text would stretch that range to
        // wherever the reference sits. Only a bare reference borrows a
        // neighbour's.
        if (!storyRangedCommentIds.has(content.id)) {
          anchorPointComment(inlineNodes, content.id);
        }
        // The reference is an inline atom of its own, so where it sits among
        // the range ends around it survives the edit. Emitting it through the
        // shared path gives it the marks of the ranges still open over it,
        // which is what tells `fromProseDoc` which ends precede it.
        emitInlineNode(
          schema.node("commentReference", { commentId: content.id }),
        );
        break;
      case "run":
        emitInlineNodes(
          convertRun(
            content,
            getInheritedRunFormatting(content.formatting),
            runScope,
            styleResolver,
            textBoxAnchors,
          ),
        );
        break;
      case "hyperlink": {
        const currentHyperlinkIndex = nextHyperlinkInstanceIndex();
        const linkNodes = convertHyperlink(content, {
          getInheritedRunFormatting,
          styleResolver,
          hyperlinkIndex: currentHyperlinkIndex,
          textBoxAnchors,
          runScope,
          openCommentIds,
        });
        if (linkNodes.length === 0) {
          const emptyWrapperStacks = emptyInlineWrapperStacks(content.children);
          emptyHyperlinks ??= [];
          emptyHyperlinks.push({
            offset: inlineOffset,
            ...(content.href !== undefined ? { href: content.href } : {}),
            ...(content.anchor !== undefined ? { anchor: content.anchor } : {}),
            ...(content.tooltip !== undefined
              ? { tooltip: content.tooltip }
              : {}),
            ...(content.rId !== undefined ? { rId: content.rId } : {}),
            ...(content.target !== undefined ? { target: content.target } : {}),
            ...(content.history !== undefined
              ? { history: content.history }
              : {}),
            ...(content.docLocation !== undefined
              ? { docLocation: content.docLocation }
              : {}),
            ...(emptyWrapperStacks.length === 0
              ? {}
              : { _docxEmptyWrapperStacks: emptyWrapperStacks }),
          });
          break;
        }
        emitInlineNodes(linkNodes, true);
        break;
      }
      case "simpleField":
      case "complexField":
        emitInlineNodes(
          [
            convertField(content, {
              getInheritedRunFormatting,
              styleResolver,
              nextHyperlinkInstanceIndex,
              runScope,
              textBoxAnchors,
              openCommentIds,
            }),
          ].filter((node): node is PMNode => node !== null),
          true,
        );
        break;
      case "inlineSdt":
        emitInlineNodes(
          [
            convertInlineSdt(
              content,
              nextHyperlinkInstanceIndex,
              runScope,
              getInheritedRunFormatting,
              trackedRunFormattingResolvers,
              styleResolver,
              textBoxAnchors,
              stack,
              openCommentIds,
            ),
          ].filter((node): node is PMNode => node !== null),
          true,
        );
        break;
      case "insertion":
      case "moveTo":
        emitTrackedChange(
          content,
          "insertion",
          content.type === "moveTo" ? "moveTo" : null,
        );
        break;
      case "deletion":
      case "moveFrom":
        emitTrackedChange(
          content,
          "deletion",
          content.type === "moveFrom" ? "moveFrom" : null,
        );
        break;
      case "mathEquation":
        emitInlineNode(convertMathEquation(content));
        break;
      case "bookmarkStart":
        if (
          pairedBookmarkIds.has(content.id) ||
          content.copyOriginAncestors !== undefined
        ) {
          emitInlineNode(
            schema.node(
              "bookmarkBoundary",
              bookmarkBoundaryAttrsFromMarker(content),
            ),
          );
          break;
        }
        // Legacy structural placement records only the start on a paragraph and
        // uses the paragraph attr to preserve its existing save behavior.
        if (!bookmarksArr) {
          bookmarksArr = [];
        }
        bookmarksArr.push({ id: content.id, name: content.name });
        break;
      case "bookmarkEnd":
        if (
          pairedBookmarkIds.has(content.id) ||
          content.copyOriginAncestors !== undefined
        ) {
          emitInlineNode(
            schema.node(
              "bookmarkBoundary",
              bookmarkBoundaryAttrsFromMarker(content),
            ),
          );
        }
        // An unpaired end has no node: the legacy paragraph attr records the
        // start alone, and the save path rebuilds the end from the source.
        break;
      // Each non-empty move-range boundary is a hidden atom at its authored
      // position. The atom can carry transparent-wrapper marks, so two moves
      // of the same kind and a marker nested in a wrapper stay distinct. An
      // empty pair travels as the single `rangeAnchor` emitted above.
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
        emitInlineNode(
          schema.node(MOVE_RANGE_BOUNDARY_NODE_NAME, { marker: content }),
        );
        break;
      case "preservedInline":
        emitInlineNode(preservedInlineNode(content));
        break;
      default: {
        const unsupported: never = content;
        panic(`Unsupported paragraph content: ${JSON.stringify(unsupported)}`);
      }
    }
  }

  if (extraRunFormatting !== undefined || inlineNodes.length > 0) {
    // The paragraph-mark font paints an empty paragraph's glyph. Only emitted
    // content selects body-run defaults: empty source wrappers emit nothing.
    // Otherwise the save leg mistakes the document-default font for a direct
    // override of the paragraph-mark font.
    if (extraRunFormatting !== undefined) {
      attrs._tableRunFormatting = extraRunFormatting;
    }
    if (defaultRunFormatting) {
      attrs.defaultTextFormatting = defaultRunFormatting;
    } else {
      delete attrs.defaultTextFormatting;
    }
  }
  if (bookmarksArr) {
    attrs.bookmarks = bookmarksArr;
  }
  if (emptyHyperlinks) {
    attrs._emptyHyperlinks = emptyHyperlinks;
  }

  return createProseParagraphWithPropertySource(
    schema.nodes["paragraph"],
    paragraph,
    {
      attrs,
      content: continueSourceCarrierIdentitiesAcrossRevisions(inlineNodes),
    },
  );
}

/**
 * Apply comment marks to PM nodes within a comment range.
 */
function applyCommentMarks(nodes: PMNode[], commentIds: Set<number>): PMNode[] {
  if (commentIds.size === 0) {
    return nodes;
  }
  const commentMarkType = schema.marks["comment"];
  if (!commentMarkType) {
    return nodes;
  }
  const commentMarks = [...commentIds]
    .toSorted((left, right) => left - right)
    .map((commentId) => commentMarkType.create({ commentId }));

  return nodes.map((node) => {
    // The paragraph owns marks on inline nodes; a node's mark policy governs its children.
    if (!node.isInline) {
      return node;
    }
    let marks = node.marks;
    for (const commentMark of commentMarks) {
      marks = commentMark.addToSet(marks);
    }
    return node.mark(marks);
  });
}

function anchorPointComment(nodes: PMNode[], commentId: number): void {
  const commentMark = schema.marks["comment"]?.create({
    commentId,
    point: true,
  });
  if (!commentMark) {
    return;
  }

  for (let index = nodes.length - 1; index >= 0; index--) {
    const node = nodes[index];
    if (!node?.isText) {
      continue;
    }
    nodes[index] = node.mark(commentMark.addToSet(node.marks));
    return;
  }
}

/**
 * One node of a revision's content with the revision recorded on it.
 *
 * An inline content control is an `inline*` node rather than an atom, so it is
 * not a run carrier: the revision goes on the leaves it holds, and the control
 * records that the revision encloses it. The leaves alone would read the same
 * for `w:ins > w:sdt` and `w:sdt > w:ins`; the record is what lets the save leg
 * write the revision back around the control, and resolving it remove the
 * control, only for the first.
 */
const withTrackedRunMark = (
  node: PMNode,
  mark: Mark,
  ancestor: TrackedRevisionAncestor,
): PMNode => {
  if (node.type.name === INLINE_CONTENT_CONTROL_NODE_NAME) {
    const marked: PMNode[] = [];
    for (let index = 0; index < node.childCount; index += 1) {
      marked.push(withTrackedRunMark(node.child(index), mark, ancestor));
    }
    return recreateProseNodeWithParagraphPropertySource(node, {
      attrs: withEnclosingRevision(node, ancestor.revisionId) ?? node.attrs,
      content: marked,
    });
  }
  const nestedMark = node.marks.find(
    ({ type }) => type.name === "insertion" || type.name === "deletion",
  );
  if (nestedMark) {
    const nestedAttrs = expectTrackedChangeMarkAttrs(nestedMark);
    const updatedMark = schema.mark(nestedMark.type.name, {
      ...nestedMark.attrs,
      _docxRevisionAncestors: [
        ancestor,
        ...(nestedAttrs._docxRevisionAncestors ?? []),
      ],
    });
    return node.mark(updatedMark.addToSet(node.marks));
  }
  if (trackedRunInlineAtomDisposition(node) === "outside-wrapper") {
    panic(
      `Inline atom ${JSON.stringify(node.type.name)} cannot occur in a tracked-run wrapper`,
    );
  }
  if (canCarryTrackedRunMark(node)) {
    return node.mark(mark.addToSet(node.marks));
  }
  return node;
};

/** The provenance attrs a structural marker of a pending suggestion carries. */
const suggestionProvenanceOf = ({
  suggestionId,
}: {
  suggestionId?: string;
}): { provenance: "suggested"; suggestionId: string } | Record<never, never> =>
  suggestionId === undefined ? {} : { provenance: "suggested", suggestionId };

/** A revision's info as the review surface reads it: a suggestion's says so. */
const suggestedRevisionInfo = <Info extends { suggestionId?: string }>(
  info: Info,
): Info | (Info & { provenance: "suggested" }) =>
  info.suggestionId === undefined ? info : { ...info, provenance: "suggested" };

/**
 * The mark a run's property changes ride. Changes that all belong to one
 * pending suggestion show as that suggestion, as tracked text does.
 */
const runPropertyChangeMark = (changes: readonly RunPropertyChange[]): Mark => {
  const suggestionIds = new Set(changes.map(({ info }) => info.suggestionId));
  const [suggestionId] = suggestionIds;
  return schema.mark("runPropertyChange", {
    changes: [...changes],
    ...(suggestionIds.size === 1 && suggestionId !== undefined
      ? { provenance: "suggested", suggestionId }
      : {}),
  });
};

/**
 * A content control, or a link holding a comment boundary, writes its comment
 * boundaries as nodes. Every comment boundary beside it does too, so a range
 * ending outside such an item still runs between two nodes.
 */
const keepsCommentBoundaryNodes = (item: ParagraphContent): boolean =>
  item.type === "inlineSdt" ||
  (item.type === "hyperlink" &&
    withInlineWrapperStacks(item.children).some(
      ({ content }) =>
        content.type === "commentRangeStart" ||
        content.type === "commentRangeEnd",
    ));

/**
 * Convert tracked change (insertion or deletion) content to PM nodes with
 * an insertion/deletion mark applied.
 */
type ConvertTrackedChangeOptions = {
  preserveParentBoundaryOwnership?: boolean;
  preserveSdtBoundaryOccurrences?: boolean;
};

function convertTrackedChange(
  change: Insertion | Deletion | MoveFrom | MoveTo,
  markType: "insertion" | "deletion",
  nextHyperlinkInstanceIndex: HyperlinkInstanceIndexAllocator,
  runScope: RunConversionScope,
  runFormattingResolvers: TrackedRunFormattingResolvers,
  styleResolver: StyleEngine | null | undefined,
  moveKind: "moveFrom" | "moveTo" | null,
  textBoxAnchors: ReadonlyMap<Shape, string> | undefined,
  wrappedBy: readonly InlineWrapperLayer[],
  openCommentIds: Set<number>,
  options: ConvertTrackedChangeOptions = {},
): PMNode[] {
  const nodes: PMNode[] = [];
  const preserveParentBoundaryOwnership =
    options.preserveParentBoundaryOwnership ?? true;
  const commentRangeBoundaries: TrackedCommentBoundary[] = [];
  const commentsOpenBeforeRevision = new Set(openCommentIds);
  const recordCommentBoundary = (
    type: TrackedCommentBoundary["type"],
    commentId: number,
    owner: TrackedCommentBoundary["owner"],
  ): void => {
    commentRangeBoundaries.push({
      type,
      commentId,
      owner: trackedCommentBoundaryOwner({
        boundaries: commentRangeBoundaries,
        type,
        commentId,
        fallback: owner,
      }),
    });
  };
  const getTrackedRunFormatting =
    markType === "deletion"
      ? runFormattingResolvers.historical
      : runFormattingResolvers.current;
  // A wrapper or move-range boundary the revision holds stays inside it:
  // lifting either out changes what accepting or rejecting the revision owns.
  // Comment boundaries remain marks over the projected content.
  //
  // The accumulation starts empty even when the revision itself sits inside a
  // wrapper: the caller marks what this returns, and `wrappedBy` reaches only
  // the leaves no caller can still see, those inside a content control.
  const stacked = withInlineWrapperStacks(change.content);
  let keepsBoundaryNodes = false;
  if (options.preserveSdtBoundaryOccurrences === undefined) {
    visitInlineContentSlotsInContent(change.content, ({ item }) => {
      if (keepsCommentBoundaryNodes(item)) {
        keepsBoundaryNodes = true;
      }
    });
  }
  const preserveBoundaryOccurrences =
    options.preserveSdtBoundaryOccurrences ?? keepsBoundaryNodes;
  const emptyRanges = planEmptyRanges(
    stacked.map(({ content }) => content),
    stacked.map(({ stack }) => stack),
  );
  for (const [index, { content: item, stack }] of stacked.entries()) {
    if (!isTrackedChangeWrapperChild(item)) {
      continue;
    }
    const itemNodes: PMNode[] = [];
    let commentsAlreadyApplied = false;
    const anchored = emptyRanges.anchorAt.get(index);
    if (anchored) {
      itemNodes.push(schema.node(RANGE_ANCHOR_NODE_NAME, anchored));
    } else if (emptyRanges.closedAt.has(index)) {
      continue;
    } else if (item.type === "commentRangeStart") {
      openCommentIds.add(item.id);
      if (preserveBoundaryOccurrences) {
        itemNodes.push(
          schema.node(COMMENT_RANGE_BOUNDARY_NODE_NAME, { marker: item }),
        );
        commentsAlreadyApplied = true;
      } else {
        recordCommentBoundary("start", item.id, "revision");
      }
    } else if (item.type === "commentRangeEnd") {
      openCommentIds.delete(item.id);
      if (preserveBoundaryOccurrences) {
        itemNodes.push(
          schema.node(COMMENT_RANGE_BOUNDARY_NODE_NAME, { marker: item }),
        );
        commentsAlreadyApplied = true;
      } else {
        recordCommentBoundary("end", item.id, "revision");
      }
    } else if (item.type === "commentReference") {
      itemNodes.push(schema.node("commentReference", { commentId: item.id }));
    } else if (item.type === "run") {
      itemNodes.push(
        ...convertRun(
          item,
          getTrackedRunFormatting(item.formatting),
          runScope,
          styleResolver,
          textBoxAnchors,
        ),
      );
    } else if (item.type === "hyperlink") {
      const currentHyperlinkIndex = nextHyperlinkInstanceIndex();
      itemNodes.push(
        ...convertHyperlink(item, {
          getInheritedRunFormatting: getTrackedRunFormatting,
          styleResolver,
          hyperlinkIndex: currentHyperlinkIndex,
          textBoxAnchors,
          runScope,
          openCommentIds,
        }),
      );
      commentsAlreadyApplied = true;
    } else if (item.type === "simpleField" || item.type === "complexField") {
      const fieldNode = convertField(item, {
        getInheritedRunFormatting: getTrackedRunFormatting,
        styleResolver,
        nextHyperlinkInstanceIndex,
        runScope,
        textBoxAnchors,
        openCommentIds,
      });
      if (fieldNode) {
        itemNodes.push(fieldNode);
      }
      commentsAlreadyApplied = true;
    } else if (item.type === "mathEquation") {
      const mathNode = convertMathEquation(item);
      if (mathNode) {
        itemNodes.push(mathNode);
      }
    } else if (
      item.type === "insertion" ||
      item.type === "deletion" ||
      item.type === "moveFrom" ||
      item.type === "moveTo"
    ) {
      const nestedMarkType =
        item.type === "insertion" || item.type === "moveTo"
          ? "insertion"
          : "deletion";
      const nestedMoveKind =
        item.type === "moveFrom" || item.type === "moveTo" ? item.type : null;
      itemNodes.push(
        ...convertTrackedChange(
          item,
          nestedMarkType,
          nextHyperlinkInstanceIndex,
          runScope,
          runFormattingResolvers,
          styleResolver,
          nestedMoveKind,
          textBoxAnchors,
          [...wrappedBy, ...stack],
          openCommentIds,
          {
            preserveParentBoundaryOwnership,
            preserveSdtBoundaryOccurrences: preserveBoundaryOccurrences,
          },
        ),
      );
      // The nested conversion applies comment ranges at each marker position.
      // Applying the parent's final open-range set to the returned nodes would
      // move a start inside the nested revision to the revision's first node.
      commentsAlreadyApplied = true;
    } else if (item.type === "inlineSdt") {
      // The control keeps its node where the author put it, inside the
      // revision. The node is not an inline atom, so the revision lands on the
      // leaves it holds; `withTrackedRunMark` below is what puts it there.
      const sdtNode = convertInlineSdt(
        item,
        nextHyperlinkInstanceIndex,
        runScope,
        getTrackedRunFormatting,
        runFormattingResolvers,
        styleResolver,
        textBoxAnchors,
        [...wrappedBy, ...stack],
        openCommentIds,
      );
      if (sdtNode) {
        itemNodes.push(sdtNode);
      }
      commentsAlreadyApplied = true;
    } else if (item.type === "bookmarkStart") {
      itemNodes.push(
        schema.node("bookmarkBoundary", bookmarkBoundaryAttrsFromMarker(item)),
      );
    } else if (item.type === "bookmarkEnd") {
      itemNodes.push(
        schema.node("bookmarkBoundary", bookmarkBoundaryAttrsFromMarker(item)),
      );
    } else if (
      item.type === "moveFromRangeStart" ||
      item.type === "moveFromRangeEnd" ||
      item.type === "moveToRangeStart" ||
      item.type === "moveToRangeEnd"
    ) {
      itemNodes.push(
        schema.node(MOVE_RANGE_BOUNDARY_NODE_NAME, { marker: item }),
      );
    } else if (item.type === "preservedInline") {
      itemNodes.push(preservedInlineNode(item));
    } else {
      const unsupported: never = item;
      panic(`Unsupported tracked-run content: ${JSON.stringify(unsupported)}`);
    }
    const wrappedNodes = withInlineWrapperMark(itemNodes, stack);
    nodes.push(
      ...(commentsAlreadyApplied
        ? wrappedNodes
        : applyCommentMarks(wrappedNodes, openCommentIds)),
    );
  }

  // Structural inline nodes reconstruct their own child sequence on save and
  // cannot place an adjacent positional marker in their parent. Preserve the
  // established projection for those nodes; plain tracked runs can record the
  // authored outer ownership exactly.
  if (preserveParentBoundaryOwnership) {
    for (const commentId of commentsOpenBeforeRevision) {
      recordCommentBoundary("start", commentId, "parent");
    }
  }
  const boundaryCommentIds = new Set(
    commentRangeBoundaries.map(({ commentId }) => commentId),
  );
  for (const commentId of boundaryCommentIds) {
    if (openCommentIds.has(commentId)) {
      recordCommentBoundary("end", commentId, "parent");
    }
  }

  // SAFETY: markType is "insertion" | "deletion", both registered in schema
  const mark = schema.marks[markType]!.create({
    revisionId: change.info.id,
    author: change.info.author,
    date: change.info.date ?? null,
    utcDate: change.info.utcDate?.value ?? null,
    initials: change.info.initials ?? null,
    // A revision of a pending suggestion shows as one, so the review surface
    // offers it as the suggestion it is.
    ...(change.info.suggestionId === undefined
      ? {}
      : { provenance: "suggested", suggestionId: change.info.suggestionId }),
    moveKind,
    _docxOuterWrapperCount: wrappedBy.length,
    _docxResolutionJoins: change.resolutionJoins ?? null,
    _docxCommentRangeBoundaries:
      commentRangeBoundaries.length > 0 ? commentRangeBoundaries : undefined,
    ...(markType === "deletion" ? { _historicalFormatting: true } : {}),
  });

  const ancestor: TrackedRevisionAncestor = {
    type: change.type,
    revisionId: change.info.id,
    author: change.info.author,
    ...(change.info.date ? { date: change.info.date } : {}),
    ...(change.info.utcDate ? { utcDate: change.info.utcDate.value } : {}),
    ...(change.info.initials ? { initials: change.info.initials } : {}),
    outerWrapperCount: wrappedBy.length,
    ...(change.resolutionJoins === undefined
      ? {}
      : { resolutionJoins: change.resolutionJoins }),
    // An outer revision of a pending suggestion stays that suggestion's when
    // a nested revision carries it.
    ...(change.info.suggestionId === undefined
      ? {}
      : { suggestionId: change.info.suggestionId }),
  };
  return nodes.map((node) => withTrackedRunMark(node, mark, ancestor));
}

/**
 * Convert ParagraphFormatting to ProseMirror paragraph attrs
 *
 * If a styleResolver is provided, resolves style-based formatting and merges
 * with inline formatting. Inline formatting takes precedence.
 */
type ParagraphFormattingProjection = {
  attrs: ParagraphAttrs;
  effectiveFrame: DeepReadonly<ParagraphFormatting["frame"]>;
};

function paragraphFormattingToAttrs(
  paragraph: Paragraph,
  styleResolver: StyleEngine | null,
  tableParagraphOverlay?: TableCellParagraphSpacingOverlay,
): ParagraphFormattingProjection {
  const formatting = paragraphFormattingWithAuthoredIndentation(paragraph);
  const styleId = formatting?.styleId;
  const styleName = styleId
    ? styleResolver?.getStyle(styleId)?.name
    : undefined;
  const tableOfContentsLevel = tableOfContentsStyleLevel({
    styleId,
    ...(styleName ? { styleName } : {}),
  });

  // Start with base attrs — only include defined values
  const attrs: ParagraphAttrs = {};

  if (paragraph.paraId) {
    attrs.paraId = paragraph.paraId;
  }
  if (paragraph.textId) {
    attrs.textId = paragraph.textId;
  }
  if (paragraph.reviewCarrier) {
    attrs.reviewCarrier = paragraph.reviewCarrier;
  }
  if (styleId) {
    attrs.styleId = styleId;
  }
  if (tableOfContentsLevel !== undefined) {
    attrs._tableOfContentsLevel = tableOfContentsLevel;
  }
  if (formatting?.numPr) {
    attrs.numPr = paragraphNumberingAttr(formatting.numPr);
  }
  if (formatting?.numPrFromStyle) {
    attrs.numPrFromStyle = paragraphNumberingAttr(formatting.numPrFromStyle);
  }
  // List rendering info from parsed numbering definitions
  if (paragraph.listRendering && formatting?.numPr?.kind !== "none") {
    Object.assign(
      attrs,
      CLEARED_LIST_RENDERING_ATTRS,
      listRenderingAttrPatch(paragraph.listRendering),
    );
  }
  // Store original inline formatting for lossless serialization round-trip
  if (formatting) {
    attrs._originalFormatting = formatting;
  }
  // Carry `w:pPrChange` (paragraph-property-change tracking) opaquely
  // through ProseMirror. Without this, every edit strips the entries
  // off the paragraph because nothing in PM's schema represents them.
  // Shallow-clone the array so the editor state owns its own
  // reference — mutating the Folio document later must not poke
  // through into PM attrs.
  if (paragraph.propertyChanges && paragraph.propertyChanges.length > 0) {
    attrs._propertyChanges = paragraph.propertyChanges.map(
      ({ previousFormatting, ...modelChange }) => {
        // A change of a pending suggestion shows as that suggestion.
        const change = {
          ...modelChange,
          info: suggestedRevisionInfo(modelChange.info),
        };
        // Attr and model carry the same union now; the numbering still crosses
        // through the codec, which is what keeps the two slots from trading
        // shapes the next time one of them moves.
        if (previousFormatting === undefined) {
          return change;
        }
        const { numPr, numPrFromStyle, ...rest } = previousFormatting;
        return {
          ...change,
          previousFormatting: {
            ...rest,
            ...(numPr === undefined
              ? {}
              : { numPr: paragraphNumberingAttr(numPr) }),
            ...(numPrFromStyle === undefined
              ? {}
              : { numPrFromStyle: paragraphNumberingAttr(numPrFromStyle) }),
          },
        };
      },
    );
  }
  // The attributes the authored `w:p` carried and the model has no field for.
  // The array instance is what `fromProseDoc` recognises on the way back: PM
  // copies attrs to both halves of a split, so the second half is holding this
  // very array and is told apart from a paragraph that authored its own.
  if (
    paragraph.preservedAttributes &&
    paragraph.preservedAttributes.length > 0
  ) {
    attrs._preservedAttributes = paragraph.preservedAttributes;
  }
  if (paragraph.pPrMark) {
    const { info, deletion } = paragraph.pPrMark;
    // Each record of the mark, its own and a later deletion beside an
    // insertion, shows as the suggestion it belongs to.
    attrs.pPrMark =
      info.suggestionId === undefined &&
      deletion?.info.suggestionId === undefined
        ? paragraph.pPrMark
        : {
            ...paragraph.pPrMark,
            info: suggestedRevisionInfo(info),
            ...(deletion === undefined
              ? {}
              : {
                  deletion: {
                    ...deletion,
                    info: suggestedRevisionInfo(deletion.info),
                  },
                }),
          };
  }
  if (paragraph.markPropertyChange !== undefined) {
    const change = paragraph.markPropertyChange;
    attrs._markPropertyChange = {
      ...change,
      info: suggestedRevisionInfo(change.info),
      ...(change.previousMarkRecords === undefined
        ? {}
        : {
            previousMarkRecords: change.previousMarkRecords.map(
              ({ kind, info }) => ({ kind, info: suggestedRevisionInfo(info) }),
            ),
          }),
    };
  }

  // Helper: assign a value only when defined
  const set = <K extends keyof ParagraphAttrs>(
    key: K,
    val: ParagraphAttrs[K] | undefined,
  ): void => {
    if (val !== undefined) {
      attrs[key] = val;
    }
  };

  // If we have a style resolver, resolve the style and get base properties.
  // Cell paragraphs (`tableParagraphOverlay` set) layer the enclosing table
  // style's modeled paragraph fields in between docDefaults and this
  // paragraph's own style chain — see resolveParagraphStyleInTable.
  let stylePpr: DeepReadonly<Paragraph["formatting"]> | undefined;
  if (styleResolver) {
    const cascade = paragraphStyleCascadeAttrs({
      styleId,
      formatting,
      styleResolver,
      tableParagraphOverlay,
      includeParagraphMarkRunProperties: tableOfContentsLevel === undefined,
    });
    stylePpr = cascade.stylePpr;
    Object.assign(attrs, cascade.attrs);
  } else {
    // No style resolver - use inline formatting only
    set("alignment", formatting?.alignment);
    set("spaceBefore", formatting?.spaceBefore);
    set("spaceAfter", formatting?.spaceAfter);
    set("lineSpacing", formatting?.lineSpacing);
    set("lineSpacingRule", formatting?.lineSpacingRule);
    set("lineSpacingExplicit", lineSpacingProvenanceFromSpacing(formatting));
    set("snapToGrid", formatting?.snapToGrid);
    set("spacingExplicit", formatting?.spacingExplicit);
    set("indentLeft", formatting?.indentLeft);
    set("indentRight", formatting?.indentRight);
    set("indentFirstLine", formatting?.indentFirstLine);
    set("hangingIndent", formatting?.hangingIndent);
    set("borders", formatting?.borders);
    set("shading", formatting?.shading);
    set("tabs", formatting?.tabs);
    set("kinsoku", formatting?.kinsoku);
    set("autoSpaceDE", formatting?.autoSpaceDE);
    set("autoSpaceDN", formatting?.autoSpaceDN);
    set("overflowPunctuation", formatting?.overflowPunctuation);
    set("suppressAutoHyphens", formatting?.suppressAutoHyphens);

    // Page break control
    set("pageBreakBefore", formatting?.pageBreakBefore);
    set("keepNext", formatting?.keepNext);
    set("keepLines", formatting?.keepLines);
    set("widowControl", formatting?.widowControl);
    set("runInWithNext", formatting?.runInWithNext);

    // Outline level
    set("outlineLevel", formatting?.outlineLevel);

    // Text direction — an imported `w:bidi` is an authoritative manual decision.
    set("direction", directionFromBidi(formatting?.bidi));

    // Default run properties (pPr/rPr)
    set(
      "defaultTextFormatting",
      stripParagraphMarkOnlyFormatting(
        resolveTextFormatting(formatting?.runProperties, styleResolver) ?? {},
      ),
    );
  }

  // The section record, by reference and whole: the break type is a field of
  // it, derived by `sectionBreakTypeOf` wherever a reader needs one.
  if (paragraph.sectionProperties) {
    attrs._sectionProperties = paragraph.sectionProperties;
  }
  if (paragraph.instructionContinues) {
    attrs._instructionContinues = true;
  }
  if (paragraph.renderedPageBreakBefore) {
    attrs.renderedPageBreakBefore = true;
  }

  const beforeAutospacing =
    formatting?.beforeAutospacing ?? stylePpr?.beforeAutospacing;
  const afterAutospacing =
    formatting?.afterAutospacing ?? stylePpr?.afterAutospacing;
  if (beforeAutospacing || afterAutospacing) {
    const base: NonNullable<ParagraphAttrs["_autospacingBase"]> = {};
    if (beforeAutospacing) {
      setAutospacingBaseValue(base, "before", attrs.spaceBefore);
    }
    if (afterAutospacing) {
      setAutospacingBaseValue(base, "after", attrs.spaceAfter);
    }
    attrs._autospacingBase = base;
  }

  return {
    attrs,
    effectiveFrame:
      formatting?.frame === undefined
        ? stylePpr?.frame
        : { ...stylePpr?.frame, ...formatting.frame },
  };
}

// ============================================================================
// TABLE CONVERSION
// ============================================================================

/**
 * A table style's (or one of its `w:tblStylePr` conditional regions')
 * contribution to cell formatting: cell properties, run defaults, and the
 * modeled paragraph overlay described on {@link TableCellParagraphSpacingOverlay}.
 */
type TableConditionalStyle = {
  tcPr?: DeepReadonly<TableCellFormatting>;
  trPr?: DeepReadonly<TableRowFormatting>;
  rPr?: DeepReadonly<TextFormatting>;
  pPr?: TableParagraphOverlay;
};

/**
 * Resolve table style conditional formatting
 */
function resolveTableStyleConditional(
  styleResolver: StyleEngine | null,
  tableStyleId: string | undefined,
  conditionType: string,
): TableConditionalStyle | undefined {
  if (!styleResolver || !tableStyleId) {
    return undefined;
  }

  const style = styleResolver.getStyle(tableStyleId);
  if (!style?.tblStylePr) {
    return undefined;
  }

  const conditional = style.tblStylePr.find((p) => p.type === conditionType);
  if (!conditional) {
    return undefined;
  }

  const runPropsFromPpr = conditional.pPr?.runProperties
    ? resolveRunFormattingWithoutDefaults(
        conditional.pPr.runProperties,
        styleResolver,
      )
    : undefined;
  const resolvedRpr = conditional.rPr
    ? resolveRunFormattingWithoutDefaults(conditional.rPr, styleResolver)
    : undefined;
  const mergedRunProps = mergeTextFormatting(runPropsFromPpr, resolvedRpr);
  const paragraphOverlay = extractTableParagraphOverlay(conditional.pPr);

  const result: TableConditionalStyle = {};
  if (conditional.tcPr) {
    result.tcPr = conditional.tcPr;
  }
  if (conditional.trPr) {
    result.trPr = conditional.trPr;
  }
  if (mergedRunProps) {
    result.rPr = mergedRunProps;
  }
  if (paragraphOverlay) {
    result.pPr = paragraphOverlay;
  }
  return result;
}

function resolveTableBaseStyle(
  styleResolver: StyleEngine | null,
  tableStyleId: string | undefined,
): TableConditionalStyle | undefined {
  if (!styleResolver || !tableStyleId) {
    return undefined;
  }

  const style = styleResolver.getStyle(tableStyleId);
  if (!style) {
    return undefined;
  }

  const runPropsFromPpr = style.pPr?.runProperties
    ? resolveRunFormattingWithoutDefaults(
        style.pPr.runProperties,
        styleResolver,
      )
    : undefined;
  const resolvedRpr = style.rPr
    ? resolveRunFormattingWithoutDefaults(style.rPr, styleResolver)
    : undefined;
  const mergedRunProps = mergeTextFormatting(runPropsFromPpr, resolvedRpr);
  const paragraphOverlay = extractTableParagraphOverlay(style.pPr);

  const result: TableConditionalStyle = {};
  if (style.tcPr) {
    result.tcPr = style.tcPr;
  }
  if (style.trPr) {
    result.trPr = style.trPr;
  }
  if (mergedRunProps) {
    result.rPr = mergedRunProps;
  }
  if (paragraphOverlay) {
    result.pPr = paragraphOverlay;
  }
  return result.tcPr || result.trPr || result.rPr || result.pPr
    ? result
    : undefined;
}

function mergeConditionalStyles(
  base?: TableConditionalStyle,
  override?: TableConditionalStyle,
): TableConditionalStyle | undefined {
  if (!base && !override) {
    return undefined;
  }
  if (!base) {
    return override;
  }
  if (!override) {
    return base;
  }

  const merged: TableConditionalStyle = {};

  const baseTcPr = base.tcPr;
  const overrideTcPr = override.tcPr;
  if (baseTcPr || overrideTcPr) {
    const tcPr: OwnRecord<TableCellFormatting> = {
      ...baseTcPr,
      ...overrideTcPr,
    };

    if (baseTcPr?.borders || overrideTcPr?.borders) {
      tcPr.borders = {
        ...baseTcPr?.borders,
        ...overrideTcPr?.borders,
      };
    }

    if (baseTcPr?.shading || overrideTcPr?.shading) {
      tcPr.shading = {
        ...baseTcPr?.shading,
        ...overrideTcPr?.shading,
      };
    }

    if (baseTcPr?.margins || overrideTcPr?.margins) {
      tcPr.margins = {
        ...baseTcPr?.margins,
        ...overrideTcPr?.margins,
      };
    }

    merged.tcPr = tcPr;
  }

  const trPr = mergeTableRowFormatting(base.trPr, override.trPr);
  if (trPr) merged.trPr = trPr;

  const mergedRPr = mergeTextFormatting(base.rPr, override.rPr);
  if (mergedRPr) {
    merged.rPr = mergedRPr;
  }

  // `override` (a more specific conditional region, e.g. firstRow) wins per
  // field over `base` (e.g. the table's wholeTable region or base style),
  // matching the tcPr/rPr merges above — see extractTableParagraphOverlay.
  const mergedPPr = mergeParagraphFormatting(base.pPr, override.pPr);
  if (mergedPPr) {
    merged.pPr = mergedPPr;
  }

  return merged;
}

function resolveTextFormatting(
  formatting: DeepReadonly<TextFormatting> | undefined,
  styleResolver: StyleEngine | null,
): DeepReadonly<TextFormatting> | undefined {
  if (!formatting) {
    return styleResolver?.resolveRunStyle(null);
  }
  if (!styleResolver) {
    return formatting;
  }

  const styleFormatting = styleResolver.resolveRunStyle(formatting.styleId);
  return mergeTextFormatting(styleFormatting, formatting);
}

/**
 * Convert a Table to a ProseMirror table node
 *
 * Handles column widths from w:tblGrid - if cell widths aren't specified,
 * we use the grid column widths to set cell widths. This ensures tables
 * preserve their layout when opened from DOCX files.
 */
type TableConversionContext = {
  overrideTableStyleFontSizeAndJustification: boolean;
  listRenderings: Map<string, ResolvedListRendering>;
  numbering: NumberingMap | undefined;
  theme: DeepReadonly<Theme> | null | undefined;
  nextTextBoxGroupId: () => string;
  /** Told when a paragraph puts the group id it drew on what it converts. */
  placedTextBoxGroup?: () => void;
  nextHyperlinkInstanceIndex: HyperlinkInstanceIndexAllocator;
  nextNoteReferenceOccurrenceId: () => string;
  pairedBookmarkIds: IdMembership;
  pageBreakRunSourceDescendants: PageBreakRunSourceDescendantIndex;
  /** Comments the story opens a range for, for the point-comment question. */
  storyRangedCommentIds: IdMembership;
  warnPageBreakProjection: PageBreakProjectionWarn;
  tableReviewGeometry: ToProseDocOptions["tableReviewGeometry"];
  /** Shares one mark instance per distinct run formatting across the conversion. */
  createMark: MarkFactory;
  /**
   * Comment ranges open at the walk's current position. A range is a story
   * fact, not a paragraph one: it opens in one paragraph and closes in another,
   * and every inline node between the two carries its mark. The walk visits the
   * story in document order, so the set the block walker carries is exactly the
   * set of ranges covering the node it is converting — the same way
   * `pairedBookmarkIds` answers for a boundary whose partner is elsewhere.
   */
  openCommentIds: Set<number>;
};

function convertTable(
  source: Table,
  styleResolver: StyleEngine | null,
  context: TableConversionContext,
): PMNode {
  const table =
    context.tableReviewGeometry === "physical"
      ? tableWithPhysicalColumns(source)
      : source;
  // Calculate rowSpan values from vMerge
  const rowSpanMap = calculateRowSpans(table);

  // Get column widths from table grid
  const columnWidths = table.columnWidths;

  // Calculate total width from columnWidths if available (for percentage calculation)
  const totalWidth = columnWidths?.reduce((sum, w) => sum + w, 0) ?? 0;

  // Get the table style's conditional formatting
  const tableStyleId = table.formatting?.styleId;
  // Resolve table borders through inline style, table style, then default table style.
  // A `w:tblStyle` naming a style the part does not define is treated as
  // absent, so the default table style applies (ECMA-376 §17.7.6).
  const tableStyle = tableStyleId
    ? styleResolver?.getStyle(tableStyleId)
    : undefined;
  const fallbackTableStyle = tableStyle
    ? undefined
    : styleResolver?.getDefaultTableStyle();
  // `attrs.look` keeps what the author wrote; every read of a flag goes through
  // the resolver, so a table that states its look only as `w:val` — anything
  // older than the attribute form — gets its banding and its header row.
  const look = resolveTableLook(
    table.formatting?.look ??
      tableStyle?.tblPr?.look ??
      fallbackTableStyle?.tblPr?.look,
  );
  const conditionalTableStyleId =
    tableStyle?.styleId ?? fallbackTableStyle?.styleId;
  const resolvedTableBorders =
    table.formatting?.borders ??
    tableStyle?.tblPr?.borders ??
    fallbackTableStyle?.tblPr?.borders;
  const fallbackTableIndent = fallbackTableStyle?.tblPr?.indent;
  // TableNormal's zero is Word's unindented default: keep it absent so a save
  // does not turn an inherited default into direct formatting. Direct and
  // explicit-style zero remain authored.
  const resolvedTableIndent =
    table.formatting?.indent ??
    tableStyle?.tblPr?.indent ??
    (fallbackTableIndent?.value === 0 ? undefined : fallbackTableIndent);
  const resolvedTableJustification =
    tableStyle?.tblPr?.justification ??
    fallbackTableStyle?.tblPr?.justification;
  const resolvedTableBidi =
    table.formatting?.bidi ??
    tableStyle?.tblPr?.bidi ??
    fallbackTableStyle?.tblPr?.bidi;

  // Resolve default cell margins through the same table-style cascade.
  const tableCellMargins =
    table.formatting?.cellMargins ??
    tableStyle?.tblPr?.cellMargins ??
    fallbackTableStyle?.tblPr?.cellMargins;
  const cellMarginsAttr =
    tableCellMargins === undefined
      ? undefined
      : cellMarginsToAttrs(tableCellMargins);

  const attrs: TableAttrs = {};
  if (table.formatting?.styleId) {
    attrs.styleId = table.formatting.styleId;
  }
  if (table.formatting?.width?.value !== undefined) {
    attrs.width = table.formatting.width.value;
  }
  if (table.formatting?.width?.type) {
    attrs.widthType = table.formatting.width.type;
  }
  if (table.formatting?.justification) {
    attrs.justification = table.formatting.justification;
  }
  if (columnWidths) {
    attrs.columnWidths = columnWidths;
    if (table.omittedColumnWidthIndices !== undefined)
      attrs._omittedColumnWidths = {
        columnCount: columnWidths.length,
        indices: table.omittedColumnWidthIndices,
      };
  }
  if (table.formatting?.floating) {
    attrs.floating = table.formatting.floating;
  }
  if (cellMarginsAttr) {
    attrs.cellMargins = cellMarginsAttr;
    attrs._resolvedCellMargins = cellMarginsAttr;
  }
  if (table.formatting?.look) {
    attrs.look = table.formatting.look;
  }
  if (table.formatting?.borders) {
    attrs.borders = table.formatting.borders;
  }
  if (resolvedTableIndent) {
    attrs._resolvedIndent = resolvedTableIndent;
  }
  if (resolvedTableJustification) {
    attrs._resolvedJustification = resolvedTableJustification;
  }
  if (resolvedTableBidi !== undefined) {
    attrs._resolvedBidi = resolvedTableBidi;
  }
  // Always set on import, even when the table had no `w:tblPr`: this attr is
  // also what tells `convertPMTable` the table came from a document, and a
  // table that arrived without table borders must not acquire them from a
  // bordered cell on the way back out.
  attrs._originalFormatting = table.formatting ?? {};
  // Carry `w:tblPrChange` opaquely through PM (same rationale as the
  // paragraph `_propertyChanges` attr) so edits don't strip the tracked
  // property-change history and accept/reject can resolve it.
  if (table.propertyChanges && table.propertyChanges.length > 0) {
    attrs.tblPrChange = [...table.propertyChanges];
  }
  // Bookmark markers the `w:tbl` held beside its rows. The editor has no node
  // that can stand between two rows, so they ride the table's own attrs by
  // reference, exactly as the row's attribute remainder does.
  if (table.bookmarks && table.bookmarks.length > 0) {
    attrs._bookmarks = table.bookmarks;
  }
  // The markup the table carried beside its rows, by identity: the save leg
  // puts it back between the same two rows, and `fromProseDoc` gives it to the
  // table it was authored on and to no copy of it.
  if (hasSinkChildren(table.preserved)) {
    attrs._preserved = table.preserved;
  }
  if (table.carrierStack?.length) attrs.carrierStack = table.carrierStack;

  const conditionalStyles: {
    wholeTable?: TableConditionalStyle;
    firstRow?: TableConditionalStyle;
    lastRow?: TableConditionalStyle;
    firstCol?: TableConditionalStyle;
    lastCol?: TableConditionalStyle;
    band1Horz?: TableConditionalStyle;
    band2Horz?: TableConditionalStyle;
    band1Vert?: TableConditionalStyle;
    band2Vert?: TableConditionalStyle;
    nwCell?: TableConditionalStyle;
    neCell?: TableConditionalStyle;
    swCell?: TableConditionalStyle;
    seCell?: TableConditionalStyle;
  } = {};
  const setCS = (key: keyof typeof conditionalStyles, type: string): void => {
    const val = resolveTableStyleConditional(
      styleResolver,
      conditionalTableStyleId,
      type,
    );
    if (val) {
      conditionalStyles[key] = val;
    }
  };
  setCS("wholeTable", "wholeTable");
  const wholeTableStyle = mergeConditionalStyles(
    resolveTableBaseStyle(styleResolver, conditionalTableStyleId),
    conditionalStyles.wholeTable,
  );
  if (wholeTableStyle) {
    conditionalStyles.wholeTable = wholeTableStyle;
  }
  setCS("firstRow", "firstRow");
  setCS("lastRow", "lastRow");
  setCS("firstCol", "firstCol");
  setCS("lastCol", "lastCol");
  setCS("band1Horz", "band1Horz");
  setCS("band2Horz", "band2Horz");
  setCS("band1Vert", "band1Vert");
  setCS("band2Vert", "band2Vert");
  setCS("nwCell", "nwCell");
  setCS("neCell", "neCell");
  setCS("swCell", "swCell");
  setCS("seCell", "seCell");

  const totalRows = table.rows.length;
  const headerRows = tableStyleHeaderRows({
    look,
    totalRows,
    repeats: (index) => table.rows[index]?.formatting?.header === true,
  });
  const gridColumnCount = columnWidths?.length ?? 0;
  const totalColumns =
    gridColumnCount > 0 ? gridColumnCount : countTableColumns(table.rows);
  // A cell-less row spans the grid, so it can be the widest row of all.
  const mapWidth = table.rows.some((row) => row.cells.length === 0)
    ? Math.max(countTableColumns(table.rows), totalColumns)
    : countTableColumns(table.rows);
  const rowTableBordersByRow = table.rows.map((row) => {
    const exceptions = row.tablePropertyExceptions;
    return exceptions?.borders === undefined
      ? resolvedTableBorders
      : { ...resolvedTableBorders, ...exceptions.borders };
  });
  const rows = table.rows.map((row, rowIndex) => {
    passPreservedCommentRanges(
      table.preserved,
      { at: rowIndex, childCount: table.rows.length },
      context.openCommentIds,
    );
    // Conditional formatting flag: firstRow in tblLook means "apply first-row styling"
    const isFirstRowStyled = rowIndex === 0 && look.firstRow;
    let rowConditionalStyle: TableConditionalStyle | undefined;
    for (const region of tableRowStyleRegions({
      look,
      rowIndex,
      totalRows,
      headerRows,
      rowConditionalFormat: row.formatting?.conditionalFormat,
    })) {
      rowConditionalStyle = mergeConditionalStyles(
        rowConditionalStyle,
        conditionalStyles[region],
      );
    }
    // The table properties this row restates in `w:tblPrEx` stand
    // in for the table's own for its cells, side by side: an edge or margin
    // the exception leaves out keeps the table's.
    const exceptions = row.tablePropertyExceptions;
    const rowTableBorders = rowTableBordersByRow[rowIndex];
    const rowCellMargins = rowExceptionCellMargins(
      cellMarginsAttr,
      exceptions?.cellMargins,
    );

    return convertTableRow(
      row,
      styleResolver,
      context,
      isFirstRowStyled,
      columnWidths,
      totalWidth,
      conditionalStyles,
      headerRows,
      look,
      rowTableBorders,
      rowIndex,
      totalRows,
      totalColumns,
      mapWidth,
      rowSpanMap,
      rowCellMargins,
      rowConditionalStyle?.trPr,
      table.rows,
      rowTableBordersByRow,
    );
  });
  passPreservedCommentRanges(
    table.preserved,
    { at: table.rows.length, childCount: table.rows.length },
    context.openCommentIds,
  );

  return schema.node("table", attrs, rows);
}

/**
 * A comment range that closes between a table's rows, or a row's cells, ends
 * there: the comment's mark covers the cells before the marker and none after
 * it. The marker itself stays positioned markup and is written back where it
 * stood, so the conversion back writes no end of its own for the range.
 */
function passPreservedCommentRanges(
  preserved: PreservedMarkup | undefined,
  gap: { at: number; childCount: number },
  openCommentIds: Set<number>,
): void {
  for (const marker of preservedCommentRangeMarkersAt(
    preserved?.children,
    gap,
  )) {
    if (marker.type === "commentRangeStart") openCommentIds.add(marker.id);
    else openCommentIds.delete(marker.id);
  }
}

function countTableColumns(rows: TableRow[]): number {
  let maxColumns = 0;
  for (const row of rows) {
    let rowColumns = row.formatting?.gridBefore ?? 0;
    for (const cell of row.cells) {
      rowColumns += gridSpanInColumns(cell.formatting?.gridSpan);
    }
    rowColumns += row.formatting?.gridAfter ?? 0;
    maxColumns = Math.max(maxColumns, rowColumns);
  }
  return maxColumns;
}

type OmittedGridSlot = NonNullable<TableCellAttrs["_omittedGridSlot"]>;

function createOmittedGridSlotCell({
  colspan,
  slot,
  columnWidths,
  totalWidth,
  startColumn,
}: {
  colspan: number;
  slot: OmittedGridSlot;
  columnWidths: number[] | undefined;
  totalWidth: number | undefined;
  startColumn: number;
}): PMNode {
  const attrs: TableCellAttrs = { colspan, rowspan: 1, _omittedGridSlot: slot };
  if (columnWidths && totalWidth && totalWidth > 0) {
    const slotWidth = columnWidths
      .slice(startColumn, startColumn + colspan)
      .reduce((sum, width) => sum + width, 0);
    attrs.width = Math.round((slotWidth / totalWidth) * 100);
    attrs.widthType = "pct";
  }
  return schema.node("tableCell", attrs, [schema.node("paragraph")]);
}

/**
 * Convert a TableRow to a ProseMirror table row node
 */
function convertTableRow(
  row: TableRow,
  styleResolver: StyleEngine | null,
  context: TableConversionContext,
  isHeaderRow: boolean,
  columnWidths?: number[],
  totalWidth?: number,
  conditionalStyles?: {
    wholeTable?: TableConditionalStyle;
    firstRow?: TableConditionalStyle;
    lastRow?: TableConditionalStyle;
    firstCol?: TableConditionalStyle;
    lastCol?: TableConditionalStyle;
    band1Horz?: TableConditionalStyle;
    band2Horz?: TableConditionalStyle;
    band1Vert?: TableConditionalStyle;
    band2Vert?: TableConditionalStyle;
    nwCell?: TableConditionalStyle;
    neCell?: TableConditionalStyle;
    swCell?: TableConditionalStyle;
    seCell?: TableConditionalStyle;
  },
  headerRows = 0,
  tableLook?: ResolvedTableLook,
  tableBorders?: DeepReadonly<TableBorders>,
  rowIndex?: number,
  totalRows?: number,
  totalColumns?: number,
  mapWidth?: number,
  rowSpanMap?: Map<string, RowSpanInfo>,
  defaultCellMargins?: TableCellMarginsAttrs,
  resolvedRow?: DeepReadonly<TableRowFormatting>,
  tableRows?: readonly TableRow[],
  rowTableBordersByRow?: readonly (DeepReadonly<TableBorders> | undefined)[],
): PMNode {
  const resolvedHeader = resolvedRow?.header;
  const resolvedJustification = resolvedRow?.justification;
  const attrsWithoutStructuralChange: Omit<TableRowAttrs, "trIns" | "trDel"> = {
    // isHeader controls header row REPETITION on page breaks.
    // Direct w:tblHeader (including an explicit off) wins; otherwise inherit
    // w:tblHeader from the table style's applicable row properties.
    // tblLook/firstRow alone is purely conditional formatting (ECMA-376 §17.7.6.1).
    isHeader: row.formatting?.header ?? resolvedHeader ?? false,
  };
  if (resolvedHeader !== undefined) {
    attrsWithoutStructuralChange._resolvedHeader = resolvedHeader;
  }
  if (
    resolvedRow?.height &&
    resolvedRow.height.value > 0 &&
    !row.formatting?.preserved?.children?.some(({ xml }) =>
      capturesDeclaredChild(xml, "trHeight"),
    )
  ) {
    attrsWithoutStructuralChange._resolvedHeight = resolvedRow.height.value;
    if (resolvedRow.heightRule) {
      attrsWithoutStructuralChange._resolvedHeightRule = resolvedRow.heightRule;
    }
  }
  if (row.formatting?.height?.value !== undefined) {
    attrsWithoutStructuralChange.height = row.formatting.height.value;
  }
  if (row.formatting?.heightRule) {
    attrsWithoutStructuralChange.heightRule = row.formatting.heightRule;
  }
  if (row.formatting?.hidden !== undefined) {
    attrsWithoutStructuralChange.hidden = row.formatting.hidden;
  }
  if (resolvedJustification) {
    attrsWithoutStructuralChange._resolvedJustification = resolvedJustification;
  }
  if (row.formatting) {
    attrsWithoutStructuralChange._originalFormatting = row.formatting;
  }
  // The table properties the row overrides, and their revision: the editor
  // surfaces neither, so both ride the row node whole.
  if (row.tablePropertyExceptions) {
    attrsWithoutStructuralChange._tablePropertyExceptions =
      row.tablePropertyExceptions;
  }
  if (
    row.tablePropertyExceptionChanges &&
    row.tablePropertyExceptionChanges.length > 0
  ) {
    attrsWithoutStructuralChange.tblPrExChange = [
      ...row.tablePropertyExceptionChanges,
    ];
  }
  // Carry `w:trPrChange` opaquely through PM for round-trip + accept/reject.
  if (row.propertyChanges && row.propertyChanges.length > 0) {
    attrsWithoutStructuralChange.trPrChange = [...row.propertyChanges];
  }
  // The row's attribute remainder, carried by identity for the reason the
  // paragraph's is.
  if (row.preservedAttributes && row.preservedAttributes.length > 0) {
    attrsWithoutStructuralChange._preservedAttributes = row.preservedAttributes;
  }
  // Bookmark markers the `w:tr` held beside its cells — a bookmark that
  // selects whole rows. Carried by identity for the same reason.
  if (row.bookmarks && row.bookmarks.length > 0) {
    attrsWithoutStructuralChange._bookmarks = row.bookmarks;
  }
  if (row.moveRangeMarkers?.length)
    attrsWithoutStructuralChange._moveRangeMarkers = row.moveRangeMarkers;
  // The row-level content controls this row sits inside. They ride the row so
  // that splitting or moving it keeps it inside its control; the save groups
  // consecutive rows that name the same one back into a single wrapper.
  if (row.contentControls && row.contentControls.length > 0) {
    attrsWithoutStructuralChange.contentControls = row.contentControls;
  }
  if (row.carrierStack?.length)
    attrsWithoutStructuralChange.carrierStack = row.carrierStack;
  // The row's child sink, carried by identity for the reason the table's is.
  if (hasSinkChildren(row.preserved)) {
    attrsWithoutStructuralChange._preserved = row.preserved;
  }
  let attrs: TableRowAttrs = attrsWithoutStructuralChange;
  const rowStructuralChange = row.structuralChange;
  if (rowStructuralChange) {
    const revision = {
      revisionId: rowStructuralChange.info.id,
      author: rowStructuralChange.info.author,
      date: rowStructuralChange.info.date ?? null,
      ...(rowStructuralChange.info.utcDate
        ? { utcDate: rowStructuralChange.info.utcDate.value }
        : {}),
      ...(rowStructuralChange.info.initials
        ? { initials: rowStructuralChange.info.initials }
        : {}),
      ...suggestionProvenanceOf(rowStructuralChange.info),
    };
    switch (rowStructuralChange.type) {
      case "tableRowInsertion":
        attrs = { ...attrsWithoutStructuralChange, trIns: revision };
        break;
      case "tableRowDeletion":
        attrs = { ...attrsWithoutStructuralChange, trDel: revision };
        break;
      default:
        rowStructuralChange.type satisfies never;
        panic(
          `Unsupported table row structural change: ${JSON.stringify(rowStructuralChange)}`,
        );
    }
  }

  const numCells = row.cells.length;
  const gridBefore = row.formatting?.gridBefore ?? 0;
  const gridAfter = row.formatting?.gridAfter ?? 0;
  const isFirstRow = rowIndex === 0;
  const isLastRow = rowIndex === (totalRows ?? 1) - 1;
  const rowCnf = row.formatting?.conditionalFormat;
  const totalCols =
    totalColumns != null && totalColumns > 0
      ? totalColumns
      : Math.max(numCells, 1);

  // A literal `<w:tr/>` from a non-Word producer parses with zero cells. Its
  // positions are as absent as omitted ones: they render as filler cells,
  // which keep PM's `(tableCell | tableHeader)+` row valid and save as
  // nothing, so the row is written back without a cell it never had.
  const effectiveCells: readonly TableCell[] = row.cells;

  // Track column index for mapping to columnWidths (accounting for colspan)
  let colIndex = gridBefore;
  const cells: PMNode[] = [];
  if (gridBefore > 0) {
    cells.push(
      createOmittedGridSlotCell({
        colspan: gridBefore,
        slot: "before",
        columnWidths,
        totalWidth,
        startColumn: 0,
      }),
    );
  }

  for (const [cellIndex, cellIndex_item] of effectiveCells.entries()) {
    passPreservedCommentRanges(
      row.preserved,
      { at: cellIndex, childCount: effectiveCells.length },
      context.openCommentIds,
    );
    const cell = cellIndex_item;
    const colspan = gridSpanInColumns(cell.formatting?.gridSpan);

    // Check if this cell should be skipped (it's a vMerge continue cell)
    const rowSpanKey = `${rowIndex ?? 0}-${colIndex}`;
    const rowSpanInfo = rowSpanMap?.get(rowSpanKey);
    const shouldSkip = rowSpanInfo?.skip ?? false;
    const calculatedRowSpan = rowSpanInfo?.rowSpan ?? 1;
    const preserveVMergeRestart = rowSpanInfo?.preserveVMergeRestart ?? false;

    // Calculate the width for this cell from columnWidths if cell doesn't have own width
    let gridWidth: number | undefined;
    if (columnWidths && totalWidth && totalWidth > 0) {
      // Sum widths for all columns this cell spans
      let cellWidthTwips = 0;
      for (let i = 0; i < colspan && colIndex + i < columnWidths.length; i++) {
        cellWidthTwips += columnWidths[colIndex + i] ?? 0;
      }
      // Convert to percentage of total table width
      gridWidth = Math.round((cellWidthTwips / totalWidth) * 100);
    }
    colIndex += colspan;

    // Skip cells that are part of a vertical merge (vMerge="continue")
    if (shouldSkip) {
      continue;
    }

    // Determine cell position for table border application
    const isFirstCol = colIndex - colspan === 0;
    const isLastCol = colIndex === totalCols;
    // The table style's regions for this cell, lowest precedence first.
    let cellConditionalStyle: TableConditionalStyle | undefined;
    for (const region of tableCellStyleRegions({
      look: tableLook ?? resolveTableLook(undefined),
      rowIndex: rowIndex ?? 0,
      totalRows: totalRows ?? 1,
      headerRows,
      column: colIndex - colspan,
      colspan,
      totalColumns: totalCols,
      rowConditionalFormat: rowCnf,
      cellConditionalFormat: cell.formatting?.conditionalFormat,
    })) {
      cellConditionalStyle = mergeConditionalStyles(
        cellConditionalStyle,
        conditionalStyles?.[region],
      );
    }

    const continuationCells = rowSpanInfo?.continuationCells;
    const cellColumnStart = colIndex - colspan;
    let vMergeContinuationRowBorders:
      (DeepReadonly<TableCellBorders> | undefined)[] | undefined;
    if (continuationCells && continuationCells.length > 0) {
      vMergeContinuationRowBorders = [];
      for (
        let continuationIndex = 0;
        continuationIndex < continuationCells.length;
        continuationIndex++
      ) {
        const continuationCell = continuationCells[continuationIndex]!;
        const memberRowIndex = (rowIndex ?? 0) + 1 + continuationIndex;
        const memberRowCnf =
          tableRows?.[memberRowIndex]?.formatting?.conditionalFormat;
        let memberConditionalStyle: TableConditionalStyle | undefined;
        for (const region of tableCellStyleRegions({
          look: tableLook ?? resolveTableLook(undefined),
          rowIndex: memberRowIndex,
          totalRows: totalRows ?? 1,
          headerRows,
          column: cellColumnStart,
          colspan,
          totalColumns: totalCols,
          rowConditionalFormat: memberRowCnf,
          cellConditionalFormat: continuationCell.formatting?.conditionalFormat,
        })) {
          memberConditionalStyle = mergeConditionalStyles(
            memberConditionalStyle,
            conditionalStyles?.[region],
          );
        }
        vMergeContinuationRowBorders.push(
          resolveEffectiveTableCellFormatting({
            directFormatting: continuationCell.formatting,
            styleFormatting: memberConditionalStyle?.tcPr,
            wholeTableStyleFormatting: conditionalStyles?.wholeTable?.tcPr,
            tableBorders:
              rowTableBordersByRow?.[memberRowIndex] ?? tableBorders,
            position: {
              isFirstRow: memberRowIndex === 0,
              isLastRow: memberRowIndex === (totalRows ?? 1) - 1,
              isFirstColumn: isFirstCol,
              isLastColumn: isLastCol,
            },
            gridWidthPercent: undefined,
            defaultMargins: undefined,
            theme: context.theme,
          }).borders,
        );
      }
    }

    cells.push(
      convertTableCell({
        cell,
        styleResolver,
        context,
        isHeader: isHeaderRow,
        gridWidthPercent: gridWidth,
        conditionalStyle: cellConditionalStyle,
        wholeTableStyle: conditionalStyles?.wholeTable,
        tableBorders,
        position: {
          isFirstRow,
          isLastRow,
          isFirstColumn: isFirstCol,
          isLastColumn: isLastCol,
        },
        calculatedRowSpan,
        preserveVMergeRestart,
        vMergeContinuationCells: continuationCells,
        vMergeContinuationRowBorders,
        defaultCellMargins,
      }),
    );
  }
  passPreservedCommentRanges(
    row.preserved,
    { at: effectiveCells.length, childCount: effectiveCells.length },
    context.openCommentIds,
  );

  // A row may simply stop short of the table's width, with no `w:gridAfter` to
  // say so. Those positions are as absent as declared ones, and the table map
  // needs them filled: left empty, any edit to the table would add real cells.
  // A cell-less row of a table with no width still needs one filler.
  const omittedAfter = Math.max(
    gridAfter,
    (mapWidth ?? 0) - colIndex,
    cells.length === 0 ? 1 : 0,
  );
  if (omittedAfter > 0) {
    cells.push(
      createOmittedGridSlotCell({
        colspan: omittedAfter,
        slot: "after",
        columnWidths,
        totalWidth,
        startColumn: colIndex,
      }),
    );
  }

  return schema.node("tableRow", attrs, cells);
}

type ConvertTableCellOptions = {
  cell: TableCell;
  styleResolver: StyleEngine | null;
  context: TableConversionContext;
  isHeader: boolean;
  gridWidthPercent: number | undefined;
  conditionalStyle: TableConditionalStyle | undefined;
  wholeTableStyle: TableConditionalStyle | undefined;
  tableBorders: DeepReadonly<TableBorders> | undefined;
  position: TableCellPosition;
  calculatedRowSpan: number | undefined;
  preserveVMergeRestart: boolean | undefined;
  vMergeContinuationCells: TableCell[] | undefined;
  vMergeContinuationRowBorders?:
    readonly (DeepReadonly<TableCellBorders> | undefined)[] | undefined;
  defaultCellMargins: TableCellMarginsAttrs | undefined;
};

/**
 * Convert a TableCell to a ProseMirror table cell node
 */
function convertTableCell({
  cell,
  styleResolver,
  context,
  isHeader,
  gridWidthPercent,
  conditionalStyle,
  wholeTableStyle,
  tableBorders,
  position,
  calculatedRowSpan,
  preserveVMergeRestart,
  vMergeContinuationCells,
  vMergeContinuationRowBorders,
  defaultCellMargins,
}: ConvertTableCellOptions): PMNode {
  const formatting = cell.formatting;

  // Use the pre-calculated rowSpan from vMerge analysis
  const rowspan = calculatedRowSpan ?? 1;
  const effectiveFormatting = resolveEffectiveTableCellFormatting({
    directFormatting: formatting,
    styleFormatting: conditionalStyle?.tcPr,
    wholeTableStyleFormatting: wholeTableStyle?.tcPr,
    tableBorders,
    position,
    gridWidthPercent,
    defaultMargins: defaultCellMargins,
    theme: context.theme,
  });

  const attrs: TableCellAttrs = {
    colspan: gridSpanInColumns(formatting?.gridSpan),
    rowspan,
  };
  if (cell.id !== undefined) {
    attrs._docxCellId = cell.id;
  }
  if (effectiveFormatting.width.type === "value") {
    attrs.width = effectiveFormatting.width.value;
    if (effectiveFormatting.width.widthType) {
      attrs.widthType = effectiveFormatting.width.widthType;
    }
    // Only a `w:tcW` the cell wrote itself; the grid's width renders the cell
    // but is not a preferred width the save may hand back to it.
    if (effectiveFormatting.width.source === "direct") {
      attrs._authoredWidth = {
        value: effectiveFormatting.width.value,
        type: effectiveFormatting.width.widthType,
      };
    }
  }
  if (effectiveFormatting.verticalAlign) {
    attrs.verticalAlign = effectiveFormatting.verticalAlign;
    attrs._resolvedVerticalAlign = effectiveFormatting.verticalAlign;
  }
  if (effectiveFormatting.background.type === "color") {
    attrs.backgroundColor = effectiveFormatting.background.rgb;
    attrs._resolvedBackgroundColor = effectiveFormatting.background.rgb;
  }
  if (formatting?.textDirection) {
    attrs.textDirection = formatting.textDirection;
  }
  if (formatting?.noWrap !== undefined) {
    attrs.noWrap = formatting.noWrap;
  }
  const hideMark = formatting?.hideMark ?? conditionalStyle?.tcPr?.hideMark;
  if (hideMark !== undefined) {
    attrs.hideMark = hideMark;
  }
  if (effectiveFormatting.borders) {
    attrs.borders = effectiveFormatting.borders;
    attrs._resolvedBorders = effectiveFormatting.borders;
  }
  if (effectiveFormatting.margins) {
    attrs.margins = effectiveFormatting.margins;
    attrs._resolvedMargins = effectiveFormatting.margins;
  }
  // An absent cell property set is still an authored baseline. Resolved
  // table borders and margins must remain inherited on conversion back.
  attrs._originalFormatting = formatting ?? {};
  // Carry `w:tcPrChange` opaquely through PM for round-trip + accept/reject.
  if (cell.propertyChanges && cell.propertyChanges.length > 0) {
    attrs.tcPrChange = [...cell.propertyChanges];
  }
  // The cell-level content controls this cell sits inside; see the row's.
  if (cell.contentControls && cell.contentControls.length > 0) {
    attrs.contentControls = cell.contentControls;
  }
  if (cell.carrierStack?.length) attrs.carrierStack = cell.carrierStack;
  const cellStructuralChange = cell.structuralChange;
  if (cellStructuralChange) {
    const info = {
      revisionId: cellStructuralChange.info.id,
      author: cellStructuralChange.info.author,
      date: cellStructuralChange.info.date ?? null,
      ...(cellStructuralChange.info.utcDate
        ? { utcDate: cellStructuralChange.info.utcDate.value }
        : {}),
      ...(cellStructuralChange.info.initials
        ? { initials: cellStructuralChange.info.initials }
        : {}),
    };
    const suggestion = suggestionProvenanceOf(cellStructuralChange.info);
    switch (cellStructuralChange.type) {
      case "tableCellInsertion":
        attrs.cellMarker = { kind: "ins", info: { ...info, ...suggestion } };
        break;
      case "tableCellDeletion":
        attrs.cellMarker = { kind: "del", info: { ...info, ...suggestion } };
        break;
      case "tableCellMerge":
        attrs.cellMarker = {
          kind: "merge",
          info,
          ...(cellStructuralChange.verticalMerge !== undefined
            ? { verticalMerge: cellStructuralChange.verticalMerge }
            : {}),
          ...(cellStructuralChange.verticalMergeOriginal !== undefined
            ? {
                verticalMergeOriginal:
                  cellStructuralChange.verticalMergeOriginal,
              }
            : {}),
        };
        break;
      default: {
        const unsupported: never = cellStructuralChange;
        panic(
          `Unsupported table cell structural change: ${JSON.stringify(unsupported)}`,
        );
      }
    }
  }
  if (preserveVMergeRestart) {
    attrs._preserveVMergeRestart = true;
  }
  if (vMergeContinuationCells && vMergeContinuationCells.length > 0) {
    attrs._docxVMergeContinuationCells =
      transportTableCellsWithParagraphPropertySources(vMergeContinuationCells);
  }

  const tableParagraphOverlay = cellParagraphOverlay(
    conditionalStyle?.pPr,
    context.overrideTableStyleFontSizeAndJustification,
  );
  const convertCellBlocks = (blocks: BlockContent[]): PMNode[] => {
    const nodes: PMNode[] = [];
    for (const block of blocks) {
      switch (block.type) {
        case "paragraph":
          nodes.push(
            ...convertParagraphWithTextBoxes(block, styleResolver, {
              textBoxGroupId: context.nextTextBoxGroupId(),
              context,
              ...(conditionalStyle?.rPr !== undefined
                ? { extraRunFormatting: conditionalStyle.rPr }
                : {}),
              ...(tableParagraphOverlay !== undefined
                ? { tableParagraphOverlay }
                : {}),
            }),
          );
          break;
        case "table":
          nodes.push(convertTable(block, styleResolver, context));
          break;
        case "blockSdt":
          nodes.push(convertBlockSdt(block, convertCellBlocks));
          break;
        case "blockCustomXml":
          nodes.push(convertBlockCustomXml(block, convertCellBlocks));
          break;
        case "preservedBlock":
          nodes.push(convertPreservedBlock(block));
          break;
        case "bookmarkStart":
        case "bookmarkEnd":
          nodes.push(convertBlockBookmarkBoundary(block));
          break;
        case "commentRangeStart":
        case "commentRangeEnd":
          nodes.push(
            convertBlockCommentRangeBoundary(block, context.openCommentIds),
          );
          break;
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          nodes.push(convertBlockMoveRangeBoundary(block));
          break;
        default: {
          const unsupported: never = block;
          panic(
            `Unsupported table cell content: ${JSON.stringify(unsupported)}`,
          );
        }
      }
    }
    return nodes;
  };

  // Convert cell content (paragraphs, nested tables, and block controls).
  const contentNodes = convertCellBlocks(cell.content);

  // Ensure cell has at least one paragraph
  if (contentNodes.length === 0) {
    contentNodes.push(schema.node("paragraph", {}, []));
  }

  // Use tableHeader for header cells, tableCell otherwise
  const nodeType = isHeader ? "tableHeader" : "tableCell";
  const cellNode = schema.node(nodeType, attrs, contentNodes);
  if (vMergeContinuationRowBorders && vMergeContinuationRowBorders.length > 0) {
    setResolvedVMergeRowBorders(cellNode, [
      effectiveFormatting.borders,
      ...vMergeContinuationRowBorders,
    ]);
  }
  return cellNode;
}

export function standaloneTableCellToProseMirror(
  cell: TableCell,
  nodeType: "tableCell" | "tableHeader",
): PMNode {
  const nextTextBoxGroupId = createTextBoxGroupIdFactory();
  const nextHyperlinkInstanceIndex = createHyperlinkInstanceIndexAllocator();
  const nextNoteReferenceOccurrenceId =
    createNoteReferenceOccurrenceAllocator();
  const pageBreakRunSourceDescendants = buildPageBreakRunSourceDescendantIndex(
    cell.content,
  );
  return convertTableCell({
    cell,
    styleResolver: null,
    context: {
      overrideTableStyleFontSizeAndJustification: false,
      listRenderings: new Map<string, ResolvedListRendering>(),
      theme: null,
      numbering: undefined,
      nextTextBoxGroupId,
      nextHyperlinkInstanceIndex,
      nextNoteReferenceOccurrenceId,
      pairedBookmarkIds: collectPairedBookmarkIds(cell.content),
      pageBreakRunSourceDescendants,
      storyRangedCommentIds: rangedCommentIds(cell.content),
      openCommentIds: new Set<number>(),
      warnPageBreakProjection: noPageBreakProjectionWarning,
      tableReviewGeometry: undefined,
      createMark: createMarkInterner(schema),
    },
    isHeader: nodeType === "tableHeader",
    gridWidthPercent: undefined,
    conditionalStyle: undefined,
    wholeTableStyle: undefined,
    tableBorders: undefined,
    position: {},
    calculatedRowSpan: 1,
    preserveVMergeRestart: undefined,
    vMergeContinuationCells: undefined,
    defaultCellMargins: undefined,
  });
}

/**
 * Convert a SimpleField or ComplexField to a ProseMirror field node.
 * Preserves run formatting (bold, fontSize, color, etc.) as PM marks.
 * Accepts a run formatting resolver so fields inherit paragraph-level
 * formatting the same way regular text runs do.
 */
type ConvertFieldOptions = {
  getInheritedRunFormatting: RunFormattingResolver;
  styleResolver: StyleEngine | null | undefined;
  nextHyperlinkInstanceIndex: HyperlinkInstanceIndexAllocator;
  runScope: RunConversionScope;
  textBoxAnchors: ReadonlyMap<Shape, string> | undefined;
  openCommentIds: Set<number>;
};

function convertField(
  field: SimpleField | ComplexField,
  {
    getInheritedRunFormatting,
    styleResolver,
    nextHyperlinkInstanceIndex,
    runScope,
    textBoxAnchors,
    openCommentIds,
  }: ConvertFieldOptions,
): PMNode | null {
  // Extract display text and formatting from field content/result
  let fieldFormatting: TextFormatting | undefined;
  let fieldPropertyChanges: readonly RunPropertyChange[] | undefined;
  const inlineNodes: PMNode[] = [];
  const commentsOpenBeforeField = new Set(openCommentIds);
  const resultRuns =
    field.type === "complexField"
      ? field.fieldResult
      : field.content.flatMap((content) =>
          content.type === "run" ? [content] : [],
        );
  const appendRun = (run: Run, into: PMNode[]): void => {
    // Use formatting from the first run that has it.
    fieldFormatting ??= run.formatting;
    fieldPropertyChanges ??= run.propertyChanges;
    into.push(
      ...convertRun(
        run,
        getInheritedRunFormatting(run.formatting, field.fieldType),
        runScope,
        styleResolver,
        textBoxAnchors,
      ),
    );
  };
  const collectFormatting = (items: readonly ParagraphContent[]): void => {
    for (const item of items) {
      switch (item.type) {
        case "run":
          fieldFormatting ??= item.formatting;
          fieldPropertyChanges ??= item.propertyChanges;
          break;
        case "hyperlink":
          collectFormatting(item.children);
          break;
        case "inlineWrapper":
        case "inlineSdt":
        case "insertion":
        case "deletion":
        case "moveFrom":
        case "moveTo":
          collectFormatting(item.content);
          break;
        case "simpleField":
          collectFormatting(item.content);
          break;
        case "complexField":
          collectFormatting(item.fieldResult);
          break;
        case "preservedInline":
        case "mathEquation":
          break;
        case "bookmarkStart":
        case "bookmarkEnd":
        case "commentRangeStart":
        case "commentRangeEnd":
        case "commentReference":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          break;
        default: {
          const unsupported: never = item;
          panic(
            `Unsupported field display content: ${JSON.stringify(unsupported)}`,
          );
        }
      }
    }
  };
  if (field.type === "simpleField") {
    // A wrapper the field's cached result was authored inside rides the leaves
    // it held, the same carrier the paragraph and the link use.
    for (const { content, stack } of withInlineWrapperStacks(field.content)) {
      const itemNodes: PMNode[] = [];
      let commentsAlreadyApplied = false;
      switch (content.type) {
        case "run":
          appendRun(content, itemNodes);
          break;
        case "preservedInline":
          itemNodes.push(preservedInlineNode(content));
          break;
        case "hyperlink":
          for (const { content: child } of withInlineWrapperStacks(
            content.children,
          )) {
            if (child.type === "run") {
              fieldFormatting ??= child.formatting;
              fieldPropertyChanges ??= child.propertyChanges;
            }
          }
          itemNodes.push(
            ...convertHyperlink(content, {
              getInheritedRunFormatting: (formatting) =>
                getInheritedRunFormatting(formatting, field.fieldType),
              styleResolver,
              hyperlinkIndex: nextHyperlinkInstanceIndex(),
              textBoxAnchors,
              runScope,
              openCommentIds,
            }),
          );
          commentsAlreadyApplied = true;
          break;
        case "insertion":
        case "deletion":
        case "moveFrom":
        case "moveTo": {
          collectFormatting(content.content);
          itemNodes.push(
            ...convertTrackedChange(
              content,
              content.type === "insertion" || content.type === "moveTo"
                ? "insertion"
                : "deletion",
              nextHyperlinkInstanceIndex,
              runScope,
              {
                current: getInheritedRunFormatting,
                historical: getInheritedRunFormatting,
              },
              styleResolver,
              content.type === "moveFrom" || content.type === "moveTo"
                ? content.type
                : null,
              textBoxAnchors,
              [],
              openCommentIds,
              { preserveParentBoundaryOwnership: false },
            ),
          );
          commentsAlreadyApplied = true;
          break;
        }
        case "commentRangeStart":
          openCommentIds.add(content.id);
          break;
        case "commentRangeEnd":
          openCommentIds.delete(content.id);
          break;
        // `SimpleField["content"]` holds the three above and the wrapper the
        // lift has already taken off, and a wrapper inside the field holds
        // what the field holds, because both read the field's handler map.
        default:
          break;
      }
      const wrappedNodes = withInlineWrapperMark(itemNodes, stack);
      inlineNodes.push(
        ...(commentsAlreadyApplied
          ? wrappedNodes
          : applyCommentMarks(wrappedNodes, openCommentIds)),
      );
    }
  } else {
    for (const run of field.fieldResult) {
      const runNodes: PMNode[] = [];
      appendRun(run, runNodes);
      inlineNodes.push(...runNodes);
    }
  }

  // Collapsed complex field with no result run at all — fall back to the field's
  // captured run formatting so a footer PAGE number keeps its size/color instead
  // of rendering at the default (eigenpal/docx-editor#909). Only when the result
  // is genuinely empty: a present-but-unformatted result run intentionally
  // inherits paragraph defaults and must not adopt the field code's formatting.
  if (
    !fieldFormatting &&
    field.type === "complexField" &&
    field.fieldResult.length === 0
  ) {
    fieldFormatting = field.formatting;
  }

  // Merge inherited paragraph formatting, the field run's own character style,
  // then its inline formatting (each later layer wins) — the same precedence as
  // `convertRun`. Flattening the character style here means a field result
  // styled only by a `w:rStyle` (e.g. a PAGE/REF field) keeps its style-derived
  // marks, so the save-side `w:rStyle` reconciliation does not treat the field
  // as diverging and strip the link (eigenpal/docx-editor#833).
  const inheritedFormatting = getInheritedRunFormatting(
    fieldFormatting,
    field.fieldType,
  );
  const { marks } = buildRunMarks({
    runFormatting: fieldFormatting,
    inherited: inheritedFormatting,
    styleResolver,
    createMark: runScope.createMark,
  });

  const createStructuredField = fieldRequiresStructuredContent(inlineNodes);
  const displayText = getInlineDisplayText(
    schema.node("paragraph", null, inlineNodes),
  );
  const emptyResultRuns =
    displayText === "" &&
    resultRuns.length > 0 &&
    (field.type === "complexField" ||
      field.content.length === resultRuns.length) &&
    resultRuns.every((run) =>
      run.content.every((item) => item.type === "text" && item.text === ""),
    )
      ? resultRuns
      : undefined;
  const resultPropertyChanges = emptyResultRuns
    ? emptyFieldRunPropertyChanges(emptyResultRuns)
    : fieldPropertyChanges;
  if (
    !createStructuredField &&
    resultPropertyChanges &&
    resultPropertyChanges.length > 0
  ) {
    marks.push(runPropertyChangeMark(resultPropertyChanges));
  }
  const fieldNode = schema.node(
    createStructuredField ? "structuredField" : "field",
    {
      fieldType: field.fieldType,
      instruction: field.instruction,
      displayText,
      fieldKind: field.type === "simpleField" ? "simple" : "complex",
      fldLock: field.fldLock ?? null,
      dirty: field.dirty ?? null,
      fieldResultIsFallback:
        field.type === "complexField"
          ? (field.fieldResultIsFallback ?? null)
          : null,
      formFieldDataXml:
        field.type === "complexField" ? (field.formFieldDataXml ?? null) : null,
      numberingChangeXml:
        field.type === "complexField"
          ? (field.numberingChangeXml ?? null)
          : null,
      _docxEmptyResultRuns: emptyResultRuns ?? null,
      _docxFieldCode:
        field.type === "complexField" && field.fieldCode.length > 0
          ? { instruction: field.instruction, runs: field.fieldCode }
          : null,
    },
    createStructuredField ? inlineNodes : undefined,
    marks,
  );
  return createStructuredField &&
    fieldCommentCoverage(
      field.type === "simpleField" ? "simple" : "complex",
    ) === "children"
    ? fieldNode
    : (applyCommentMarks([fieldNode], commentsOpenBeforeField).at(0) ??
        fieldNode);
}

/** An inline item the wrappers have been lifted off, and which ones they were. */
type StackedContent = {
  content: Exclude<ParagraphContent, InlineWrapper>;
  /** Outermost first; empty when the item sat inside no wrapper. */
  stack: readonly InlineWrapperLayer[];
};

/**
 * Lift the transparent wrappers out of an inline content list, remembering for
 * each item which wrappers it sat inside.
 *
 * The tree becomes one sequence because every inline loop below narrows by a
 * chain of `else if` rather than by exhaustion, and a wrapper left in it would
 * reach whichever branch happens to be last. What the wrapper said is not lost
 * with the tree: it rides the `inlineWrapper` mark on the leaves it held, and
 * ProseMirror maintains that range across edits instead of an index.
 *
 * It is applied to the content of whatever holds the wrapper, never around it:
 * a wrapper inside a revision or a content control is lifted inside that
 * wrapper, so its runs keep the revision mark or the control they were
 * authored under.
 */
const withInlineWrapperStacks = (
  content: readonly ParagraphContent[],
  stack: readonly InlineWrapperLayer[] = [],
): StackedContent[] =>
  content.flatMap((item) =>
    item.type === "inlineWrapper"
      ? withInlineWrapperStacks(item.content, [
          ...stack,
          inlineWrapperLayer(item),
        ])
      : [{ content: item, stack }],
  );

/** Wrapper nests with no leaf to carry their stack as a ProseMirror mark. */
const emptyInlineWrapperStacks = (
  content: readonly ParagraphContent[],
  stack: readonly InlineWrapperLayer[] = [],
): readonly (readonly InlineWrapperLayer[])[] =>
  content.flatMap((item) => {
    if (item.type !== "inlineWrapper") {
      return [];
    }
    const nested = [...stack, inlineWrapperLayer(item)];
    return item.content.length === 0
      ? [nested]
      : emptyInlineWrapperStacks(item.content, nested);
  });

/**
 * `nodes` with `stack` recorded outside whatever wrapper they already carry.
 *
 * A revision converts its own content first, so a node that arrives here
 * already marked sat inside the item this stack wraps: the two stacks
 * concatenate, outermost first. Concatenating is what the schema forces — the
 * mark excludes itself, so a second one replaces the first, and the inner
 * wrapper would be the one lost.
 *
 * A node that holds its own leaves, a content control, is marked here as the
 * one node it is; its leaves were marked with the whole enclosing stack when
 * it was built, because the painter reads the wrapper off the leaf.
 */
type InlineWrapperHyperlinkOrigin = {
  hyperlinkIndex: number;
  stackStart: number;
};

const withInlineWrapperMark = (
  nodes: PMNode[],
  stack: readonly InlineWrapperLayer[],
  origin?: InlineWrapperHyperlinkOrigin,
): PMNode[] => {
  const markType = schema.marks["inlineWrapper"];
  if (stack.length === 0 || !markType) {
    return nodes;
  }
  return nodes.map((node) => {
    // An inline leaf's mark set governs content inside that leaf, not marks the
    // leaf carries in its parent. The paragraph owns that validity decision,
    // so atoms such as a field or equation can carry their authored wrapper.
    if (!node.isInline) {
      return node;
    }
    const inner = node.marks.find((mark) => mark.type === markType);
    const innerAttrs =
      inner === undefined ? undefined : expectInlineWrapperMarkAttrs(inner);
    const layers =
      innerAttrs === undefined ? stack : [...stack, ...innerAttrs.stack];
    const inheritedOrigin =
      typeof innerAttrs?._docxHyperlinkIndex !== "number" ||
      typeof innerAttrs._docxInsideHyperlinkStackStart !== "number"
        ? undefined
        : {
            hyperlinkIndex: innerAttrs._docxHyperlinkIndex,
            stackStart:
              stack.length + innerAttrs._docxInsideHyperlinkStackStart,
          };
    const provenance = origin ?? inheritedOrigin;
    return node.mark(
      markType
        .create({
          stack: layers,
          ...(provenance === undefined
            ? {}
            : {
                _docxHyperlinkIndex: provenance.hyperlinkIndex,
                _docxInsideHyperlinkStackStart: provenance.stackStart,
              }),
        })
        .addToSet(node.marks),
    );
  });
};

/**
 * Convert a MathEquation to a ProseMirror math node.
 */
function convertMathEquation(math: MathEquation): PMNode | null {
  return schema.node("math", {
    display: math.display,
    ommlXml: math.ommlXml,
    plainText: math.plainText || "",
  });
}

/**
 * Convert an InlineSdt to a ProseMirror sdt node with inline content.
 *
 * `wrappedBy` is the stack the control itself sits inside. The control holds
 * its own leaves, so nothing outside can mark them afterwards: the caller's
 * stack has to reach them here, under the wrappers written inside the control.
 */
function convertInlineSdt(
  sdt: InlineSdt,
  nextHyperlinkInstanceIndex: HyperlinkInstanceIndexAllocator,
  runScope: RunConversionScope,
  getInheritedRunFormatting: RunFormattingResolver,
  trackedRunFormattingResolvers: TrackedRunFormattingResolvers,
  styleResolver: StyleEngine | null | undefined,
  textBoxAnchors: ReadonlyMap<Shape, string> | undefined,
  wrappedBy: readonly InlineWrapperLayer[],
  openCommentIds: Set<number>,
): PMNode | null {
  const props = sdt.properties;
  const inlineNodes: PMNode[] = [];
  const commentsOpenBeforeSdt = new Set(openCommentIds);

  // A wrapper inside the control is lifted here rather than out of it: a
  // wrapper lifted out of the control takes the control's content with it.
  const stacked = withInlineWrapperStacks(sdt.content, wrappedBy);
  const emptyRanges = planEmptyRanges(
    stacked.map(({ content }) => content),
    stacked.map(({ stack }) => stack),
  );
  for (const [index, { content, stack }] of stacked.entries()) {
    if (!isInlineSdtContent(content)) {
      continue;
    }
    const itemNodes: PMNode[] = [];
    let commentsAlreadyApplied = false;
    const anchored = emptyRanges.anchorAt.get(index);
    if (anchored) {
      inlineNodes.push(
        ...withInlineWrapperMark(
          [schema.node(RANGE_ANCHOR_NODE_NAME, anchored)],
          stack,
        ),
      );
      continue;
    }
    if (emptyRanges.closedAt.has(index)) {
      continue;
    }
    switch (content.type) {
      case "commentRangeStart":
        openCommentIds.add(content.id);
        itemNodes.push(
          schema.node(COMMENT_RANGE_BOUNDARY_NODE_NAME, { marker: content }),
        );
        commentsAlreadyApplied = true;
        break;
      case "commentRangeEnd":
        openCommentIds.delete(content.id);
        itemNodes.push(
          schema.node(COMMENT_RANGE_BOUNDARY_NODE_NAME, { marker: content }),
        );
        commentsAlreadyApplied = true;
        break;
      case "commentReference":
        itemNodes.push(
          schema.node("commentReference", { commentId: content.id }),
        );
        break;
      case "run":
        itemNodes.push(
          ...convertRun(
            content,
            getInheritedRunFormatting(content.formatting),
            runScope,
            styleResolver,
            textBoxAnchors,
          ),
        );
        break;
      case "hyperlink": {
        const currentHyperlinkIndex = nextHyperlinkInstanceIndex();
        itemNodes.push(
          ...convertHyperlink(content, {
            getInheritedRunFormatting,
            styleResolver,
            hyperlinkIndex: currentHyperlinkIndex,
            textBoxAnchors,
            runScope,
            openCommentIds,
          }),
        );
        commentsAlreadyApplied = true;
        break;
      }
      case "simpleField":
      case "complexField": {
        const fieldNode = convertField(content, {
          getInheritedRunFormatting,
          styleResolver,
          nextHyperlinkInstanceIndex,
          runScope,
          textBoxAnchors,
          openCommentIds,
        });
        if (fieldNode) {
          itemNodes.push(fieldNode);
        }
        commentsAlreadyApplied = true;
        break;
      }
      case "inlineSdt": {
        const nestedSdt = convertInlineSdt(
          content,
          nextHyperlinkInstanceIndex,
          runScope,
          getInheritedRunFormatting,
          trackedRunFormattingResolvers,
          styleResolver,
          textBoxAnchors,
          stack,
          openCommentIds,
        );
        if (nestedSdt) {
          itemNodes.push(nestedSdt);
        }
        commentsAlreadyApplied = true;
        break;
      }
      case "insertion":
      case "deletion":
      case "moveTo":
      case "moveFrom":
        itemNodes.push(
          ...convertTrackedChange(
            content,
            content.type === "insertion" || content.type === "moveTo"
              ? "insertion"
              : "deletion",
            nextHyperlinkInstanceIndex,
            runScope,
            trackedRunFormattingResolvers,
            styleResolver,
            content.type === "moveTo" || content.type === "moveFrom"
              ? content.type
              : null,
            textBoxAnchors,
            stack,
            openCommentIds,
            {
              preserveParentBoundaryOwnership: false,
              preserveSdtBoundaryOccurrences: true,
            },
          ),
        );
        commentsAlreadyApplied = true;
        break;
      case "mathEquation": {
        const mathNode = convertMathEquation(content);
        if (mathNode) {
          itemNodes.push(mathNode);
        }
        break;
      }
      // The boundary keeps the position the control gave it: it is an inline
      // atom and the control's node is `inline*`, so the editor holds it where
      // the author wrote it. Unlike the paragraph level there is no fallback
      // to a `bookmarks` attr, which is a paragraph's record and would put the
      // marker back outside the control; the revision wrapper emits a node
      // unconditionally for the same reason.
      case "bookmarkStart":
        itemNodes.push(
          schema.node(
            "bookmarkBoundary",
            bookmarkBoundaryAttrsFromMarker(content),
          ),
        );
        break;
      case "bookmarkEnd":
        itemNodes.push(
          schema.node(
            "bookmarkBoundary",
            bookmarkBoundaryAttrsFromMarker(content),
          ),
        );
        break;
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
        itemNodes.push(
          schema.node(MOVE_RANGE_BOUNDARY_NODE_NAME, { marker: content }),
        );
        break;
      case "preservedInline":
        itemNodes.push(preservedInlineNode(content));
        break;
      default: {
        const unsupported: never = content;
        panic(`Unsupported inline SDT content: ${JSON.stringify(unsupported)}`);
      }
    }
    const wrappedNodes = withInlineWrapperMark(itemNodes, stack);
    inlineNodes.push(
      ...(commentsAlreadyApplied
        ? wrappedNodes
        : applyCommentMarks(wrappedNodes, openCommentIds)),
    );
  }

  const sdtNode = schema.node(
    "sdt",
    sdtAttrsFromProperties(props),
    inlineNodes.length > 0 ? inlineNodes : undefined,
  );
  return sdtNode.childCount > 0
    ? sdtNode
    : (applyCommentMarks([sdtNode], commentsOpenBeforeSdt).at(0) ?? sdtNode);
}

/**
 * Convert a Run to ProseMirror text nodes with marks
 *
 * @param run - The run to convert
 * @param resolvedStyleFormatting - Paragraph formatting and its explicit style-toggle state
 */
function convertRun(
  run: Run,
  resolvedStyleFormatting: ResolvedRunFormatting,
  runScope: RunConversionScope,
  styleResolver?: StyleEngine | null,
  textBoxAnchors?: ReadonlyMap<Shape, string>,
): PMNode[] {
  const nodes: PMNode[] = [];
  const { marks, mergedFormatting } = buildRunMarks({
    runFormatting: run.formatting,
    inherited: resolvedStyleFormatting,
    styleResolver,
    createMark: runScope.createMark,
  });
  if (run.propertyChanges && run.propertyChanges.length > 0) {
    marks.push(runPropertyChangeMark(run.propertyChanges));
  }
  const identity = runIdentityMark(run, runScope.nextRunIdentityId);
  if (identity) {
    marks.push(identity);
  }

  for (const content of run.content) {
    const contentNodes = convertRunContent({
      content,
      marks,
      formatting: mergedFormatting,
      textBoxAnchors,
      authoredFormatting: run.formatting,
      nextHyphenElementId: runScope.nextHyphenElementId,
      nextNoteReferenceOccurrenceId: runScope.nextNoteReferenceOccurrenceId,
    });
    for (const node of contentNodes) {
      if (!isRunContentProjectionNode(content.type, node.type.name)) {
        panic(
          `Run content ${content.type} projected unsupported inline node ${node.type.name}`,
        );
      }
    }
    nodes.push(...contentNodes);
  }

  return nodes;
}

const runHasPageBreakContent = (run: Run): boolean =>
  run.content.some(
    (content) => content.type === "break" && content.breakType === "page",
  );

const runHasMixedContent = (run: Run): boolean =>
  run.content.length > 1 &&
  run.content.some((content) => content.type !== "text");

/**
 * Whether a field's result holds an explicit page break.
 *
 * `convertField` re-cuts the whole result into a structured field when it
 * does, so this answers both who gets re-cut and who gets reported. One
 * predicate for the two, because a reporter that disagreed with the converter
 * would name a loss nobody suffered.
 */
const inlineHasPageBreakContent = (
  items: readonly ParagraphContent[],
): boolean =>
  items.some((content) => {
    switch (content.type) {
      case "run":
        return runHasPageBreakContent(content);
      case "hyperlink":
        return inlineHasPageBreakContent(content.children);
      // A transparent wrapper puts its content on the line; a page break
      // inside one is a page break inside the field.
      case "inlineWrapper":
        return inlineHasPageBreakContent(content.content);
      default:
        return false;
    }
  });

const fieldResultHasPageBreakContent = (
  field: SimpleField | ComplexField,
): boolean =>
  field.type === "simpleField"
    ? inlineHasPageBreakContent(field.content)
    : field.fieldResult.some(runHasPageBreakContent);

function reportPageBreakSourceRunContent(
  run: Run,
  warn: PageBreakProjectionWarn,
): void {
  if (!runHasPageBreakContent(run)) {
    return;
  }

  reportRunContentBesidePageBreak(run, "page-break-bearing-run", warn);
}

/**
 * A page break inside a text box does not paginate the text box.
 *
 * A table cell needs no report: a `w:br w:type="page"` there does not break
 * the page at all, which is how its cell lays out.
 */
function reportTextBoxPageBreakRun(
  content: BlockContent[],
  sourceDescendants: PageBreakRunSourceDescendantIndex,
  warn: PageBreakProjectionWarn,
): void {
  if (!sourceDescendants.containsPageBreakRun(content)) {
    return;
  }
  warn("A page break inside a text box does not paginate the text box");
}

type LeadingPageBreakScan = {
  contentBeforeBreak: boolean;
  pageBreaks: number;
  textBoxShapeAfterBreak: boolean;
};

const scanLeadingPageBreakRun = (
  run: Run,
  scan: LeadingPageBreakScan,
): void => {
  for (const content of run.content) {
    if (content.type === "renderedPageBreak") {
      continue;
    }
    if (content.type === "break" && content.breakType === "page") {
      scan.pageBreaks += 1;
      continue;
    }
    // Only a shape with a text body anchors content: a plain shape after the
    // break loses no host, so it must not read as a text-box anchor.
    if (
      content.type === "shape" &&
      content.shape.textBody &&
      scan.pageBreaks > 0
    ) {
      scan.textBoxShapeAfterBreak = true;
    }
    if (scan.pageBreaks === 0) {
      scan.contentBeforeBreak = true;
    }
  }
};

const scanLeadingPageBreakContent = (
  content: Paragraph["content"][number],
  scan: LeadingPageBreakScan,
): void => {
  switch (content.type) {
    case "run":
      scanLeadingPageBreakRun(content, scan);
      return;
    case "hyperlink":
      for (const child of content.children)
        scanLeadingPageBreakContent(child, scan);
      return;
    case "insertion":
    case "deletion":
    case "moveFrom":
    case "moveTo":
    case "inlineSdt":
    // Transparent: the scan is looking for a page break, and a wrapper says
    // how its content is laid out rather than where a page ends.
    case "inlineWrapper":
      for (const child of content.content)
        scanLeadingPageBreakContent(child, scan);
      return;
    case "simpleField":
      for (const child of content.content)
        scanLeadingPageBreakContent(child, scan);
      return;
    case "complexField":
      for (const child of content.fieldResult)
        scanLeadingPageBreakRun(child, scan);
      return;
    case "bookmarkStart":
    case "bookmarkEnd":
    case "commentRangeStart":
    case "commentRangeEnd":
    case "moveFromRangeStart":
    case "moveFromRangeEnd":
    case "moveToRangeStart":
    case "moveToRangeEnd":
      return;
    case "commentReference":
    case "mathEquation":
    case "preservedInline":
      if (scan.pageBreaks === 0) scan.contentBeforeBreak = true;
      return;
    default: {
      const unsupported: never = content;
      return unsupported;
    }
  }
};

const scanParagraphPageBreaks = (
  paragraph: Paragraph,
): LeadingPageBreakScan => {
  const scan: LeadingPageBreakScan = {
    contentBeforeBreak: false,
    pageBreaks: 0,
    textBoxShapeAfterBreak: false,
  };
  for (const content of paragraph.content)
    scanLeadingPageBreakContent(content, scan);
  return scan;
};

const hasSingleLeadingParagraphPageBreak = (paragraph: Paragraph): boolean => {
  const scan = scanParagraphPageBreaks(paragraph);
  return !scan.contentBeforeBreak && scan.pageBreaks === 1;
};

type ParagraphPageBreakProjectionOptions = {
  paragraph: Paragraph;
  attrs: ParagraphAttrs;
  effectiveFrame: DeepReadonly<ParagraphFormatting["frame"]>;
  sourceDescendants: PageBreakRunSourceDescendantIndex;
  warn: PageBreakProjectionWarn;
};

function reportParagraphPageBreakProjection({
  paragraph,
  attrs,
  effectiveFrame,
  sourceDescendants,
  warn,
}: ParagraphPageBreakProjectionOptions): void {
  const sourceFeatures = sourceDescendants.paragraphFeatures(paragraph);
  if (!sourceFeatures.hasPageBreakRun) {
    return;
  }
  reportParagraphPageBreakRunContent(paragraph, warn);

  const disposition = pageBreakRunParagraphProjectionDispositionForFeatures({
    attrs,
    effectiveFrame,
    textBoxAnchorAfterPageBreak:
      sourceFeatures.hasTextBoxShape &&
      !sourceFeatures.pageBreakSharesTextBoxShape &&
      scanParagraphPageBreaks(paragraph).textBoxShapeAfterBreak,
  });
  if (disposition.status === "exact") {
    return;
  }
  if (
    disposition.reason !== "textBoxAnchor" &&
    hasSingleLeadingParagraphPageBreak(paragraph)
  ) {
    return;
  }
  warn(disposition.message);
}

/**
 * Report every run-level loss a paragraph's page breaks bring with them.
 *
 * One walk of the paragraph rather than a check at each `convertRun` and
 * `convertField`: the reporter is a conversion-wide fact, and a per-call-site
 * check would have to be threaded through every nested converter to reach it.
 */
function reportParagraphPageBreakRunContent(
  paragraph: Paragraph,
  warn: PageBreakProjectionWarn,
): void {
  const visitField = (field: SimpleField | ComplexField): void => {
    if (field.type === "complexField") {
      if (field.fieldCode.some(runHasPageBreakContent)) {
        warn("A complex-field instruction holds an explicit page break");
      }
      if (!fieldResultHasPageBreakContent(field)) {
        return;
      }
      for (const run of field.fieldResult) {
        reportRunContentBesidePageBreak(run, "field-result", warn);
      }
      return;
    }
    if (!fieldResultHasPageBreakContent(field)) {
      return;
    }
    for (const content of field.content) {
      if (content.type === "run") {
        reportRunContentBesidePageBreak(content, "field-result", warn);
        continue;
      }
      if (content.type !== "hyperlink") {
        continue;
      }
      for (const child of content.children) {
        if (child.type === "run") {
          reportRunContentBesidePageBreak(child, "field-result", warn);
        }
      }
    }
  };

  const visitContent = (content: Paragraph["content"][number]): void => {
    switch (content.type) {
      case "run":
        reportPageBreakSourceRunContent(content, warn);
        return;
      case "hyperlink":
        for (const child of content.children) {
          if (child.type === "run") {
            reportPageBreakSourceRunContent(child, warn);
          }
        }
        return;
      case "simpleField":
      case "complexField":
        visitField(content);
        return;
      case "insertion":
      case "deletion":
      case "moveFrom":
      case "moveTo":
      case "inlineSdt":
      case "inlineWrapper":
        for (const child of content.content) visitContent(child);
        return;
      default:
        return;
    }
  };

  for (const content of paragraph.content) visitContent(content);
}

const PAGE_BREAK_OWNER_DESCRIPTIONS = {
  "field-result": "A field result with an explicit page break",
  "page-break-bearing-run": "A page-break-bearing run",
} as const satisfies Record<"field-result" | "page-break-bearing-run", string>;

type PageBreakContentOwner = keyof typeof PAGE_BREAK_OWNER_DESCRIPTIONS;

/**
 * Record what a page-break-bearing run loses when the editor re-cuts it.
 *
 * The run is split into one node per inline atom and rebuilt from the
 * `runIdentity` mark, and the kinds below have no node of their own:
 * a hyphen returns as its character, a field character or instruction leaves
 * no trace, and a text-box shape is hoisted to its own block. Every one of
 * those losses is what the same run suffers with no page break in it, so
 * refusing the document here declined to open a file folio otherwise reads.
 */
function reportRunContentBesidePageBreak(
  run: Run,
  owner: PageBreakContentOwner,
  warn: PageBreakProjectionWarn,
): void {
  for (const content of run.content) {
    switch (content.type) {
      case "break":
      case "drawing":
      case "endnoteRef":
      case "footnoteRef":
      case "noteMarker":
      // An opaque atom rebuilds from its own attributes, exactly as a symbol
      // does, so the page-break owner can re-cut the run around it. Refusing
      // would cost the whole document the editor, which is the worse loss.
      case "preservedXml":
      case "renderedPageBreak":
      case "symbol":
      case "tab":
      case "text":
        continue;
      case "shape":
        if (content.shape.textBody) {
          warn(
            `${PAGE_BREAK_OWNER_DESCRIPTIONS[owner]} also holds a text-box shape`,
          );
        }
        continue;
      case "fieldChar":
      case "instrText":
      case "noBreakHyphen":
      case "softHyphen":
        warn(
          `${PAGE_BREAK_OWNER_DESCRIPTIONS[owner]} also holds ${content.type}`,
        );
        continue;
      default: {
        const unsupported: never = content;
        panic(
          `Unsupported page-break-bearing run content: ${JSON.stringify(unsupported)}`,
        );
      }
    }
  }
}

/**
 * Build the marks for a run, layering per the OOXML cascade: inherited
 * (docDefaults + paragraph style) formatting, then the run's character style
 * (w:rStyle), then direct run formatting on top.
 *
 * Use getRunStyleOwnProperties (not resolveRunStyle) to avoid docDefaults
 * from the character style overriding paragraph style properties.
 * The inherited formatting already includes docDefaults from paragraph
 * style resolution, so we only need the character style's own properties.
 *
 * When the run references a character style, a compact `characterStyle` mark
 * carries its styleId so document-level style context can resolve it without
 * copying the style onto every run. Unknown styleIds resolve to nothing: no
 * formatting is flattened, and the reference round-trips verbatim.
 */
type BuiltRunMarks = {
  marks: ReturnType<typeof schema.mark>[];
  // The fully merged run formatting (inherited < character style < direct),
  // returned so callers can forward it to `convertRunContent` for attributes
  // that are read off the formatting rather than the marks (e.g. footnote
  // anchor vertAlign superscript).
  mergedFormatting: DeepReadonly<TextFormatting> | undefined;
};

const RUN_FORMATTING_INFERENCE = {
  bold: "ordinary-toggle",
  boldCs: "structural",
  italic: "ordinary-toggle",
  italicCs: "structural",
  underline: "underline",
  strike: "strike",
  doubleStrike: "double-strike",
  vertAlign: "visible-value",
  smallCaps: "visible-boolean",
  allCaps: "visible-boolean",
  hidden: "visible-boolean",
  noProof: "structural",
  color: "color",
  highlight: "visible-value",
  shading: "preserve",
  fontSize: "font-size",
  fontSizeCs: "structural",
  fontFamily: "font-family",
  language: "nested-visible-value",
  spacing: "visible-value",
  position: "visible-value",
  scale: "scale",
  kerning: "visible-value",
  effect: "visible-value",
  emphasisMark: "visible-value",
  emboss: "visible-boolean",
  imprint: "visible-boolean",
  outline: "visible-boolean",
  shadow: "visible-boolean",
  rtl: "visible-boolean",
  cs: "structural",
  styleId: "structural",
  // Bytes one `w:rPr` held. No mark carries them and nothing infers them from
  // a style, so they never decide whether a run can be rebuilt from its marks.
  preserved: "structural",
  // Total over the model rather than over the mark specs: a `TextFormatting`
  // field with no mark still reaches this loop, and a missing rule would be an
  // implicit `any` rather than a decision.
} as const satisfies Record<
  RecordField<TextFormatting>,
  | "color"
  | "strike"
  | "double-strike"
  | "font-family"
  | "font-size"
  | "nested-visible-value"
  | "ordinary-toggle"
  | "preserve"
  | "scale"
  | "structural"
  | "underline"
  | "visible-boolean"
  | "visible-value"
>;

const sameFormattingValue = (left: unknown, right: unknown): boolean => {
  if (left === right) {
    return true;
  }
  if (
    typeof left !== "object" ||
    left === null ||
    typeof right !== "object" ||
    right === null
  ) {
    return false;
  }
  if (Array.isArray(left) || Array.isArray(right)) {
    if (
      !Array.isArray(left) ||
      !Array.isArray(right) ||
      left.length !== right.length
    ) {
      return false;
    }
    return left.every((value, index) =>
      sameFormattingValue(value, right.at(index)),
    );
  }
  const leftEntries = Object.entries(left).filter(
    ([, value]) => value !== undefined,
  );
  const rightEntries = Object.entries(right).filter(
    ([, value]) => value !== undefined,
  );
  if (leftEntries.length !== rightEntries.length) {
    return false;
  }
  return leftEntries.every(
    ([property, value]) =>
      Object.hasOwn(right, property) &&
      sameFormattingValue(value, Reflect.get(right, property)),
  );
};

const isReconstructibleFontFamily = (
  directValue: unknown,
  effectiveValue: unknown,
): boolean => {
  if (
    typeof directValue !== "object" ||
    directValue === null ||
    !sameFormattingValue(directValue, effectiveValue)
  ) {
    return false;
  }
  const properties = Object.keys(directValue).filter(
    (property) => Reflect.get(directValue, property) !== undefined,
  );
  return (
    properties.length === 2 &&
    properties.includes("ascii") &&
    properties.includes("hAnsi") &&
    typeof Reflect.get(directValue, "ascii") === "string" &&
    typeof Reflect.get(directValue, "hAnsi") === "string"
  );
};

type CanReconstructAuthoredRunFormattingOptions = {
  directFormatting: TextFormatting | undefined;
  effectiveFormatting: DeepReadonly<TextFormatting> | undefined;
  inheritedFormatting: DeepReadonly<TextFormatting> | undefined;
};

const canReconstructAuthoredRunFormatting = ({
  directFormatting,
  effectiveFormatting,
  inheritedFormatting,
}: CanReconstructAuthoredRunFormattingOptions): boolean => {
  for (const property of Object.keys(
    directFormatting ?? {},
  ) as RecordField<TextFormatting>[]) {
    const directValue = directFormatting?.[property];
    if (directValue === undefined || property === "styleId") {
      continue;
    }
    const inheritedValue = inheritedFormatting?.[property];
    const effectiveValue = effectiveFormatting?.[property];
    switch (RUN_FORMATTING_INFERENCE[property]) {
      case "structural":
        continue;
      case "ordinary-toggle":
        if (directValue !== true || inheritedValue !== true) {
          continue;
        }
        return false;
      case "visible-boolean":
        if (
          directValue === false ||
          (directValue === true && inheritedValue !== true)
        ) {
          continue;
        }
        return false;
      case "font-size":
        if (
          typeof directValue === "number" &&
          Number.isFinite(directValue) &&
          directValue > 0
        ) {
          continue;
        }
        return false;
      case "font-family":
        if (isReconstructibleFontFamily(directValue, effectiveValue)) {
          continue;
        }
        return false;
      case "color":
        if (
          typeof directValue === "object" &&
          directValue !== null &&
          Reflect.get(directValue, "auto") !== true &&
          Reflect.get(directValue, "themeColor") === undefined &&
          sameFormattingValue(directValue, effectiveValue)
        ) {
          continue;
        }
        return false;
      case "underline":
        if (
          typeof directValue === "object" &&
          directValue !== null &&
          Reflect.get(directValue, "style") !== "none" &&
          Reflect.get(directValue, "color") === undefined &&
          sameFormattingValue(directValue, effectiveValue) &&
          !sameFormattingValue(directValue, inheritedValue)
        ) {
          continue;
        }
        return false;
      case "strike":
        // A double strike paints over a single one: the marks then show no
        // single strike to rebuild from, whoever states the double.
        if (directValue === false) {
          continue;
        }
        if (
          directValue === true &&
          inheritedFormatting?.strike !== true &&
          inheritedFormatting?.doubleStrike !== true &&
          effectiveFormatting?.doubleStrike !== true
        ) {
          continue;
        }
        return false;
      case "double-strike":
        if (directValue === false) {
          continue;
        }
        if (
          directValue === true &&
          inheritedFormatting?.strike !== true &&
          inheritedFormatting?.doubleStrike !== true
        ) {
          continue;
        }
        return false;
      case "scale":
        if (
          normalizeHorizontalScalePercent(
            typeof directValue === "number" ? directValue : undefined,
          ) === directValue &&
          directValue !== inheritedValue
        ) {
          continue;
        }
        return false;
      case "nested-visible-value":
        if (
          sameFormattingValue(directValue, effectiveValue) &&
          !sameFormattingValue(directValue, inheritedValue)
        ) {
          continue;
        }
        return false;
      case "visible-value":
        if (
          directValue !== "none" &&
          directValue !== "baseline" &&
          sameFormattingValue(directValue, effectiveValue) &&
          !sameFormattingValue(directValue, inheritedValue)
        ) {
          continue;
        }
        return false;
      case "preserve":
        return false;
    }
  }
  return true;
};

type BuildRunMarksOptions = {
  runFormatting: TextFormatting | undefined;
  inherited: ResolvedRunFormatting;
  styleResolver: StyleEngine | null | undefined;
  createMark: MarkFactory;
};

function buildRunMarks({
  runFormatting,
  inherited,
  styleResolver,
  createMark,
}: BuildRunMarksOptions): BuiltRunMarks {
  if (
    runFormatting === undefined &&
    inherited.implicitCharacterStyleApplied === true
  ) {
    return {
      marks: textFormattingToMarks(inherited.formatting, schema, {
        overrideFormatting: undefined,
        directFormatting: undefined,
        authoredCarrier: "reconstruct",
        createMark,
      }),
      mergedFormatting: inherited.formatting,
    };
  }
  const styleId = runFormatting?.styleId;
  let characterStyleFormatting: DeepReadonly<TextFormatting> | undefined;
  if (styleId) {
    characterStyleFormatting = styleResolver?.getRunStyleOwnProperties(styleId);
  } else if (!inherited.implicitCharacterStyleApplied) {
    characterStyleFormatting = styleResolver?.getDefaultCharacterStyle()?.rPr;
  }
  let ordinaryRunStyleFormatting = inherited.formatting
    ? { ...inherited.formatting }
    : {};
  if (styleId) {
    ordinaryRunStyleFormatting =
      mergeTextFormatting(inherited.formatting, characterStyleFormatting) ?? {};
  }
  const cascadedStyleFormatting = cascadeStyleTextFormatting(
    [
      { cascade: inherited.toggleCascade, type: "carried" },
      { formatting: characterStyleFormatting, type: "style" },
    ],
    { ordinaryFormatting: ordinaryRunStyleFormatting },
  );
  const runStyleFormatting = cascadedStyleFormatting.formatting;
  const finalToggleFormatting = cascadeStyleTextFormatting(
    [
      { cascade: cascadedStyleFormatting, type: "carried" },
      { formatting: runFormatting, type: "direct" },
    ],
    {
      ordinaryFormatting: mergeTextFormatting(
        runStyleFormatting,
        runFormatting,
      ),
    },
  );
  const mergedFormatting = finalToggleFormatting.formatting;
  const authoredCarrier: AuthoredRunFormattingCarrier =
    canReconstructAuthoredRunFormatting({
      directFormatting: runFormatting,
      effectiveFormatting: mergedFormatting,
      inheritedFormatting: runStyleFormatting,
    })
      ? "reconstruct"
      : "preserve";
  const runOverrides = getRunFormattingOverrides({
    directFormatting: runFormatting,
    effectiveStyleFormatting: runStyleFormatting,
    hasCharacterStyle: styleId !== undefined,
  });
  // A reconstructed carrier states bold and italic through their own marks.
  // Leave positive toggles out of a new record to preserve readonly inputs.
  const overrideFormatting =
    authoredCarrier === "reconstruct" &&
    (runOverrides?.bold === true || runOverrides?.italic === true)
      ? withoutPositiveBoldItalic(runOverrides)
      : runOverrides;
  const marks = textFormattingToMarks(mergedFormatting, schema, {
    overrideFormatting,
    directFormatting: runFormatting,
    authoredCarrier,
    createMark,
  });

  if (styleId) {
    marks.push(createMark("characterStyle", { styleId }));
  }

  return { marks, mergedFormatting };
}

const ORDINARY_STYLE_TOGGLE_KEYS = [
  "strike",
  "allCaps",
  "smallCaps",
  "hidden",
  "emboss",
  "imprint",
  "shadow",
  "outline",
] as const satisfies readonly RecordField<TextFormatting>[];

type GetRunFormattingOverridesOptions = {
  directFormatting: TextFormatting | undefined;
  effectiveStyleFormatting: DeepReadonly<TextFormatting> | undefined;
  hasCharacterStyle: boolean;
};

/** `formatting` without a positive bold or italic, as a new record. */
const withoutPositiveBoldItalic = (
  formatting: DeepReadonly<TextFormatting>,
): DeepReadonly<TextFormatting> => {
  const { bold, italic, ...rest } = formatting;
  return {
    ...rest,
    ...(bold === true || bold === undefined ? {} : { bold }),
    ...(italic === true || italic === undefined ? {} : { italic }),
  };
};

function getRunFormattingOverrides({
  directFormatting,
  effectiveStyleFormatting,
  hasCharacterStyle,
}: GetRunFormattingOverridesOptions): DeepReadonly<TextFormatting> | undefined {
  const overrides = mergeTextFormatting(undefined, directFormatting);
  if (!overrides || !directFormatting) {
    return overrides;
  }

  // A positive PM mark already preserves direct formatting unless character-style
  // subtraction would mistake it for an inherited visual. Keep only that ambiguous
  // positive state in the structural override; negative state remains explicit.
  // Bold and italic stay in the override too: their presence distinguishes a
  // direct ordinary toggle from an inherited mark before deciding whether its
  // complex-script partner was authored.
  for (const key of ORDINARY_STYLE_TOGGLE_KEYS) {
    if (
      directFormatting[key] === true &&
      (!hasCharacterStyle || effectiveStyleFormatting?.[key] !== true)
    ) {
      Reflect.deleteProperty(overrides, key);
    }
  }

  return overrides;
}

/**
 * The vertical alignment a note reference mark carries.
 *
 * The mark models the two alignments a reference can sit at; `subscript` is not
 * one of them and drops to `null`. `baseline` is read through its owner, since
 * it is the reserved "no offset" value rather than an offset of its own.
 */
const noteReferenceVertAlign = (
  vertAlign: TextFormatting["vertAlign"],
): "baseline" | "superscript" | null => {
  if (isBaselineVertAlign(vertAlign)) {
    return "baseline";
  }
  return vertAlign === "superscript" ? "superscript" : null;
};

/**
 * The run properties an inline atom has to carry itself.
 *
 * `withRunBoundaryMarks` keeps the run's formatting marks off an image or
 * shape node, so the node is the only place left to record the `w:rPr` the
 * run was authored with.
 */
const carriedRunFormatting = (
  formatting: TextFormatting | undefined,
): TextFormatting | undefined =>
  formatting && Object.keys(formatting).length > 0 ? formatting : undefined;

/**
 * Convert RunContent to ProseMirror nodes
 */
type ConvertRunContentOptions = {
  content: RunContent;
  marks: ReturnType<typeof schema.mark>[];
  formatting: DeepReadonly<TextFormatting> | undefined;
  textBoxAnchors: ReadonlyMap<Shape, string> | undefined;
  /**
   * The run's own `w:rPr`, NOT the style-resolved `formatting` above. An
   * inline atom carries it verbatim so the save can rebuild the run; carrying
   * the resolved value instead would write the style's run properties into
   * the run as direct formatting.
   */
  authoredFormatting: TextFormatting | undefined;
  nextHyphenElementId: () => number;
  nextNoteReferenceOccurrenceId: () => string;
};

function convertRunContent({
  content,
  marks,
  formatting,
  textBoxAnchors,
  authoredFormatting,
  nextHyphenElementId,
  nextNoteReferenceOccurrenceId,
}: ConvertRunContentOptions): PMNode[] {
  switch (content.type) {
    case "noteMarker":
      // PM gives the invisible atom a structural position; native story offsets
      // still count the automatic mark as zero logical characters.
      return [schema.node("noteMarker", { kind: content.kind }).mark(marks)];

    case "text":
      if (content.text) {
        return [schema.text(content.text, marks)];
      }
      return [];

    case "break":
      if (content.breakType === "textWrapping" || !content.breakType) {
        const attrs = {
          ...(content.sourceElement !== undefined
            ? { sourceElement: content.sourceElement }
            : {}),
          ...(content.breakType !== undefined
            ? { breakType: content.breakType }
            : {}),
          ...(content.clear !== undefined ? { clear: content.clear } : {}),
        };
        return [schema.node("hardBreak", attrs).mark(marks)];
      }
      if (content.breakType === "column") {
        return [
          schema
            .node("hardBreak", {
              breakType: "column",
              ...(content.clear !== undefined ? { clear: content.clear } : {}),
            })
            .mark(marks),
        ];
      }
      return [
        schema
          .node(
            "pageBreakRun",
            content.clear === undefined ? undefined : { clear: content.clear },
          )
          .mark(marks),
      ];

    case "renderedPageBreak":
      return [schema.node("renderedPageBreak").mark(marks)];

    case "tab":
      // Convert to tab node for proper rendering. Keep the run marks because
      // Word commonly represents signature blanks as underlined tab runs.
      return [
        schema
          .node(
            "tab",
            content.positional ? { positional: content.positional } : undefined,
          )
          .mark(marks),
      ];

    case "drawing":
      return [
        withRunBoundaryMarks(
          convertImage({
            image: content.image,
            // Markup an edit of the model left stale no longer says what the
            // picture is: carried on, it would undo that edit.
            rawXml: canReplayEditableImageRawXml(content)
              ? content.rawXml
              : undefined,
            rawXmlMode: content.rawXmlMode,
            rawImageFingerprint:
              content.rawXmlMode === DRAWING_RAW_XML_MODES.PRESERVE_ONLY
                ? undefined
                : content.rawImageFingerprint,
            liftedTextBoxes: content.liftedTextBoxes,
            runFormatting: carriedRunFormatting(authoredFormatting),
          }),
          marks,
        ),
      ];

    case "shape": {
      // Shapes with text body are handled as text boxes at block level
      // Other shapes render as inline SVG
      const shp = content.shape;
      if (shp.textBody) {
        const anchorId = textBoxAnchors?.get(shp);
        // The anchor keeps the run's own `w:rPr` beside its marks: the marks
        // are rendered in the paragraph's style cascade, and a restyle of the
        // paragraph does not re-render a zero-width anchor.
        return anchorId
          ? [
              schema
                .node("textBoxAnchor", {
                  anchorId,
                  _docxRunFormatting: { ...authoredFormatting },
                })
                .mark(marks),
            ]
          : [];
      }
      return [
        withRunBoundaryMarks(
          withAlternateContent(
            convertShape(shp, carriedRunFormatting(authoredFormatting)),
            replayableShapeAlternateContent(content),
            content.alternateContent,
          ),
          marks,
        ),
      ];
    }

    case "footnoteRef": {
      // Footnote reference - render as superscript number with footnoteRef mark
      const footnoteMark = schema.mark("footnoteRef", {
        id: content.id.toString(),
        occurrenceId: nextNoteReferenceOccurrenceId(),
        noteType: "footnote",
        vertAlign: noteReferenceVertAlign(formatting?.vertAlign),
        customMarkFollows: content.customMarkFollows,
      });
      return [schema.text(content.id.toString(), [...marks, footnoteMark])];
    }

    case "endnoteRef": {
      // Endnote reference - render as superscript number with footnoteRef mark
      const endnoteMark = schema.mark("footnoteRef", {
        id: content.id.toString(),
        occurrenceId: nextNoteReferenceOccurrenceId(),
        noteType: "endnote",
        vertAlign: noteReferenceVertAlign(formatting?.vertAlign),
        customMarkFollows: content.customMarkFollows,
      });
      return [schema.text(content.id.toString(), [...marks, endnoteMark])];
    }

    case "fieldChar":
    case "instrText":
      // Complex field structure markers — handled at the run/paragraph
      // level via `convertField`, not as standalone inline content.
      return [];

    // Opaque: the editor cannot edit markup it has no model for, and only has
    // to carry it. The visible text rides along so a `w:ruby` base still reads.
    case "preservedXml":
      return [
        schema
          .node("preservedXml", {
            xml: content.xml,
            text: content.text,
            level: PRESERVED_XML_LEVELS.run,
          })
          .mark(marks),
      ];

    // The element's character, marked so the save leg writes the element back
    // rather than the character inside `w:t`.
    case "noBreakHyphen":
    case "softHyphen":
      return [
        schema.text(HYPHEN_TEXT_CARRIERS[content.type], [
          ...marks,
          schema.mark(HYPHEN_ELEMENT_MARK_NAME, { id: nextHyphenElementId() }),
        ]),
      ];

    case "symbol":
      return [
        schema
          .node("symbol", { font: content.font, char: content.char })
          .mark(marks),
      ];
  }
}

/**
 * The marks that name an element the atom has to stay inside: a `w:hyperlink`
 * and the authored `w:r` itself. A leaf that carries one has to hold the whole
 * mark set, because the save leg rebuilds those elements around it.
 */
const RUN_BOUNDARY_MARK_NAMES = new Set<string>([
  "hyperlink",
  RUN_IDENTITY_MARK_NAME,
]);

function withRunBoundaryMarks(
  node: PMNode,
  marks: ReturnType<typeof schema.mark>[],
): PMNode {
  const ownsWrapperOrSourceRun = marks.some(({ type }) =>
    RUN_BOUNDARY_MARK_NAMES.has(type.name),
  );
  if (!ownsWrapperOrSourceRun) {
    // The run's tracked formatting has no other carrier: its formatting
    // rides in the node's attrs, but the revision is a change of its own.
    const change = marks.find(({ type }) => type.name === "runPropertyChange");
    return change ? node.mark([change]) : node;
  }

  return node.mark(marks);
}

/**
 * Convert an Image to a ProseMirror image node
 *
 * DOCX images have size in EMUs (English Metric Units), which must be
 * converted to pixels for proper HTML rendering.
 * 914400 EMU = 1 inch = 96 CSS pixels
 *
 * Image types in DOCX:
 * 1. Inline (wp:inline) - flows with text like a character
 * 2. Floating/Anchored (wp:anchor) with wrap types:
 *    - Square/Tight/Through: text wraps around image
 *      - wrapText='left' → text on LEFT, image floats RIGHT
 *      - wrapText='right' → text on RIGHT, image floats LEFT
 *      - wrapText='bothSides' → depends on horizontal alignment
 *    - TopAndBottom: image on its own line, text above/below only
 *    - None/Behind/InFront: positioned image, no text wrap
 */
type PartialImagePosition = Partial<NonNullable<Image["position"]>>;
type PartialImageSize = Partial<Image["size"]>;

type ConvertImageOptions = {
  image: Image;
  rawXml: DrawingContent["rawXml"];
  rawXmlMode: DrawingContent["rawXmlMode"];
  rawImageFingerprint: string | undefined;
  liftedTextBoxes: LiftedGroupTextBoxes | undefined;
  /** The `w:rPr` of the run the drawing came from; see `carriedRunFormatting`. */
  runFormatting: TextFormatting | undefined;
};

/**
 * The authored-EMU carrier for a drawing, or nothing when the source authored
 * none of these values and there is accordingly nothing to carry.
 */
const authoredEmuAttrs = <Values extends Record<string, number | undefined>>(
  values: Values,
): Values | undefined =>
  Object.values(values).some((value) => value !== undefined)
    ? values
    : undefined;

/**
 * A drawing's fill or outline color, copied for the reason
 * {@link copiedDrawingAnchor} is: ProseMirror keeps object-valued attrs by
 * reference.
 */
const copiedDrawingPaint = <Paint extends DrawingColorValue | ShapeFill>(
  paint: Paint | undefined,
): Paint | undefined =>
  paint === undefined ? undefined : structuredClone(paint);

/**
 * A copy of the anchor record: ProseMirror keeps object-valued attrs by
 * reference, so sharing it with the source would let a mutation of either reach
 * the other outside a transaction.
 */
const copiedDrawingAnchor = (
  anchor: DrawingAnchor | undefined,
): DrawingAnchor | undefined =>
  anchor === undefined
    ? undefined
    : {
        ...anchor,
        ...(anchor.simplePosition === undefined
          ? {}
          : { simplePosition: { ...anchor.simplePosition } }),
      };

/**
 * A copy of the inset-slot record, for the reason {@link copiedDrawingAnchor}
 * is copied: ProseMirror keeps object-valued attrs by reference.
 */
const copiedWrapDistanceSlots = (
  slots: WrapDistanceSlots | undefined,
): WrapDistanceSlots | undefined =>
  slots === undefined
    ? undefined
    : {
        ...(slots.drawing === undefined
          ? {}
          : { drawing: { ...slots.drawing } }),
        ...(slots.wrapChild === undefined
          ? {}
          : { wrapChild: { ...slots.wrapChild } }),
      };

/** A copy of the effect-extent slots, for {@link copiedWrapDistanceSlots}'s reason. */
const copiedEffectExtentSlots = (
  slots: EffectExtentSlots | undefined,
): EffectExtentSlots | undefined =>
  slots === undefined
    ? undefined
    : {
        ...(slots.drawing === undefined
          ? {}
          : { drawing: { ...slots.drawing } }),
        ...(slots.wrapChild === undefined
          ? {}
          : { wrapChild: { ...slots.wrapChild } }),
      };

/** The wrap insets of a drawing, keyed by the pixel attribute each becomes. */
const wrapDistanceEmu = (
  wrap: Image["wrap"] | undefined,
): Record<
  "distTop" | "distBottom" | "distLeft" | "distRight",
  number | undefined
> => ({
  distTop: wrap?.distT,
  distBottom: wrap?.distB,
  distLeft: wrap?.distL,
  distRight: wrap?.distR,
});

function convertImage({
  image,
  rawXml,
  rawXmlMode,
  rawImageFingerprint,
  liftedTextBoxes,
  runFormatting,
}: ConvertImageOptions): PMNode {
  // Convert EMU to pixels for proper sizing
  const imageData: { size?: PartialImageSize } = image;
  const imageSize = imageData.size;
  const widthPx = imageSize?.width ? emuToPixels(imageSize.width) : undefined;
  const heightPx = imageSize?.height
    ? emuToPixels(imageSize.height)
    : undefined;

  // Determine wrap type and float direction
  const wrapType = image.wrap.type;
  const wrapText = image.wrap.wrapText;
  const imagePosition: PartialImagePosition | undefined = image.position;
  const hAlign = imagePosition?.horizontal?.alignment;

  // Determine CSS float based on wrap settings
  // In DOCX: wrapText='left' means "text flows on the left" → image is on right → float: right
  //          wrapText='right' means "text flows on the right" → image is on left → float: left
  let cssFloat: "left" | "right" | "none" | undefined;

  if (wrapType === "inline") {
    cssFloat = "none"; // Inline images don't float
  } else if (wrapType === "topAndBottom") {
    cssFloat = "none"; // Block images don't float
  } else if (
    wrapType === "square" ||
    wrapType === "tight" ||
    wrapType === "through"
  ) {
    // These wrap types support text wrapping around the image
    if (wrapText === "left") {
      cssFloat = "right"; // Text on left → image floats right
    } else if (wrapText === "right") {
      cssFloat = "left"; // Text on right → image floats left
    } else {
      // bothSides, largest, or any other wrapText value:
      // use horizontal alignment to determine float
      if (hAlign === "left") {
        cssFloat = "left";
      } else if (hAlign === "right") {
        cssFloat = "right";
      } else {
        cssFloat = "none"; // Center or no alignment → block
      }
    }
  } else {
    // Behind, inFront, etc. - positioned images, no float
    cssFloat = "none";
  }

  // Determine display mode for CSS.
  //
  // - inline           → inline run, participates in flow
  // - topAndBottom     → block image, takes its own line
  // - behind / inFront → float (anchored at absolute coords; the page-level
  //   layer paints them, so they must be lifted out of the paragraph flow
  //   even though they don't carve a text-wrap exclusion zone)
  // - square / tight / through with cssFloat → float
  // - everything else (centered etc.) → block
  let displayMode: "inline" | "block" | "float";
  if (wrapType === "inline") {
    displayMode = "inline";
  } else if (wrapType === "topAndBottom") {
    displayMode = "block";
  } else if (wrapType === "behind" || wrapType === "inFront") {
    displayMode = "float";
  } else if (cssFloat !== "none") {
    displayMode = "float";
  } else {
    displayMode = "block";
  }

  const transformAttrs = authoredTransformAttrs(image.transform);

  // Convert wrap distances from EMU to pixels for margins
  const distTop =
    image.wrap.distT != null ? emuToPixels(image.wrap.distT) : undefined;
  const distBottom =
    image.wrap.distB != null ? emuToPixels(image.wrap.distB) : undefined;
  const distLeft =
    image.wrap.distL != null ? emuToPixels(image.wrap.distL) : undefined;
  const distRight =
    image.wrap.distR != null ? emuToPixels(image.wrap.distR) : undefined;

  // Build position data for floating images
  let position:
    | {
        horizontal?: {
          relativeTo?: string;
          posOffset?: number;
          align?: string;
        };
        vertical?: { relativeTo?: string; posOffset?: number; align?: string };
      }
    | undefined;
  if (imagePosition) {
    position = {};
    if (imagePosition.horizontal) {
      const h: { relativeTo?: string; posOffset?: number; align?: string } = {
        relativeTo: imagePosition.horizontal.relativeTo,
      };
      if (imagePosition.horizontal.posOffset !== undefined) {
        h.posOffset = imagePosition.horizontal.posOffset;
      }
      if (imagePosition.horizontal.alignment) {
        h.align = imagePosition.horizontal.alignment;
      }
      position.horizontal = h;
    }

    if (imagePosition.vertical) {
      const v: { relativeTo?: string; posOffset?: number; align?: string } = {
        relativeTo: imagePosition.vertical.relativeTo,
      };
      if (imagePosition.vertical.posOffset !== undefined) {
        v.posOffset = imagePosition.vertical.posOffset;
      }
      if (imagePosition.vertical.alignment) {
        v.align = imagePosition.vertical.alignment;
      }
      position.vertical = v;
    }
  }

  // Convert outline to border attrs
  let borderWidth: number | undefined;
  let borderColor: string | undefined;
  let borderStyle: string | undefined;
  if (image.outline && image.outline.width) {
    borderWidth = emuToStrokePixels(image.outline.width);
    if (image.outline.color?.rgb) {
      borderColor = `#${image.outline.color.rgb}`;
    }
    borderStyle = cssBorderStyleForDash(image.outline.dash);
  }

  return schema.node("image", {
    src: image.src || "",
    // The descriptor travels, the raster does not: reading this attr never
    // builds one, so projecting a document into the editor costs nothing per
    // diagram beyond the shapes the parse already read.
    preview: image.preview,
    docPrName: image.docPrName,
    pictureNames:
      image.pictureNames === undefined ? undefined : { ...image.pictureNames },
    alt: image.alt,
    title: image.title,
    width: widthPx,
    height: heightPx,
    rId: image.rId,
    wrapType,
    displayMode,
    cssFloat,
    ...transformAttrs,
    // eigenpal #424 (opacity render pipeline). PR #513 added Image.opacity
    // on the model; thread it onto the PM node so the layout-bridge and
    // painter can honor it.
    opacity: image.opacity,
    brightness: image.effects?.brightness,
    contrast: image.effects?.contrast,
    distTop,
    distBottom,
    distLeft,
    distRight,
    // eigenpal #424: thread wp:srcRect crop fractions through PM attrs.
    cropTop: image.crop?.top,
    cropRight: image.crop?.right,
    cropBottom: image.crop?.bottom,
    cropLeft: image.crop?.left,
    // wp:effectExtent stays in EMU: nothing renders it and emuToPixels rounds.
    paddingTop: image.padding?.top,
    paddingRight: image.padding?.right,
    paddingBottom: image.padding?.bottom,
    paddingLeft: image.padding?.left,
    position,
    anchor: copiedDrawingAnchor(image.anchor),
    wrapDistanceSlots: copiedWrapDistanceSlots(image.wrap.distanceSlots),
    wrapEffectExtentSlots: copiedEffectExtentSlots(
      image.wrap.effectExtentSlots,
    ),
    wrapPolygon: copiedWrapPolygon(image.wrap.polygon),
    // Two facts, carried separately: a decorative image is displayed and
    // skipped by assistive technology, a hidden one is not displayed.
    decorative: image.decorative,
    hidden: image.hidden,
    // Copy: ProseMirror keeps array-valued attrs by reference.
    docPrExtensions: image.docPrExtensions
      ? [...image.docPrExtensions]
      : undefined,
    // Copy: ProseMirror keeps object-valued attrs by reference, so sharing this
    // with the source Image would let a mutation of either reach the other
    // outside a transaction. `position` below is already built fresh.
    frameLocks: image.frameLocks ? { ...image.frameLocks } : undefined,
    borderWidth,
    // The pixel values above are lossy; `fromProseDoc` writes these back while
    // the pixels still project from them.
    _docxAuthoredEmu: authoredEmuAttrs({
      width: imageSize?.width,
      height: imageSize?.height,
      borderWidth: image.outline?.width,
      ...wrapDistanceEmu(image.wrap),
    }),
    borderColor,
    borderStyle,
    wrapText,
    hlinkHref: image.hlinkHref,
    hlinkRId: image.hlinkRId,
    // Copy: ProseMirror keeps object-valued attrs by reference.
    hlinkClickSource: image.hlinkClickSource
      ? { ...image.hlinkClickSource }
      : undefined,
    hlinkHoverXml: image.hlinkHoverXml,
    docPrId: image.id,
    _docxRawXml: rawXml,
    _docxRawXmlMode: rawXmlMode,
    _docxRawImageFingerprint: rawImageFingerprint,
    // Copy: ProseMirror keeps object-valued attrs by reference.
    _docxLiftedTextBoxes:
      liftedTextBoxes === undefined
        ? undefined
        : copyLiftedTextBoxes(liftedTextBoxes),
    _docxObjectPreview:
      rawXml !== undefined &&
      /<(?:[A-Za-z_][\w.-]*:)?object(?:\s|>)/u.test(rawXml),
    _docxRunFormatting: runFormatting,
  });
}

/**
 * Convert a Hyperlink to ProseMirror nodes with link mark
 *
 * @param hyperlink - The hyperlink to convert
 * @param options - Formatting, source identity, and extracted text-box anchors
 */
type ConvertHyperlinkOptions = {
  getInheritedRunFormatting: RunFormattingResolver;
  styleResolver: StyleEngine | null | undefined;
  hyperlinkIndex: number;
  textBoxAnchors: ReadonlyMap<Shape, string> | undefined;
  runScope: RunConversionScope;
  openCommentIds: Set<number>;
};

function convertHyperlink(
  hyperlink: Hyperlink,
  {
    getInheritedRunFormatting,
    styleResolver,
    hyperlinkIndex,
    textBoxAnchors,
    runScope,
    openCommentIds,
  }: ConvertHyperlinkOptions,
): PMNode[] {
  const nodes: PMNode[] = [];

  // Create link mark — internal anchors use #bookmarkName format
  const href =
    hyperlink.href || (hyperlink.anchor ? `#${hyperlink.anchor}` : "");
  const linkMark = schema.mark("hyperlink", {
    href,
    anchor: hyperlink.anchor,
    tooltip: hyperlink.tooltip,
    rId: hyperlink.rId,
    target: hyperlink.target,
    history: hyperlink.history,
    docLocation: hyperlink.docLocation,
    _docxHyperlinkIndex: hyperlinkIndex,
  } as const satisfies Record<RecordField<HyperlinkAttrs>, unknown>);

  // A wrapper authored inside the link rides its leaves as the `inlineWrapper`
  // mark. Its provenance says which suffix of the wrapper stack belongs below
  // this link, so a wrapper around a link remains distinct from a link around
  // a wrapper when the save leg rebuilds the model.
  for (const { content: child, stack } of withInlineWrapperStacks(
    hyperlink.children,
  )) {
    const childNodes: PMNode[] = [];
    let commentsAlreadyApplied = false;
    switch (child.type) {
      case "commentRangeStart":
        openCommentIds.add(child.id);
        childNodes.push(
          schema.node(
            COMMENT_RANGE_BOUNDARY_NODE_NAME,
            { marker: child },
            undefined,
            [linkMark],
          ),
        );
        commentsAlreadyApplied = true;
        break;
      case "commentRangeEnd":
        openCommentIds.delete(child.id);
        childNodes.push(
          schema.node(
            COMMENT_RANGE_BOUNDARY_NODE_NAME,
            { marker: child },
            undefined,
            [linkMark],
          ),
        );
        commentsAlreadyApplied = true;
        break;
      case "commentReference":
        childNodes.push(
          schema.node("commentReference", { commentId: child.id }, undefined, [
            linkMark,
          ]),
        );
        break;
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
        childNodes.push(
          schema.node(
            MOVE_RANGE_BOUNDARY_NODE_NAME,
            { marker: child },
            undefined,
            [linkMark],
          ),
        );
        break;
      case "bookmarkStart":
        childNodes.push(
          schema.node(
            "bookmarkBoundary",
            {
              type: "start",
              id: child.id,
              name: child.name,
              colFirst: child.colFirst,
              colLast: child.colLast,
              displacedByCustomXml: child.displacedByCustomXml,
            },
            undefined,
            [linkMark],
          ),
        );
        break;
      case "bookmarkEnd":
        childNodes.push(
          schema.node(
            "bookmarkBoundary",
            {
              type: "end",
              id: child.id,
              displacedByCustomXml: child.displacedByCustomXml,
            },
            undefined,
            [linkMark],
          ),
        );
        break;
      // The same opaque atom the paragraph level uses, carrying the link
      // mark: markup authored inside a `w:hyperlink` is accepted, rejected
      // and moved with the link rather than beside it.
      case "preservedInline":
        childNodes.push(preservedInlineNode(child).mark([linkMark]));
        break;
      case "run": {
        // Merge style formatting with run's inline formatting
        const inheritedFormatting = getInheritedRunFormatting(child.formatting);
        const { marks: runMarks, mergedFormatting } = buildRunMarks({
          runFormatting: child.formatting,
          inherited: inheritedFormatting,
          styleResolver,
          createMark: runScope.createMark,
        });
        if (child.propertyChanges && child.propertyChanges.length > 0) {
          runMarks.push(runPropertyChangeMark(child.propertyChanges));
        }
        const identity = runIdentityMark(child, runScope.nextRunIdentityId);
        if (identity) {
          runMarks.push(identity);
        }
        // Add link mark to run marks
        const allMarks = [...runMarks, linkMark];

        // Delegate to convertRunContent so tabs/breaks/fields/symbols inside
        // a hyperlink round-trip (eigenpal #566). The earlier text-only loop
        // silently dropped TOC entries' tab between title and page number,
        // collapsing the right-aligned page number flush against the title.
        for (const content of child.content) {
          childNodes.push(
            ...convertRunContent({
              content,
              marks: allMarks,
              formatting: mergedFormatting,
              textBoxAnchors,
              authoredFormatting: child.formatting,
              nextHyphenElementId: runScope.nextHyphenElementId,
              nextNoteReferenceOccurrenceId:
                runScope.nextNoteReferenceOccurrenceId,
            }),
          );
        }
        break;
      }
      // A field the link holds whole: the field atom carries the link mark,
      // as the runs beside it do. Its result is runs only, so it opens no
      // link of its own.
      case "complexField": {
        const fieldNode = convertField(child, {
          getInheritedRunFormatting,
          styleResolver,
          nextHyperlinkInstanceIndex: () =>
            panic("A complex field result holds no hyperlink."),
          runScope,
          textBoxAnchors,
          openCommentIds,
        });
        if (fieldNode)
          childNodes.push(fieldNode.mark(linkMark.addToSet(fieldNode.marks)));
        commentsAlreadyApplied = true;
        break;
      }
      // `Hyperlink["children"]` holds the four above and the wrapper the lift
      // has already taken off, and a wrapper inside the link holds what the
      // link holds, because both read the link's handler map.
      default:
        break;
    }
    const wrappedNodes = withInlineWrapperMark(childNodes, stack, {
      hyperlinkIndex,
      stackStart: 0,
    });
    nodes.push(
      ...(commentsAlreadyApplied
        ? wrappedNodes
        : applyCommentMarks(wrappedNodes, openCommentIds)),
    );
  }

  return nodes;
}

// ============================================================================
// SHAPE CONVERSION
// ============================================================================

/**
 * Convert a Shape to a ProseMirror shape node (inline SVG)
 */
function convertShape(shape: Shape, runFormatting?: TextFormatting): PMNode {
  const shapeData: { size?: Partial<Shape["size"]> } = shape;
  const shapeSize = shapeData.size;
  const widthPx = shapeSize?.width ? emuToPixels(shapeSize.width) : 100;
  const heightPx = shapeSize?.height ? emuToPixels(shapeSize.height) : 80;
  const shapeAttrs: { shapeType?: Shape["shapeType"] } = shape;

  let outlineWidth: number | undefined;
  let outlineStyle: string | undefined = "none";
  let outlineCap: NonNullable<Shape["outline"]>["cap"] | undefined;
  let outlineJoin: NonNullable<Shape["outline"]>["join"] | undefined;
  let outlineHeadEnd: NonNullable<Shape["outline"]>["headEnd"] | undefined;
  let outlineTailEnd: NonNullable<Shape["outline"]>["tailEnd"] | undefined;
  if (shape.outline) {
    if (shape.outline.width) {
      outlineWidth = emuToStrokePixels(shape.outline.width);
    }
    outlineStyle = outlineAttrForDash(shape.outline.dash);
    outlineCap = shape.outline.cap;
    outlineJoin = shape.outline.join;
    outlineHeadEnd = shape.outline.headEnd;
    outlineTailEnd = shape.outline.tailEnd;
  } else {
    outlineWidth = 0;
  }

  const transformAttrs = authoredTransformAttrs(shape.transform);

  const wrapType = shape.wrap?.type ?? "inline";
  const displayMode = wrapType === "inline" ? "inline" : "float";
  let cssFloat: "left" | "right" | "none" = "none";
  if (shape.wrap?.wrapText === "left") {
    cssFloat = "right";
  } else if (shape.wrap?.wrapText === "right") {
    cssFloat = "left";
  }

  let position: ImagePositionAttrs | undefined;
  if (shape.position) {
    position = {
      horizontal: {
        relativeTo: shape.position.horizontal.relativeTo,
        ...(shape.position.horizontal.posOffset !== undefined
          ? { posOffset: shape.position.horizontal.posOffset }
          : {}),
        ...(shape.position.horizontal.alignment
          ? { align: shape.position.horizontal.alignment }
          : {}),
      },
      vertical: {
        relativeTo: shape.position.vertical.relativeTo,
        ...(shape.position.vertical.posOffset !== undefined
          ? { posOffset: shape.position.vertical.posOffset }
          : {}),
        ...(shape.position.vertical.alignment
          ? { align: shape.position.vertical.alignment }
          : {}),
      },
    };
  }

  return schema.node("shape", {
    _docxRunFormatting: runFormatting,
    shapeType: shapeAttrs.shapeType ?? "rect",
    geometryAdjustments:
      shape.geometryAdjustments === undefined
        ? undefined
        : JSON.stringify(shape.geometryAdjustments),
    shapeId: shape.id,
    shapeName: shape.name,
    anchor: copiedDrawingAnchor(shape.anchor),
    wrapDistanceSlots: copiedWrapDistanceSlots(shape.wrap?.distanceSlots),
    wrapEffectExtentSlots: copiedEffectExtentSlots(
      shape.wrap?.effectExtentSlots,
    ),
    wrapPolygon: copiedWrapPolygon(shape.wrap?.polygon),
    alt: shape.alt,
    title: shape.title,
    width: widthPx,
    height: heightPx,
    // The pixels above and the wrap insets below are lossy; `fromProseDoc`
    // writes these back while the pixels still project from them.
    _docxAuthoredEmu: authoredEmuAttrs({
      width: shapeSize?.width,
      height: shapeSize?.height,
      outlineWidth: shape.outline?.width,
      ...wrapDistanceEmu(shape.wrap),
    }),
    fill: copiedDrawingPaint(shape.fill),
    outlineWidth,
    outlineColor: copiedDrawingPaint(shape.outline?.color),
    outlineStyle,
    outlineCap,
    outlineJoin,
    outlineHeadEnd,
    outlineTailEnd,
    ...transformAttrs,
    displayMode,
    cssFloat,
    wrapType,
    wrapText: shape.wrap?.wrapText,
    distTop:
      shape.wrap?.distT !== undefined
        ? emuToPixels(shape.wrap.distT)
        : undefined,
    distBottom:
      shape.wrap?.distB !== undefined
        ? emuToPixels(shape.wrap.distB)
        : undefined,
    distLeft:
      shape.wrap?.distL !== undefined
        ? emuToPixels(shape.wrap.distL)
        : undefined,
    distRight:
      shape.wrap?.distR !== undefined
        ? emuToPixels(shape.wrap.distR)
        : undefined,
    position,
  });
}

// ============================================================================
// TEXT BOX CONVERSION
// ============================================================================

/**
 * Convert a paragraph block to PM nodes, extracting text boxes as sibling nodes.
 * Skips ghost empty paragraphs that only contained text box drawings.
 */
type ConvertParagraphWithTextBoxesOptions = {
  textBoxGroupId: string;
  context: TableConversionContext;
  extraRunFormatting?: DeepReadonly<TextFormatting>;
  preserveEmptyWrapper?: boolean;
  tableParagraphOverlay?: TableCellParagraphSpacingOverlay;
};

function convertParagraphWithTextBoxes(
  block: Paragraph,
  styleResolver: StyleEngine | null,
  {
    textBoxGroupId,
    context,
    extraRunFormatting,
    preserveEmptyWrapper,
    tableParagraphOverlay,
  }: ConvertParagraphWithTextBoxesOptions,
): PMNode[] {
  const { textBoxes, textBoxAnchors } = extractTextBoxesFromParagraph(
    block,
    textBoxGroupId,
  );
  // The group id reaches the nodes only through the boxes and their anchors.
  if (textBoxes.length > 0) context.placedTextBoxGroup?.();
  const pmParagraph = convertParagraph(
    block,
    styleResolver,
    context,
    extraRunFormatting,
    tableParagraphOverlay,
    textBoxAnchors,
  );
  const nodes: PMNode[] = [];
  const isEmptyAfterExtraction =
    textBoxes.length > 0 && !hasContentBesidesTextBoxAnchors(pmParagraph);
  const keepWrapperParagraph =
    isEmptyAfterExtraction &&
    (preserveEmptyWrapper === true ||
      hasParagraphBoundaryPayload(block, pmParagraph));
  if (!isEmptyAfterExtraction || keepWrapperParagraph) {
    nodes.push(pmParagraph);
  }
  const standalone = isEmptyAfterExtraction && !keepWrapperParagraph;
  for (const [
    index,
    { textBox, alternateContent, anchorId, trackedChange, inlineSdts },
  ] of textBoxes.entries()) {
    const textBoxNode = convertTextBox(textBox, styleResolver, {
      placement: standalone ? "standalone" : "inlineWithPrevious",
      groupId: textBoxGroupId,
      anchorId,
      context,
      trackedChange,
      inlineSdts,
      // The host paragraph is gone from the projection, so the first node of
      // the group speaks for it: `fromProseDoc` rebuilds one paragraph for a
      // group and puts the remainder back on it. Only the first, or a group
      // of three boxes would claim the same authored attributes three times.
      ...(standalone && index === 0 && block.preservedAttributes
        ? { hostPreservedAttributes: block.preservedAttributes }
        : {}),
      // Likewise its paragraph properties: an inline drawing is run content
      // of its `w:p`, whose spacing and alignment still place the box.
      ...(standalone && index === 0
        ? { hostParagraph: hostParagraphAttrs(pmParagraph.attrs) }
        : {}),
    });
    nodes.push(
      withAlternateContent(
        textBoxNode,
        alternateContent?.verbatimXml,
        alternateContent,
      ),
    );
  }
  return nodes;
}

/**
 * The host paragraph's attributes without its identity. The node may be
 * copied, and a copy must not make a second claim on the same `w:p`; the
 * attribute remainder travels in the node's own `_preservedAttributes`.
 */
export function hostParagraphAttrs(
  attrs: PMNode["attrs"],
): NonNullable<TextBoxAttrs["_docxHostParagraph"]> {
  const {
    paraId: _paraId,
    textId: _textId,
    idStability: _idStability,
    _preservedAttributes,
    ...host
  } = proseParagraphAttrsWithoutPropertySource(attrs);
  return host;
}

function hasContentBesidesTextBoxAnchors(paragraph: PMNode): boolean {
  let hasContent = false;
  paragraph.descendants((node) => {
    if (node.type.name === "textBoxAnchor") {
      return false;
    }
    if (node.type.name === "sdt") {
      if (node.childCount === 0) {
        hasContent = true;
      }
      return !hasContent;
    }
    hasContent = true;
    return false;
  });
  return hasContent;
}

function hasParagraphBoundaryPayload(
  block: Paragraph,
  pmParagraph: PMNode,
): boolean {
  const bookmarks = pmParagraph.attrs["bookmarks"];
  const emptyHyperlinks = pmParagraph.attrs["_emptyHyperlinks"];
  return Boolean(
    block.sectionProperties ||
    block.propertyChanges?.length ||
    (Array.isArray(bookmarks) && bookmarks.length > 0) ||
    (Array.isArray(emptyHyperlinks) && emptyHyperlinks.length > 0),
  );
}

/**
 * Extract text boxes from paragraph runs.
 * Text boxes appear as ShapeContent where the shape has textBody.
 */
type ExtractedTextBox = {
  textBox: TextBox;
  alternateContent: ShapeContent["alternateContent"];
  anchorId: string;
  trackedChange: NonNullable<TextBoxAttrs["_docxTrackedChange"]> | undefined;
  inlineSdts: NonNullable<TextBoxAttrs["_docxInlineSdts"]>;
};

type TextBoxExtractionContext = {
  trackedChange?: NonNullable<TextBoxAttrs["_docxTrackedChange"]>;
  inlineSdts: NonNullable<TextBoxAttrs["_docxInlineSdts"]>;
};

type ExtractTextBoxesResult = {
  textBoxes: readonly ExtractedTextBox[];
  textBoxAnchors: ReadonlyMap<Shape, string>;
};

const NO_EXTRACTED_TEXT_BOXES: ExtractTextBoxesResult = {
  textBoxes: [],
  textBoxAnchors: new Map(),
};

function extractTextBoxesFromParagraph(
  paragraph: Paragraph,
  textBoxGroupId: string,
): ExtractTextBoxesResult {
  if (!mayContainTextBox(paragraph)) {
    return NO_EXTRACTED_TEXT_BOXES;
  }

  return extractTextBoxes(paragraph, textBoxGroupId);
}

type VisitTextBoxRunsOptions = {
  items: readonly ParagraphContent[];
  context: TextBoxExtractionContext;
  visitRun: (run: Run, context: TextBoxExtractionContext) => boolean;
};

/** Walk the same projected child inventory for the fast path and collector. */
function visitTextBoxRuns({
  items,
  context,
  visitRun,
}: VisitTextBoxRunsOptions): boolean {
  for (const item of items) {
    if (item.type === "run") {
      if (visitRun(item, context)) return true;
      continue;
    }
    if (item.type === "complexField") {
      for (const run of item.fieldResult) {
        if (visitRun(run, context)) return true;
      }
      continue;
    }
    if (item.type === "simpleField") {
      if (visitTextBoxRuns({ items: item.content, context, visitRun }))
        return true;
      continue;
    }
    if (
      item.type === "insertion" ||
      item.type === "deletion" ||
      item.type === "moveFrom" ||
      item.type === "moveTo"
    ) {
      const trackedChange = {
        type: item.type,
        info: item.info,
      } as const satisfies NonNullable<TextBoxAttrs["_docxTrackedChange"]>;
      if (
        visitTextBoxRuns({
          items: item.content,
          context: { ...context, trackedChange },
          visitRun,
        })
      ) {
        return true;
      }
      continue;
    }
    if (item.type === "inlineSdt") {
      const inlineSdts = [
        ...context.inlineSdts,
        sdtAttrsFromProperties(item.properties),
      ];
      if (
        visitTextBoxRuns({
          items: item.content,
          context: { ...context, inlineSdts },
          visitRun,
        })
      ) {
        return true;
      }
      continue;
    }
    if (item.type === "hyperlink") {
      if (visitTextBoxRuns({ items: item.children, context, visitRun }))
        return true;
      continue;
    }
    if (item.type === "inlineWrapper") {
      if (visitTextBoxRuns({ items: item.content, context, visitRun }))
        return true;
    }
  }
  return false;
}

function mayContainTextBox(paragraph: Paragraph): boolean {
  return visitTextBoxRuns({
    items: paragraph.content,
    context: { inlineSdts: [] },
    visitRun: (run) =>
      run.content.some(
        (content) => content.type === "shape" && content.shape.textBody,
      ),
  });
}

function extractTextBoxes(
  paragraph: Paragraph,
  textBoxGroupId: string,
): ExtractTextBoxesResult {
  const textBoxes: ExtractedTextBox[] = [];
  const textBoxAnchors = new Map<Shape, string>();
  visitTextBoxRuns({
    items: paragraph.content,
    context: { inlineSdts: [] },
    visitRun: (run, context) => {
      for (const runContent of run.content) {
        if (runContent.type !== "shape" || !runContent.shape.textBody) {
          continue;
        }
        const anchorId = `${textBoxGroupId}:${textBoxes.length}`;
        textBoxAnchors.set(runContent.shape, anchorId);
        textBoxes.push({
          textBox: textBoxFromShape(
            runContent.shape,
            runContent.shape.textBody,
          ),
          alternateContent:
            replayableShapeAlternateContent(runContent) === undefined
              ? undefined
              : runContent.alternateContent,
          anchorId,
          trackedChange: context.trackedChange,
          inlineSdts: context.inlineSdts,
        });
      }
      return false;
    },
  });

  return {
    textBoxes,
    textBoxAnchors,
  };
}

function textBoxFromShape(shape: Shape, textBody: ShapeTextBody): TextBox {
  const textBox: TextBox = {
    type: "textBox",
    size: shape.size,
    content: textBody.content,
  };
  if (shape.id) {
    textBox.id = shape.id;
  }
  if (shape.presetGeometry) {
    textBox.shapeType = shape.presetGeometry;
  } else if (shape.shapeType !== "textBox" && shape.shapeType !== "rect") {
    textBox.shapeType = shape.shapeType;
  }
  if (shape.geometryAdjustments) {
    textBox.geometryAdjustments = shape.geometryAdjustments;
  }
  // `""` is a name someone wrote, so presence is the test, not truthiness.
  if (shape.name !== undefined) {
    textBox.name = shape.name;
  }
  if (shape.alt !== undefined) {
    textBox.alt = shape.alt;
  }
  if (shape.title !== undefined) {
    textBox.title = shape.title;
  }
  if (shape.position) {
    textBox.position = shape.position;
  }
  if (shape.wrap) {
    textBox.wrap = shape.wrap;
  }
  if (shape.anchor) {
    textBox.anchor = shape.anchor;
  }
  if (shape.fill) {
    textBox.fill = shape.fill;
  }
  if (shape.outline) {
    textBox.outline = shape.outline;
  }
  if (shape.transform) {
    textBox.transform = shape.transform;
  }
  if (textBody.margins) {
    textBox.margins = textBody.margins;
  }
  if (textBody.autoFit) {
    textBox.autoFit = textBody.autoFit;
  }
  if (textBody.textWrap) {
    textBox.textWrap = textBody.textWrap;
  }
  if (textBody.anchor) {
    textBox.verticalAlign = textBody.anchor;
  }
  if (textBody.wordArt) {
    textBox.wordArt = textBody.wordArt;
  }
  if (shape.groupChild) {
    textBox.groupChild = shape.groupChild;
  }
  return textBox;
}

/**
 * Convert a TextBox to a ProseMirror textBox node
 */
function convertTextBox(
  textBox: TextBox,
  styleResolver: StyleEngine | null,
  options: {
    placement?: "standalone" | "inlineWithPrevious";
    groupId?: string;
    anchorId: string;
    context: TableConversionContext;
    trackedChange: NonNullable<TextBoxAttrs["_docxTrackedChange"]> | undefined;
    inlineSdts: NonNullable<TextBoxAttrs["_docxInlineSdts"]>;
    /** The host `w:p`'s attribute remainder, when this node stands in for it. */
    hostPreservedAttributes?: PreservedAttribute[];
    /** The host `w:p`'s paragraph attributes, when this node stands in for it. */
    hostParagraph?: TextBoxAttrs["_docxHostParagraph"];
  },
): PMNode {
  reportTextBoxPageBreakRun(
    textBox.content,
    options.context.pageBreakRunSourceDescendants,
    options.context.warnPageBreakProjection,
  );

  const textBoxData: { size?: Partial<TextBox["size"]> } = textBox;
  const textBoxSize = textBoxData.size;
  const widthPx = textBoxSize?.width ? emuToPixels(textBoxSize.width) : 200;
  const heightPx = textBoxSize?.height
    ? emuToPixels(textBoxSize.height)
    : undefined;

  // Convert outline
  const outlineEmu = textBox.outline?.width ?? 0;
  const outlineWidth =
    outlineEmu === 0 ? undefined : emuToStrokePixels(outlineEmu);
  const outlineStyle = outlineAttrForDash(textBox.outline?.dash);

  const transformAttrs = authoredTransformAttrs(textBox.transform);

  // Convert margins from EMU to pixels. A margin the source did not author
  // stays absent: minting the default here wrote it back as an authored inset
  // (`shape.textBody.margins.top: absent became N`), and every consumer of the
  // attr already resolves absence against `DEFAULT_TEXTBOX_MARGINS`.
  const marginTop =
    textBox.margins?.top !== undefined
      ? emuToPixels(textBox.margins.top)
      : undefined;
  const marginBottom =
    textBox.margins?.bottom !== undefined
      ? emuToPixels(textBox.margins.bottom)
      : undefined;
  const marginLeft =
    textBox.margins?.left !== undefined
      ? emuToPixels(textBox.margins.left)
      : undefined;
  const marginRight =
    textBox.margins?.right !== undefined
      ? emuToPixels(textBox.margins.right)
      : undefined;

  // Convert text box content to PM nodes.
  //
  // `w:txbxContent` is a story of its own: a comment range open in the body
  // does not cover what the box holds, and a marker inside the box does not
  // close it. Carrying the body's open set in would mark the box's text, and
  // the save would then write a second range for that comment id inside the
  // box; carrying the box's markers out would close a body range at the box.
  const textBoxContext = {
    ...options.context,
    openCommentIds: new Set<number>(),
  };
  const convertBoxBlocks = (blocks: readonly BlockContent[]): PMNode[] => {
    const nodes: PMNode[] = [];
    for (const block of blocks) {
      switch (block.type) {
        case "paragraph":
          nodes.push(
            ...convertParagraphWithTextBoxes(block, styleResolver, {
              textBoxGroupId: textBoxContext.nextTextBoxGroupId(),
              context: textBoxContext,
            }),
          );
          break;
        case "table":
          nodes.push(convertTable(block, styleResolver, textBoxContext));
          break;
        case "blockSdt":
          nodes.push(convertBlockSdt(block, convertBoxBlocks));
          break;
        case "blockCustomXml":
          nodes.push(convertBlockCustomXml(block, convertBoxBlocks));
          break;
        case "preservedBlock":
          nodes.push(convertPreservedBlock(block));
          break;
        case "bookmarkStart":
        case "bookmarkEnd":
          nodes.push(convertBlockBookmarkBoundary(block));
          break;
        case "commentRangeStart":
        case "commentRangeEnd":
          nodes.push(
            convertBlockCommentRangeBoundary(
              block,
              textBoxContext.openCommentIds,
            ),
          );
          break;
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          nodes.push(convertBlockMoveRangeBoundary(block));
          break;
        default: {
          const unreachable: never = block;
          return unreachable;
        }
      }
    }
    return nodes;
  };
  const contentNodes = convertBoxBlocks(textBox.content);

  // Ensure at least one paragraph
  if (contentNodes.length === 0) {
    contentNodes.push(schema.node("paragraph", {}, []));
  }

  // Map wrap settings into the PM textBox attrs so the page renderer can
  // build floating exclusion rects for body text wrapping (eigenpal #474).
  // Mirrors the float/displayMode derivation used by `convertImage` above.
  const wrapType = textBox.wrap?.type;
  const wrapText = textBox.wrap?.wrapText;
  const hAlign = textBox.position?.horizontal.alignment;
  let position: ImagePositionAttrs | undefined;
  if (textBox.position) {
    position = {
      horizontal: {
        relativeTo: textBox.position.horizontal.relativeTo,
        ...(textBox.position.horizontal.posOffset !== undefined
          ? { posOffset: textBox.position.horizontal.posOffset }
          : {}),
        ...(textBox.position.horizontal.alignment
          ? { align: textBox.position.horizontal.alignment }
          : {}),
      },
      vertical: {
        relativeTo: textBox.position.vertical.relativeTo,
        ...(textBox.position.vertical.posOffset !== undefined
          ? { posOffset: textBox.position.vertical.posOffset }
          : {}),
        ...(textBox.position.vertical.alignment
          ? { align: textBox.position.vertical.alignment }
          : {}),
      },
    };
  }

  let cssFloat: "left" | "right" | "none" | undefined;
  if (wrapType === undefined || wrapType === "inline") {
    cssFloat = "none";
  } else if (wrapType === "topAndBottom") {
    cssFloat = "none";
  } else if (
    wrapType === "square" ||
    wrapType === "tight" ||
    wrapType === "through"
  ) {
    if (wrapText === "left") {
      cssFloat = "right";
    } else if (wrapText === "right") {
      cssFloat = "left";
    } else if (hAlign === "left") {
      cssFloat = "left";
    } else if (hAlign === "right") {
      cssFloat = "right";
    } else {
      cssFloat = "none";
    }
  } else {
    cssFloat = "none";
  }

  let displayMode: "inline" | "block" | "float";
  if (wrapType === undefined || wrapType === "inline") {
    displayMode = "inline";
  } else if (wrapType === "topAndBottom") {
    displayMode = "block";
  } else if (wrapType === "behind" || wrapType === "inFront") {
    displayMode = "float";
  } else if (cssFloat !== "none") {
    displayMode = "float";
  } else {
    displayMode = "block";
  }

  // Presence, not truthiness: an authored inset of 0 is a value, and testing
  // it for truth dropped it on save (`shape.wrap.distB: N became absent`).
  const distTop =
    textBox.wrap?.distT !== undefined
      ? emuToPixels(textBox.wrap.distT)
      : undefined;
  const distBottom =
    textBox.wrap?.distB !== undefined
      ? emuToPixels(textBox.wrap.distB)
      : undefined;
  const distLeft =
    textBox.wrap?.distL !== undefined
      ? emuToPixels(textBox.wrap.distL)
      : undefined;
  const distRight =
    textBox.wrap?.distR !== undefined
      ? emuToPixels(textBox.wrap.distR)
      : undefined;

  return schema.node(
    "textBox",
    {
      width: widthPx,
      height: heightPx,
      // The pixel values here are lossy; `fromProseDoc` writes these back
      // while the pixels still project from them.
      _docxAuthoredEmu: authoredEmuAttrs({
        width: textBoxSize?.width,
        height: textBoxSize?.height,
        outlineWidth: textBox.outline?.width,
        marginTop: textBox.margins?.top,
        marginBottom: textBox.margins?.bottom,
        marginLeft: textBox.margins?.left,
        marginRight: textBox.margins?.right,
        ...wrapDistanceEmu(textBox.wrap),
      }),
      anchor: copiedDrawingAnchor(textBox.anchor),
      wrapDistanceSlots: copiedWrapDistanceSlots(textBox.wrap?.distanceSlots),
      wrapEffectExtentSlots: copiedEffectExtentSlots(
        textBox.wrap?.effectExtentSlots,
      ),
      wrapPolygon: copiedWrapPolygon(textBox.wrap?.polygon),
      autoFit: textBox.autoFit,
      wordArt: textBox.wordArt,
      textWrap: textBox.textWrap,
      verticalAlign: textBox.verticalAlign,
      textBoxId: textBox.id,
      textBoxName: textBox.name,
      alt: textBox.alt,
      title: textBox.title,
      fill: copiedDrawingPaint(textBox.fill),
      outlineWidth,
      outlineColor: copiedDrawingPaint(textBox.outline?.color),
      outlineStyle,
      shapeType: textBox.shapeType,
      geometryAdjustments:
        textBox.geometryAdjustments === undefined
          ? undefined
          : JSON.stringify(textBox.geometryAdjustments),
      ...transformAttrs,
      marginTop,
      marginBottom,
      marginLeft,
      marginRight,
      displayMode,
      cssFloat,
      wrapType: wrapType ?? "inline",
      wrapText,
      distTop,
      distBottom,
      distLeft,
      distRight,
      position,
      _docxPlacement: options.placement,
      _docxGroupId: options.groupId,
      _docxAnchorId: options.anchorId,
      _docxGroupChild: textBox.groupChild,
      _docxTextBodyContentState:
        textBox.content.length === 0
          ? { type: "source-empty" }
          : { type: "authored" },
      _docxTrackedChange: options.trackedChange,
      _docxInlineSdts:
        options.inlineSdts.length > 0 ? options.inlineSdts : undefined,
      _preservedAttributes: options.hostPreservedAttributes,
      _docxHostParagraph: options.hostParagraph,
    },
    contentNodes,
  );
}

/**
 * Convert HeaderFooter content (array of Paragraph/Table blocks) to a ProseMirror document.
 * Used for editing headers/footers in their own ProseMirror editor and for
 * the unified header/footer render pipeline (see
 * `core/layout-bridge/headerFooterLayout.ts`). Package numbering definitions
 * recompute list rendering for direct paragraphs and nested table content.
 */
export function headerFooterToProseDoc(
  content: BlockContent[],
  options?: ToProseDocOptions,
): PMNode {
  const nodes: PMNode[] = [];
  const styleResolver = options?.styles
    ? createStyleEngine(options.styles)
    : null;
  const theme = options?.theme ?? null;
  const nextTextBoxGroupId = createTextBoxGroupIdFactory();
  const nextHyperlinkInstanceIndex = createHyperlinkInstanceIndexAllocator();
  const nextNoteReferenceOccurrenceId =
    createNoteReferenceOccurrenceAllocator();
  const pairedBookmarkIds = collectPairedBookmarkIds(content);
  const conversionContext: TableConversionContext = {
    overrideTableStyleFontSizeAndJustification:
      options?.overrideTableStyleFontSizeAndJustification === true,
    listRenderings: new Map<string, ResolvedListRendering>(),
    theme,
    numbering:
      options?.numbering === undefined
        ? undefined
        : getCachedNumberingMap(options.numbering),
    nextTextBoxGroupId,
    nextHyperlinkInstanceIndex,
    nextNoteReferenceOccurrenceId,
    pairedBookmarkIds,
    pageBreakRunSourceDescendants:
      buildPageBreakRunSourceDescendantIndex(content),
    storyRangedCommentIds: rangedCommentIds(content),
    openCommentIds: new Set<number>(),
    warnPageBreakProjection: pageBreakProjectionWarn(options?.warn),
    tableReviewGeometry: options?.tableReviewGeometry,
    createMark: createMarkInterner(schema),
  };

  const convertBlocks = (blocks: BlockContent[]): PMNode[] => {
    const out: PMNode[] = [];
    for (const block of blocks) {
      switch (block.type) {
        case "paragraph": {
          const isDetachedWatermarkHost =
            Reflect.get(block, DETACHED_WATERMARK_HOST) === true;
          const paragraphNodes = convertParagraphWithTextBoxes(
            block,
            styleResolver,
            {
              textBoxGroupId: nextTextBoxGroupId(),
              context: conversionContext,
              preserveEmptyWrapper: isDetachedWatermarkHost,
            },
          );
          if (isDetachedWatermarkHost) {
            const paragraphNodeIndex = paragraphNodes.findIndex(
              ({ type }) => type.name === "paragraph",
            );
            const paragraphNode = paragraphNodes[paragraphNodeIndex];
            if (paragraphNode) {
              paragraphNodes[paragraphNodeIndex] =
                recreateProseNodeWithParagraphPropertySource(paragraphNode, {
                  attrs: {
                    ...paragraphNode.attrs,
                    _detachedWatermarkHost: true,
                  },
                });
            }
          }
          out.push(...paragraphNodes);
          break;
        }
        case "table":
          out.push(convertTable(block, styleResolver, conversionContext));
          break;
        case "blockSdt":
          out.push(convertBlockSdt(block, convertBlocks));
          break;
        case "blockCustomXml":
          out.push(convertBlockCustomXml(block, convertBlocks));
          break;
        case "preservedBlock":
          out.push(convertPreservedBlock(block));
          break;
        case "bookmarkStart":
        case "bookmarkEnd":
          out.push(convertBlockBookmarkBoundary(block));
          break;
        case "commentRangeStart":
        case "commentRangeEnd":
          out.push(
            convertBlockCommentRangeBoundary(
              block,
              conversionContext.openCommentIds,
            ),
          );
          break;
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          out.push(convertBlockMoveRangeBoundary(block));
          break;
        default: {
          const unsupported: never = block;
          panic(`Unsupported block content: ${JSON.stringify(unsupported)}`);
        }
      }
    }
    return out;
  };

  nodes.push(...convertBlocks(content));
  // Caret affordance after a final isolating blockSdt is handled by
  // prosemirror-gapcursor at runtime; we no longer pad the converted doc
  // with a synthetic trailing paragraph because that paragraph survives
  // the reverse pass and pollutes both round-trip saves and
  // `setContentControlContent(filter, blocks)` callers that pass blocks
  // ending in a nested blockSdt.

  if (nodes.length === 0) {
    nodes.push(schema.node("paragraph", {}, []));
  }

  const pmDoc = stampNumberedRefFieldBaselines(
    schema.node(
      "doc",
      {
        _overrideTableStyleFontSizeAndJustification:
          conversionContext.overrideTableStyleFontSizeAndJustification,
      },
      [...continueSourceCarrierIdentitiesAcrossInsertedParagraphMarks(nodes)],
    ),
  );
  assertValidProseMirrorDocument(
    pmDoc,
    "Header/footer conversion produced an invalid ProseMirror document",
  );
  return pmDoc;
}

export function footnoteToProseDoc(
  content: BlockContent[],
  options?: ToProseDocOptions,
): PMNode {
  return headerFooterToProseDoc(content, options);
}

/**
 * Create an empty ProseMirror document
 */
export function createEmptyDoc(): PMNode {
  return schema.node("doc", null, [schema.node("paragraph", {}, [])]);
}
